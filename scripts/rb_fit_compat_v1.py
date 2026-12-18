"""Local FIT metadata order repair for Hammerhead; original FIT stays intact."""
import io
import os
import struct
import warnings
from pathlib import Path
import fitparse as _fitparse
from fitparse import FitFile as _OriginalFitFile


def _crc(data):
    crc = 0
    for byte in data:
        crc ^= byte
        for _ in range(8):
            crc = (crc >> 1) ^ (0xA001 if crc & 1 else 0)
    return crc


def _bounds(data):
    if len(data) < 12 or data[8:12] != b'.FIT' or data[0] not in (12, 14):
        raise ValueError('Niet-ondersteunde FIT-header')
    return data[0], data[0] + int.from_bytes(data[4:8], 'little')


def _messages(data):
    """Yield raw definitions/data with local-definition context; do not decode values."""
    pos, end = _bounds(data)
    local = {}
    def take(n):
        nonlocal pos
        if pos+n > min(end, len(data)):
            raise ValueError('Onvolledige FIT-message')
        out = data[pos:pos+n]
        pos += n
        return out
    while pos < end:
        start = pos
        header = take(1)[0]
        if header & 0x80:
            # FIT compressed timestamp: local id in bits 5-6. Its first
            # timestamp field is omitted from the data payload.
            number = (header >> 5) & 3
            definition = False
        else:
            number = header & 15
            definition = bool(header & 0x40)
        if definition:
            reserved, architecture = take(2)
            if architecture not in (0, 1):
                raise ValueError('Onbekende FIT-architectuur')
            endian = 'big' if architecture else 'little'
            global_id = int.from_bytes(take(2), endian)
            native = [tuple(take(3)) for _ in range(take(1)[0])]
            developer = [tuple(take(3)) for _ in range(take(1)[0])] if header & 0x20 else []
            info = (global_id, endian, native, developer, data[start:pos])
            local[number] = info
            yield (True, number, info, {}, data[start:pos])
        else:
            if number not in local:
                raise ValueError('FIT-data zonder definitie')
            info = local[number]
            global_id, endian, native, developer, _ = info
            fields = native
            if header & 0x80:
                if not native or native[0][0:2] != (253, 4):
                    raise ValueError('Onbekende compressed-timestamp-indeling')
                fields = native[1:]
            values = {field: take(size) for field, size, base in fields}
            for field, size, index in developer:
                take(size)
            yield (False, number, info, values, data[start:pos])


def _creator(data):
    # This is only a probe, not validation. Normal files stay with fitparse.
    try:
        for definition, local, info, values, raw in _messages(data):
            if not definition and info[0] == 0:
                return int.from_bytes(values.get(1, b''), info[1])
    except (ValueError, IndexError, KeyError):
        pass
    return None


def _descriptor(values):
    if len(values.get(0, b'')) != 1 or len(values.get(1, b'')) != 1:
        raise ValueError('Onvolledige developer-field-definitie')
    return values[0][0], values[1][0]


def repair_hammerhead(data):
    """Move late developer field descriptions before their first use.

    Return (parser view, moved keys). All standard messages and data bytes
    remain unchanged. No missing descriptions are invented.
    """
    if _creator(data) != 289:
        return data, ()
    h, end = _bounds(data)
    if end + 2 != len(data):
        raise ValueError('Hammerhead FIT: onverwachte bestandsgrootte of chained FIT; niet aangepast')
    if h == 14 and int.from_bytes(data[12:14], 'little') not in (0, _crc(data[:12])):
        raise ValueError('Hammerhead FIT: header-CRC ongeldig')
    if _crc(data[:end]) != int.from_bytes(data[end:end+2], 'little'):
        raise ValueError('Hammerhead FIT: originele CRC ongeldig')
    messages = list(_messages(data))
    if sum(len(m[4]) for m in messages) != end-h:
        raise ValueError('Hammerhead FIT: onvolledige message-scan')
    ids = set()
    known = set()
    moved = {}
    skip = set()
    output = []
    for i, (definition, local, info, values, raw) in enumerate(messages):
        g, endian, native, developer, def_raw = info
        if i in skip:
            continue
        if definition:
            for field, size, index in developer:
                key = (index, field)
                if key in known:
                    continue
                if index not in ids:
                    raise ValueError(f'Hammerhead FIT: developer_data_id {index} ontbreekt voor veld {field}')
                # Use the first later description, but never cross a redefinition
                # of the same developer application ID.
                match = None
                for j in range(i+1, len(messages)):
                    is_def, _, later, vals, payload = messages[j]
                    if is_def:
                        continue
                    if later[0] == 207 and vals.get(3) == bytes([index]):
                        break
                    if later[0] == 206 and _descriptor(vals) == key:
                        match = (j, later, payload)
                        break
                if match is None:
                    raise ValueError(f'Hammerhead FIT: definitie voor developer-veld {key} ontbreekt echt; niets aangepast')
                j, later, payload = match
                if later[3] or payload[0] & 0x80:
                    raise ValueError('Niet-ondersteunde developer-metadata; niets aangepast')
                # Temporarily use the local ID about to be overwritten by the
                # current definition. Original definitions elsewhere stay intact.
                desc_def = later[4]
                output.append(bytes([(desc_def[0] & 0xf0) | local]) + desc_def[1:])
                output.append(bytes([(payload[0] & 0xf0) | local]) + payload[1:])
                known.add(key)
                skip.add(j)
                moved[key] = j
        elif g == 207:
            index_raw = values.get(3, b'')
            if len(index_raw) != 1:
                raise ValueError('Onvolledig developer_data_id')
            index = index_raw[0]
            ids.add(index)
            known = {key for key in known if key[0] != index}
        elif g == 206:
            key = _descriptor(values)
            if key[0] not in ids:
                raise ValueError('Developer-field zonder developer_data_id')
            known.add(key)
        output.append(raw)
    if not moved:
        return data, ()
    body = b''.join(output)
    header = bytearray(data[:h])
    header[4:8] = len(body).to_bytes(4, 'little')
    if h == 14:
        header[12:14] = _crc(header[:12]).to_bytes(2, 'little')
    combined = bytes(header) + body
    repaired = combined + _crc(combined).to_bytes(2, 'little')
    # Verify all non-definition message payloads and native definitions:
    # metadata messages may move, everything else must stay byte-for-byte identical.
    def signature(seq):
        return [(m[2][0], m[2][1], m[2][2], m[2][3], m[4])
                for m in seq if not m[0] and m[2][0] != 206]
    after = list(_messages(repaired))
    if signature(messages) != signature(after):
        raise ValueError('FIT-integriteitscontrole: gewone meetgegevens gewijzigd')
    def descriptions(seq):
        return sorted((m[2][1], tuple(m[2][2]), m[4][1:])
                      for m in seq if not m[0] and m[2][0] == 206)
    if descriptions(messages) != descriptions(after):
        raise ValueError('FIT-integriteitscontrole: developer-metadata gewijzigd')
    # The operation must be idempotent and all fields defined before use.
    seen_ids, seen_keys = set(), set()
    for is_def, _, info, vals, _ in after:
        if is_def:
            if any((idx, f) not in seen_keys for f, size, idx in info[3]):
                raise ValueError('Developer-veld nog niet gedefinieerd')
        elif info[0] == 207:
            idx = vals[3][0]
            seen_ids.add(idx)
            seen_keys = {k for k in seen_keys if k[0] != idx}
        elif info[0] == 206:
            k = _descriptor(vals)
            if k[0] not in seen_ids:
                raise ValueError('Developer-data-ID nog niet gedefinieerd')
            seen_keys.add(k)
    return repaired, tuple(sorted(moved))


class FitFile(_OriginalFitFile):
    def __init__(self, fileish, *args, **kwargs):
        self.rb_moved_fields = ()
        # Project callers pass paths. Keep unrelated input types untouched.
        if isinstance(fileish, (str, os.PathLike)):
            path = Path(fileish)
            with path.open('rb') as handle:
                probe = handle.read(65536)
                if _creator(probe) == 289:
                    handle.seek(0)
                    raw = handle.read()
                else:
                    raw = None
            if raw is not None:
                repaired, moved = repair_hammerhead(raw)
                self.rb_moved_fields = moved
                if moved:
                    fileish = io.BytesIO(repaired)
                    warnings.warn('Hammerhead FIT: developer-definities in geheugen vervroegd: ' + str(moved), RuntimeWarning)
        super().__init__(fileish, *args, **kwargs)


def __getattr__(name):
    return getattr(_fitparse, name)
