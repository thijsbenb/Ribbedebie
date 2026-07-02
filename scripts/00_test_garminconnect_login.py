from pathlib import Path
import os
from dotenv import load_dotenv
from garminconnect import Garmin
from garminconnect import (
    GarminConnectAuthenticationError,
    GarminConnectConnectionError,
    GarminConnectTooManyRequestsError,
)

PROJECT_DIR = Path(r"C:\Users\thijs\OneDrive\Documenten\garmin-project")
TOKEN_DIR = PROJECT_DIR / ".garminconnect_tokens"

load_dotenv(PROJECT_DIR / ".env")

email = os.getenv("GARMIN_EMAIL")
password = os.getenv("GARMIN_PASSWORD")

if not email or not password:
    raise SystemExit("GARMIN_EMAIL of GARMIN_PASSWORD ontbreekt in .env")

TOKEN_DIR.mkdir(parents=True, exist_ok=True)

client = Garmin(
    email,
    password,
    prompt_mfa=lambda: input("Garmin MFA-code: "),
)

try:
    print("[INFO] Inloggen bij Garmin Connect...")
    client.login(str(TOKEN_DIR))
    print("[OK] Login gelukt.")

except GarminConnectTooManyRequestsError as e:
    raise SystemExit(
        "[RATE LIMIT] Garmin weigert tijdelijk loginpogingen.\n"
        "Stop nu met testen en probeer later opnieuw, liefst morgen.\n"
        f"Details: {e}"
    )

except GarminConnectAuthenticationError as e:
    raise SystemExit(
        "[AUTH] Login mislukt. Controleer e-mail, wachtwoord en MFA.\n"
        f"Details: {e}"
    )

except GarminConnectConnectionError as e:
    raise SystemExit(
        "[CONNECTIE] Verbinding met Garmin Connect mislukt.\n"
        f"Details: {e}"
    )

print()
print("[INFO] Laatste 10 activiteiten ophalen...")

activities = client.get_activities(0, 10)

for activity in activities:
    activity_id = activity.get("activityId")
    start_time = activity.get("startTimeLocal") or activity.get("startTimeGMT")
    name = activity.get("activityName")

    activity_type = activity.get("activityType")
    if isinstance(activity_type, dict):
        activity_type = activity_type.get("typeKey")

    distance_m = activity.get("distance")
    distance_km = ""

    if distance_m is not None:
        distance_km = round(float(distance_m) / 1000, 2)

    print(
        f"{activity_id} | {start_time} | {activity_type} | {distance_km} km | {name}"
    )

print()
print(f"[INFO] Tokens staan lokaal in: {TOKEN_DIR}")
