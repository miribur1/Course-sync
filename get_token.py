from pathlib import Path
from google_auth_oauthlib.flow import InstalledAppFlow

SCOPES = ["https://www.googleapis.com/auth/drive"]
CONFIG_DIR = Path("config")

creds_file = CONFIG_DIR / "credentials.json"
if not creds_file.exists():
    matches = list(CONFIG_DIR.glob("*.json"))
    matches = [m for m in matches if m.name != "token.json"]
    if not matches:
        raise FileNotFoundError("לא נמצא קובץ אישורים (JSON) בתוך תיקיית config/")
    creds_file = matches[0]

flow = InstalledAppFlow.from_client_secrets_file(str(creds_file), SCOPES)
creds = flow.run_local_server(port=0, access_type="offline", prompt="consent")

token_file = CONFIG_DIR / "token.json"
token_file.write_text(creds.to_json(), encoding="utf-8")

print(f"הצלחה! נוצר הקובץ {token_file} (מתוך {creds_file.name}).")
print("Refresh token:", "קיים" if creds.refresh_token else "חסר!")