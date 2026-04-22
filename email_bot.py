"""Bot d'envoi Outlook via Microsoft Graph OAuth2 (sans SMTP)."""

import argparse
import csv
import json
import sys
import time
import webbrowser
from pathlib import Path

import keyring
import requests

# ─── Configuration ────────────────────────────────────────────────────────────
SERVICE_NAME = "email_bot_outlook"
TENANT = "consumers"
TOKEN_URL = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/token"
DEVICE_URL = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/devicecode"
GRAPH_SEND_URL = "https://graph.microsoft.com/v1.0/me/sendMail"
SCOPE = "https://graph.microsoft.com/Mail.Send offline_access"
TEMPLATE_FILE = Path(__file__).parent / "template_email.txt"
TOKEN_CACHE = Path(__file__).parent / ".token_cache.json"
# ──────────────────────────────────────────────────────────────────────────────


def load_app_credentials() -> tuple[str, str]:
    """Récupère client_id et refresh_token depuis Windows Credential Manager."""
    client_id = keyring.get_password(SERVICE_NAME, "client_id")
    refresh_token = keyring.get_password(SERVICE_NAME, "refresh_token")
    if not client_id or not refresh_token:
        print("Erreur : configuration OAuth2 introuvable.")
        print("Lancez d'abord : python email_bot.py setup")
        sys.exit(1)
    return client_id, refresh_token


def save_refresh_token(refresh_token: str) -> None:
    keyring.set_password(SERVICE_NAME, "refresh_token", refresh_token)


def get_access_token() -> str:
    """Retourne un access token valide (cache local puis refresh si besoin)."""
    client_id, refresh_token = load_app_credentials()

    if TOKEN_CACHE.exists():
        try:
            cached = json.loads(TOKEN_CACHE.read_text(encoding="utf-8"))
            if cached.get("expires_at", 0) > time.time() + 300:
                return cached["access_token"]
        except Exception:
            pass

    resp = requests.post(
        TOKEN_URL,
        data={
            "client_id": client_id,
            "refresh_token": refresh_token,
            "grant_type": "refresh_token",
            "scope": SCOPE,
        },
        timeout=30,
    )

    if resp.status_code != 200:
        print(f"Erreur refresh token : {resp.text}")
        print("Relancez : python email_bot.py setup")
        sys.exit(1)

    tokens = resp.json()
    tokens["expires_at"] = time.time() + tokens["expires_in"]
    if "refresh_token" in tokens:
        save_refresh_token(tokens["refresh_token"])

    TOKEN_CACHE.write_text(json.dumps(tokens), encoding="utf-8")
    return tokens["access_token"]


def setup_credentials() -> None:
    """Setup OAuth2 via Device Code Flow (première configuration)."""
    print("=== Configuration OAuth2 Outlook (Microsoft Graph) ===\n")
    print("Prérequis Azure App Registration :")
    print("- Plateforme : Mobile and desktop applications")
    print("- Redirect URI : https://login.microsoftonline.com/common/oauth2/nativeclient")
    print("- Allow public client flows : Yes")
    print("- Permission déléguée : Mail.Send\n")

    client_id = input("Collez votre Client ID (Application ID) : ").strip()
    if not client_id:
        print("Erreur : Client ID vide.")
        sys.exit(1)

    device_resp = requests.post(
        DEVICE_URL,
        data={"client_id": client_id, "scope": SCOPE},
        timeout=30,
    )

    if device_resp.status_code != 200:
        print(f"Erreur lors de la demande du device code : {device_resp.text}")
        sys.exit(1)

    device_data = device_resp.json()
    print("\nOuvrez ce lien, puis saisissez le code affiché :")
    print(device_data.get("verification_uri") or device_data.get("verification_uri_complete"))
    print(f"Code : {device_data['user_code']}\n")
    if device_data.get("verification_uri"):
        webbrowser.open(device_data["verification_uri"])

    interval = int(device_data.get("interval", 5))
    print("En attente de validation", end="", flush=True)
    while True:
        time.sleep(interval)
        poll_resp = requests.post(
            TOKEN_URL,
            data={
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": client_id,
                "device_code": device_data["device_code"],
            },
            timeout=30,
        )
        poll_data = poll_resp.json()

        if "access_token" in poll_data:
            print(" ✓")
            break

        if poll_data.get("error") == "authorization_pending":
            print(".", end="", flush=True)
            continue

        print(f"\nErreur OAuth2 : {poll_data.get('error_description', poll_data)}")
        sys.exit(1)

    keyring.set_password(SERVICE_NAME, "client_id", client_id)
    keyring.set_password(SERVICE_NAME, "refresh_token", poll_data["refresh_token"])
    poll_data["expires_at"] = time.time() + poll_data["expires_in"]
    TOKEN_CACHE.write_text(json.dumps(poll_data), encoding="utf-8")

    print("\nConfiguration terminée.")
    print("Vous pouvez maintenant envoyer des emails avec single/csv.")


def load_template() -> str:
    if not TEMPLATE_FILE.exists():
        print(f"Erreur : template introuvable -> {TEMPLATE_FILE}")
        sys.exit(1)
    return TEMPLATE_FILE.read_text(encoding="utf-8")


def build_content(numero_client: str, montant_client: str, template: str) -> tuple[str, str]:
    """Construit sujet et corps à partir du template texte."""
    lines = template.splitlines()
    if not lines:
        print("Erreur : template vide.")
        sys.exit(1)

    subject_raw = lines[0].replace("Objet :", "").strip()
    body = "\n".join(lines[2:]) if len(lines) > 2 else ""
    subject = subject_raw.format(numéro_client=numero_client, montant_client=montant_client)
    body = body.format(numéro_client=numero_client, montant_client=montant_client)
    return subject, body


def graph_send(mail_client: str, subject: str, body: str) -> None:
    token = get_access_token()
    payload = {
        "message": {
            "subject": subject,
            "body": {"contentType": "Text", "content": body},
            "toRecipients": [{"emailAddress": {"address": mail_client}}],
        },
        "saveToSentItems": "true",
    }

    resp = requests.post(
        GRAPH_SEND_URL,
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        json=payload,
        timeout=30,
    )

    if resp.status_code != 202:
        print(f"Erreur Graph API ({resp.status_code}) : {resp.text}")
        sys.exit(1)


def send_single(mail_client: str, numero_client: str, montant_client: str) -> None:
    template = load_template()
    subject, body = build_content(numero_client, montant_client, template)
    graph_send(mail_client, subject, body)
    print(f"✓ Email envoyé à {mail_client}")


def send_from_csv(csv_path: str) -> None:
    template = load_template()
    rows = []
    with open(csv_path, newline="", encoding="utf-8") as csv_file:
        rows = list(csv.DictReader(csv_file))

    if not rows:
        print("Aucune ligne trouvée dans le CSV.")
        return

    for row in rows:
        mail_client = row["mail_client"].strip()
        numero_client = row["numéro_client"].strip()
        montant_client = row["montant_client"].strip()
        subject, body = build_content(numero_client, montant_client, template)
        try:
            graph_send(mail_client, subject, body)
            print(f"  ✓ Envoyé -> {mail_client}  (n°{numero_client}, {montant_client} €)")
        except SystemExit:
            print(f"  ✗ Échec  -> {mail_client}")

    print("\nTerminé.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Bot d'envoi d'emails Outlook (Microsoft Graph)")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("setup", help="Configurer l'authentification OAuth2")

    p_single = sub.add_parser("single", help="Envoyer un email à un seul destinataire")
    p_single.add_argument("--mail", required=True, help="Email du client")
    p_single.add_argument("--numero", required=True, help="Numéro client")
    p_single.add_argument("--montant", required=True, help="Montant (ex: 150.00)")

    p_csv = sub.add_parser("csv", help="Envoyer depuis un fichier CSV")
    p_csv.add_argument("--file", required=True, help="Chemin vers le fichier CSV")

    args = parser.parse_args()
    if args.command == "setup":
        setup_credentials()
    elif args.command == "single":
        send_single(args.mail, args.numero, args.montant)
    elif args.command == "csv":
        send_from_csv(args.file)
