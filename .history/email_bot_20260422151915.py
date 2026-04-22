"""
Bot d'envoi d'emails Outlook — Microsoft Graph API + OAuth2.
Remplace SMTP (bloqué par Microsoft) par l'API Graph moderne.
Exécutez d'abord : python email_bot.py setup
"""

import csv
import sys
import json
import time
import webbrowser
import requests
import keyring
from pathlib import Path

# ─── Configuration ────────────────────────────────────────────────────────────
SERVICE_NAME   = "email_bot_outlook"
TENANT         = "consumers"          # comptes personnels outlook.com / outlook.fr
TOKEN_URL      = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/token"
DEVICE_URL     = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/devicecode"
GRAPH_SEND_URL = "https://graph.microsoft.com/v1.0/me/sendMail"
SCOPE          = "https://graph.microsoft.com/Mail.Send offline_access"
TEMPLATE_FILE  = Path(__file__).parent / "template_email.txt"
TOKEN_CACHE    = Path(__file__).parent / ".token_cache.json"
# ──────────────────────────────────────────────────────────────────────────────


# ─── Gestion des identifiants ─────────────────────────────────────────────────

def load_app_credentials() -> tuple[str, str]:
    """Récupère client_id et refresh_token depuis le Windows Credential Manager."""
    client_id     = keyring.get_password(SERVICE_NAME, "client_id")
    refresh_token = keyring.get_password(SERVICE_NAME, "refresh_token")
    if not client_id or not refresh_token:
        print("Erreur : configuration OAuth2 introuvable.")
        print("Lancez d'abord : python email_bot.py setup")
        sys.exit(1)
    return client_id, refresh_token


def save_refresh_token(refresh_token: str) -> None:
    keyring.set_password(SERVICE_NAME, "refresh_token", refresh_token)


# ─── Gestion du token d'accès ─────────────────────────────────────────────────

def get_access_token() -> str:
    """Retourne un access token valide (depuis le cache ou via refresh)."""
    client_id, refresh_token = load_app_credentials()

    # Essai depuis le cache
    if TOKEN_CACHE.exists():
        try:
            data = json.loads(TOKEN_CACHE.read_text())
            if data.get("expires_at", 0) > time.time() + 300:
                return data["access_token"]
        except Exception:
            pass

    # Rafraîchissement via le refresh_token
    resp = requests.post(TOKEN_URL, data={
        "client_id":     client_id,
        "refresh_token": refresh_token,
        "grant_type":    "refresh_token",
        "scope":         SCOPE,
    }, timeout=30)

    if resp.status_code != 200:
        print(f"Erreur lors du rafraîchissement du token : {resp.text}")
        print("Relancez : python email_bot.py setup")
        sys.exit(1)

    tokens = resp.json()
    tokens["expires_at"] = time.time() + tokens["expires_in"]

    # Mise à jour du refresh token si Microsoft en renvoie un nouveau
    if "refresh_token" in tokens:
        save_refresh_token(tokens["refresh_token"])

    # Mise en cache de l'access token
    TOKEN_CACHE.write_text(json.dumps(tokens))

    return tokens["access_token"]


# ─── Setup initial OAuth2 (Device Code Flow) ─────────────────────────────────

def setup_credentials() -> None:
    """
    Guide l'utilisateur pour enregistrer les identifiants OAuth2 Microsoft Graph.

    Prérequis (à faire une seule fois sur portal.azure.com) :
    1. Créer une App Registration → "Comptes Microsoft personnels uniquement"
    2. Authentification → ajouter la plateforme "Applications mobiles et de bureau"
       → cocher https://login.microsoftonline.com/common/oauth2/nativeclient
    3. API autorisées → Microsoft Graph → Autorisations déléguées → Mail.Send
    4. Certificats et secrets → Nouveau secret client → copier la valeur
    """
    print("=== Configuration OAuth2 Outlook (Microsoft Graph) ===\n")
    print("Prérequis : vous devez avoir créé une App Registration sur portal.azure.com")
    print("  → Comptes Microsoft personnels uniquement")
    print("  → Permission déléguée : Mail.Send\n")

    client_id = input("Collez votre Client ID (Application ID) : ").strip()
    if not client_id:
        print("Erreur : Client ID vide.")
        sys.exit(1)

    # Device Code Flow : Microsoft renvoie un code à saisir sur une page web
    resp = requests.post(DEVICE_URL, data={
        "client_id": client_id,
        "scope":     SCOPE,
    }, timeout=30)

    if resp.status_code != 200:
        print(f"Erreur lors de la demande du device code : {resp.text}")
        sys.exit(1)

    device_data = resp.json()
    print(f"\n→ Ouvrez cette URL dans votre navigateur :\n  {device_data['verification_uri']}")
    print(f"→ Saisissez ce code : {device_data['user_code']}\n")
    webbrowser.open(device_data["verification_uri"])

    # Polling jusqu'à ce que l'utilisateur valide
    interval = device_data.get("interval", 5)
    print("En attente de votre validation Microsoft…", end="", flush=True)
    while True:
        time.sleep(interval)
        poll = requests.post(TOKEN_URL, data={
            "client_id":   client_id,
            "grant_type":  "urn:ietf:params:oauth:grant-type:device_code",
            "device_code": device_data["device_code"],
        }, timeout=30)
        result = poll.json()

        if "access_token" in result:
            print(" ✓")
            break
        if result.get("error") == "authorization_pending":
            print(".", end="", flush=True)
            continue
        print(f"\nErreur : {result.get('error_description', result)}")
        sys.exit(1)

    # Stockage sécurisé dans le Windows Credential Manager
    keyring.set_password(SERVICE_NAME, "client_id",     client_id)
    keyring.set_password(SERVICE_NAME, "refresh_token", result["refresh_token"])

    # Cache de l'access token
    result["expires_at"] = time.time() + result["expires_in"]
    TOKEN_CACHE.write_text(json.dumps(result))

    print("\n✓ Authentification réussie. Identifiants stockés dans le Windows Credential Manager.")
    print("  Vous pouvez maintenant envoyer des emails sans re-saisir vos identifiants.")


# ─── Template ─────────────────────────────────────────────────────────────────

def load_template() -> str:
    if not TEMPLATE_FILE.exists():
        print(f"Erreur : template introuvable → {TEMPLATE_FILE}")
        sys.exit(1)
    return TEMPLATE_FILE.read_text(encoding="utf-8")


def build_body(mail_client: str, numéro_client: str, montant_client: str, template: str) -> tuple[str, str]:
    """Retourne (sujet, corps) depuis le template."""
    lines       = template.splitlines()
    subject_raw = lines[0].replace("Objet :", "").strip()
    body        = "\n".join(lines[2:])
    subject = subject_raw.format(numéro_client=numéro_client, montant_client=montant_client)
    body    = body.format(numéro_client=numéro_client, montant_client=montant_client)
    return subject, body


# ─── Envoi via Microsoft Graph ────────────────────────────────────────────────

def graph_send(to_email: str, subject: str, body: str) -> None:
    """Envoie un email via l'API Microsoft Graph."""
    token = get_access_token()
    payload = {
        "message": {
            "subject": subject,
            "body": {"contentType": "Text", "content": body},
            "toRecipients": [{"emailAddress": {"address": to_email}}],
        },
        "saveToSentItems": "true",
    }
    resp = requests.post(
        GRAPH_SEND_URL,
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        json=payload,
        timeout=30,
    )
    if resp.status_code == 202:
        return
    print(f"Erreur Graph API ({resp.status_code}) : {resp.text}")
    sys.exit(1)


# ─── Commandes publiques ──────────────────────────────────────────────────────

def send_single(mail_client: str, numéro_client: str, montant_client: str) -> None:
    template        = load_template()
    subject, body   = build_body(mail_client, numéro_client, montant_client, template)
    graph_send(mail_client, subject, body)
    print(f"✓ Email envoyé à {mail_client}")


def send_from_csv(csv_path: str) -> None:
    template = load_template()
    rows = []
    with open(csv_path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            rows.append(row)

    if not rows:
        print("Aucune ligne trouvée dans le CSV.")
        return

    for row in rows:
        mail_client    = row["mail_client"].strip()
        numéro_client  = row["numéro_client"].strip()
        montant_client = row["montant_client"].strip()
        subject, body  = build_body(mail_client, numéro_client, montant_client, template)
        try:
            graph_send(mail_client, subject, body)
            print(f"  ✓ Envoyé → {mail_client}  (n°{numéro_client}, {montant_client} €)")
        except SystemExit:
            print(f"  ✗ Échec  → {mail_client}")

    print("\nTerminé.")


# ─── Point d'entrée ───────────────────────────────────────────────────────────
if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Bot d'envoi d'emails Outlook (Microsoft Graph)")
    sub    = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("setup", help="Configurer l'authentification OAuth2 Outlook")

    # Commande : envoi unique
    p_single = sub.add_parser("single", help="Envoyer un email à un seul destinataire")
    p_single.add_argument("--mail",    required=True, help="Email du client")
    p_single.add_argument("--numero",  required=True, help="Numéro client")
    p_single.add_argument("--montant", required=True, help="Montant (ex: 150.00)")

    # Commande : envoi en masse depuis CSV
    p_csv = sub.add_parser("csv", help="Envoyer depuis un fichier CSV")
    p_csv.add_argument("--file", required=True, help="Chemin vers le fichier CSV")

    args = parser.parse_args()

    if args.command == "setup":
        setup_credentials()
    elif args.command == "single":
        send_single(args.mail, args.numero, args.montant)
    elif args.command == "csv":
        send_from_csv(args.file)
