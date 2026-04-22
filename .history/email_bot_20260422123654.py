"""Bot d'envoi d'emails Outlook via Microsoft Graph (OAuth2)."""

import csv
import os
import sys
from pathlib import Path

import keyring
import msal
import requests
from msal_extensions import FilePersistence, PersistedTokenCache, build_encrypted_persistence

# ─── Configuration ────────────────────────────────────────────────────────────
GRAPH_SERVICE = "email_bot_graph"
CONFIG_USER = "config"
TEMPLATE_FILE = Path(__file__).parent / "template_email.txt"
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
DEFAULT_TENANT = "consumers"
SCOPES = ["Mail.Send", "User.Read", "offline_access", "openid", "profile"]
CACHE_DIR = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "email_bot_graph"
CACHE_FILE = CACHE_DIR / "msal_cache.bin"
# ──────────────────────────────────────────────────────────────────────────────


def load_template() -> str:
    """Charge le template d'email depuis le fichier texte."""
    if not TEMPLATE_FILE.exists():
        print(f"Erreur : template introuvable -> {TEMPLATE_FILE}")
        sys.exit(1)
    return TEMPLATE_FILE.read_text(encoding="utf-8")


def parse_template(template: str, numero_client: str, montant_client: str) -> tuple[str, str]:
    """Extrait sujet et corps depuis le template."""
    lines = template.splitlines()
    if not lines:
        print("Erreur : template vide.")
        sys.exit(1)

    subject_raw = lines[0].replace("Objet :", "").strip()
    body_raw = "\n".join(lines[2:]) if len(lines) > 2 else ""

    subject = subject_raw.format(numéro_client=numero_client, montant_client=montant_client)
    body = body_raw.format(numéro_client=numero_client, montant_client=montant_client)
    return subject, body


def build_graph_message(mail_client: str, numero_client: str, montant_client: str, template: str) -> dict:
    """Construit le payload JSON attendu par Microsoft Graph."""
    subject, body = parse_template(template, numero_client, montant_client)
    return {
        "message": {
            "subject": subject,
            "body": {
                "contentType": "Text",
                "content": body,
            },
            "toRecipients": [{"emailAddress": {"address": mail_client}}],
        },
        "saveToSentItems": True,
    }


def save_graph_config(client_id: str, tenant: str) -> None:
    """Stocke l'app Graph (client_id/tenant) dans Windows Credential Manager."""
    keyring.set_password(GRAPH_SERVICE, f"{CONFIG_USER}:client_id", client_id)
    keyring.set_password(GRAPH_SERVICE, f"{CONFIG_USER}:tenant", tenant)


def load_graph_config() -> tuple[str, str]:
    """Récupère l'app Graph configurée."""
    client_id = keyring.get_password(GRAPH_SERVICE, f"{CONFIG_USER}:client_id")
    tenant = keyring.get_password(GRAPH_SERVICE, f"{CONFIG_USER}:tenant")
    if not client_id:
        print("Erreur : aucun client_id Graph configuré.")
        print("Lancez : python email_bot.py login --client-id <VOTRE_CLIENT_ID>")
        print("Pour Outlook personnel, utilisez en general --tenant consumers")
        sys.exit(1)
    return client_id, tenant or DEFAULT_TENANT


def build_token_cache() -> PersistedTokenCache:
    """Crée un cache MSAL persistant, chiffré sous Windows si disponible."""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    try:
        persistence = build_encrypted_persistence(str(CACHE_FILE))
    except Exception:
        # Fallback minimal si le chiffrement n'est pas disponible.
        persistence = FilePersistence(str(CACHE_FILE))
        print("Avertissement : cache non chiffré. Exécutez sous un profil Windows standard.")
    return PersistedTokenCache(persistence)


def build_msal_app(client_id: str, tenant: str) -> msal.PublicClientApplication:
    """Construit l'application MSAL."""
    authority = f"https://login.microsoftonline.com/{tenant}"
    cache = build_token_cache()
    return msal.PublicClientApplication(client_id=client_id, authority=authority, token_cache=cache)


def save_account_email(access_token: str) -> None:
    """Mémorise l'email connecté pour information."""
    response = requests.get(
        f"{GRAPH_BASE_URL}/me?$select=mail,userPrincipalName",
        headers={"Authorization": f"Bearer {access_token}"},
        timeout=30,
    )
    if response.status_code != 200:
        return
    data = response.json()
    email = data.get("mail") or data.get("userPrincipalName")
    if email:
        keyring.set_password(GRAPH_SERVICE, f"{CONFIG_USER}:account_email", email)


def login_with_device_code(client_id: str, tenant: str) -> None:
    """Effectue la connexion initiale OAuth2 via device code."""
    app = build_msal_app(client_id, tenant)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print("Erreur : impossible de démarrer le flux device code.")
        sys.exit(1)

    print("=== Connexion Microsoft Graph ===\n")
    print(flow["message"])
    result = app.acquire_token_by_device_flow(flow)

    if "access_token" not in result:
        print("\nErreur de connexion Graph.")
        print(result.get("error_description") or result.get("error") or "Erreur inconnue")
        sys.exit(1)

    save_account_email(result["access_token"])
    print("\n✓ Connexion enregistrée.")
    print("  Les prochaines commandes single/csv tenteront un token silencieux.")


def setup_credentials() -> None:
    """Compatibilité : alias vers la commande login Graph."""
    print("La commande setup SMTP est remplacée par Graph.")
    client_id = keyring.get_password(GRAPH_SERVICE, f"{CONFIG_USER}:client_id")
    tenant = keyring.get_password(GRAPH_SERVICE, f"{CONFIG_USER}:tenant") or DEFAULT_TENANT

    if not client_id:
        client_id = input("Entrez votre client_id Azure App Registration : ").strip()
        if not client_id:
            print("Erreur : client_id vide.")
            sys.exit(1)
    tenant_input = input(f"Tenant (defaut: {tenant}) : ").strip()
    tenant = tenant_input or tenant

    save_graph_config(client_id, tenant)
    login_with_device_code(client_id, tenant)


def acquire_access_token_silent() -> str:
    """Récupère un token Graph depuis le cache sans interaction."""
    client_id, tenant = load_graph_config()
    app = build_msal_app(client_id, tenant)
    accounts = app.get_accounts()
    if not accounts:
        print("Erreur : aucune session Graph trouvée.")
        print("Lancez d'abord : python email_bot.py login")
        sys.exit(1)

    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if not result or "access_token" not in result:
        print("Erreur : token silencieux indisponible.")
        print("Relancez une authentification interactive : python email_bot.py login")
        sys.exit(1)
    return result["access_token"]


def send_graph_mail(access_token: str, payload: dict) -> None:
    """Envoie un email via l'endpoint Graph /me/sendMail."""
    response = requests.post(
        f"{GRAPH_BASE_URL}/me/sendMail",
        headers={
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json",
        },
        json=payload,
        timeout=30,
    )
    if response.status_code == 202:
        return

    print("Erreur Graph lors de l'envoi.")
    try:
        details = response.json()
        print(details)
    except Exception:
        print(response.text)
    if response.status_code in (401, 403):
        print("Conseil : relancez 'python email_bot.py login' pour rafraichir le consentement/token.")
    sys.exit(1)


def test_login() -> None:
    """Teste uniquement la récupération silencieuse du token Graph."""
    print("Test de session Graph (silencieux) ...")
    token = acquire_access_token_silent()
    response = requests.get(
        f"{GRAPH_BASE_URL}/me?$select=mail,userPrincipalName",
        headers={"Authorization": f"Bearer {token}"},
        timeout=30,
    )
    if response.status_code != 200:
        print("Erreur : session trouvée mais profil inaccessible.")
        print(response.text)
        sys.exit(1)
    profile = response.json()
    identity = profile.get("mail") or profile.get("userPrincipalName") or "compte inconnu"
    print(f"✓ Session Graph valide pour : {identity}")


def send_single(mail_client: str, numero_client: str, montant_client: str) -> None:
    """Envoie un email à un seul destinataire via Graph."""
    template = load_template()
    payload = build_graph_message(mail_client, numero_client, montant_client, template)
    token = acquire_access_token_silent()
    send_graph_mail(token, payload)
    print(f"✓ Email envoyé à {mail_client}")


def send_from_csv(csv_path: str) -> None:
    """Envoie des emails en masse depuis un fichier CSV via Graph."""
    template = load_template()
    token = acquire_access_token_silent()

    rows = []
    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)

    if not rows:
        print("Aucune ligne trouvée dans le CSV.")
        return

    for row in rows:
        mail_client = row["mail_client"].strip()
        numero_client = row["numéro_client"].strip()
        montant_client = row["montant_client"].strip()

        payload = build_graph_message(mail_client, numero_client, montant_client, template)
        try:
            send_graph_mail(token, payload)
            print(f"  ✓ Envoyé -> {mail_client}  (n°{numero_client}, {montant_client} EUR)")
        except Exception as error:
            print(f"  ✗ Échec  -> {mail_client} : {error}")

    print("\nTerminé.")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Bot d'envoi d'emails Outlook via Microsoft Graph")
    sub = parser.add_subparsers(dest="command", required=True)

    p_login = sub.add_parser("login", help="Connexion Graph (interactive, une fois)")
    p_login.add_argument("--client-id", help="Client ID de l'app Azure (requis la premiere fois)")
    p_login.add_argument("--tenant", default=None, help="Tenant ID ou 'consumers' pour Outlook personnel")

    p_setup = sub.add_parser("setup", help="Alias de compatibilite vers login Graph")
    p_setup.add_argument("--client-id", help="Client ID de l'app Azure")
    p_setup.add_argument("--tenant", default=None, help="Tenant ID ou 'consumers'")

    sub.add_parser("login-test", help="Tester la session Graph sans envoyer d'email")

    p_single = sub.add_parser("single", help="Envoyer un email à un seul destinataire")
    p_single.add_argument("--mail", required=True, help="Email du client")
    p_single.add_argument("--numero", required=True, help="Numéro client")
    p_single.add_argument("--montant", required=True, help="Montant (ex: 150.00)")

    p_csv = sub.add_parser("csv", help="Envoyer depuis un fichier CSV")
    p_csv.add_argument("--file", required=True, help="Chemin vers le fichier CSV")

    args = parser.parse_args()

    if args.command in ("login", "setup"):
        client_id = args.client_id
        tenant = args.tenant

        if client_id:
            save_graph_config(client_id, tenant or DEFAULT_TENANT)
        saved_client_id, saved_tenant = load_graph_config()
        login_with_device_code(saved_client_id, tenant or saved_tenant)
    elif args.command == "login-test":
        test_login()
    elif args.command == "single":
        send_single(args.mail, args.numero, args.montant)
    elif args.command == "csv":
        send_from_csv(args.file)
