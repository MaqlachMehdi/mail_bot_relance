"""
Bot d'envoi d'emails Outlook.
Utilise le Windows Credential Manager pour les identifiants (via keyring).
Exécutez d'abord setup_credentials.py pour enregistrer vos identifiants.
"""

import smtplib
import keyring
import csv
import sys
import getpass
import html
import mimetypes
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.image import MIMEImage
from pathlib import Path

# ─── Configuration ────────────────────────────────────────────────────────────
SERVICE_NAME   = "email_bot_outlook"
SMTP_HOST      = "smtp-mail.outlook.com"   # compte personnel outlook.com / outlook.fr
SMTP_PORT      = 587
TEMPLATE_FILE  = Path(__file__).parent / "template_email.txt"
SIGNATURE_IMAGE_CANDIDATES = (
    "sofradom_logo_sig.gif",
    "sofradom_logo_sig.png",
    "sofradom_logo_sig.jpg",
    "sofradom_logo_sig.jpeg",
    "sofradom_logo_sig.gif",
    "sofradom_logo_sig.webp",
)
# ──────────────────────────────────────────────────────────────────────────────


def load_credentials() -> tuple[str, str]:
    """Récupère les identifiants depuis le Windows Credential Manager."""
    email    = keyring.get_password(SERVICE_NAME, "email")
    password = keyring.get_password(SERVICE_NAME, "password")
    if not email or not password:
        print("Erreur : identifiants introuvables.")
        print("Initialisez-les en CLI avec : python email_bot.py setup")
        print("Le mot de passe sera saisi de manière masquée.")
        sys.exit(1)
    return email, password


def setup_credentials() -> None:
    """Stocke les identifiants dans le Windows Credential Manager."""
    print("=== Configuration des identifiants Outlook ===\n")
    print("Le mot de passe ne sera pas affiché pendant la saisie.")
    print("Pour un compte Outlook personnel avec MFA, utilisez un mot de passe d'application si nécessaire.\n")

    email = input("Entrez votre adresse email Outlook : ").strip()
    password = getpass.getpass("Entrez votre mot de passe Outlook : ")

    if not email or not password:
        print("Erreur : email ou mot de passe vide.")
        sys.exit(1)

    keyring.set_password(SERVICE_NAME, "email", email)
    keyring.set_password(SERVICE_NAME, "password", password)

    print("\n✓ Identifiants stockés dans le Windows Credential Manager.")
    print("  Vous pouvez maintenant lancer l'envoi sans retaper le mot de passe.")


def load_template() -> str:
    """Charge le template d'email depuis le fichier texte."""
    if not TEMPLATE_FILE.exists():
        print(f"Erreur : template introuvable → {TEMPLATE_FILE}")
        sys.exit(1)
    return TEMPLATE_FILE.read_text(encoding="utf-8")


def find_signature_image() -> Path | None:
    """Retourne le chemin de l'image de signature si elle existe."""
    base_dir = Path(__file__).parent
    for name in SIGNATURE_IMAGE_CANDIDATES:
        candidate = base_dir / name
        if candidate.exists():
            return candidate
    return None


def build_message(sender: str, mail_client: str, numéro_client: str, montant_client: str, template: str) -> MIMEMultipart:
    """Construit le message email à partir du template."""
    lines       = template.splitlines()
    subject_raw = lines[0].replace("Objet :", "").strip()
    body        = "\n".join(lines[2:])  # saute la ligne "Objet :" et la ligne vide

    subject = subject_raw.format(numéro_client=numéro_client, montant_client=montant_client)
    body    = body.format(numéro_client=numéro_client, montant_client=montant_client)

    signature_image = find_signature_image()

    if signature_image:
        # MIME "related" permet d'inclure une image inline référencée en cid dans le HTML.
        msg = MIMEMultipart("related")
        alt = MIMEMultipart("alternative")
        msg.attach(alt)
        alt.attach(MIMEText(body, "plain", "utf-8"))

        body_html = html.escape(body).replace("\n", "<br>\n")
        html_content = (
            "<html><body>"
            f"{body_html}<br><br>"
            '<img src="cid:signature-image" alt="Signature">'
            "</body></html>"
        )
        alt.attach(MIMEText(html_content, "html", "utf-8"))

        raw = signature_image.read_bytes()
        guessed, _ = mimetypes.guess_type(str(signature_image))
        subtype = guessed.split("/")[1] if guessed and guessed.startswith("image/") else "png"
        image_part = MIMEImage(raw, _subtype=subtype)
        image_part.add_header("Content-ID", "<signature-image>")
        image_part.add_header("Content-Disposition", "inline", filename=signature_image.name)
        msg.attach(image_part)
    else:
        msg = MIMEMultipart("alternative")
        msg.attach(MIMEText(body, "plain", "utf-8"))

    msg["From"]    = sender
    msg["To"]      = mail_client
    msg["Subject"] = subject
    return msg


def send_email(smtp: smtplib.SMTP, sender: str, msg: MIMEMultipart) -> None:
    """Envoie un email via la connexion SMTP fournie."""
    smtp.sendmail(sender, msg["To"], msg.as_string())


def handle_auth_error(error: smtplib.SMTPAuthenticationError) -> None:
    """Affiche une erreur Outlook plus utile qu'une traceback brute."""
    print("\nErreur d'authentification Outlook.")
    print("Le serveur SMTP a refusé l'identifiant ou le secret fournis.")
    print("Ca arrive le plus souvent dans l'un de ces cas :")
    print("- le mot de passe enregistré dans Windows est incorrect")
    print("- le compte utilise la MFA et Outlook attend un mot de passe d'application")
    print("- l'envoi SMTP authentifié n'est pas autorisé sur ce compte")
    print("\nActions à tester :")
    print("1. Relancez : python email_bot.py setup")
    print("2. Saisissez a nouveau l'adresse Outlook exacte")
    print("3. Si la MFA est active, utilisez un mot de passe d'application")
    print("4. Si vous avez un compte Microsoft personnel recent, SMTP peut etre bloque")
    print("\nDétail serveur :")
    print(f"{error.smtp_code} {error.smtp_error.decode('utf-8', errors='replace')}")
    sys.exit(1)


def send_from_csv(csv_path: str) -> None:
    """
    Lit un fichier CSV avec les colonnes :
        mail_client, numéro_client, montant_client
    et envoie un email à chaque destinataire.
    """
    sender, password = load_credentials()
    template         = load_template()

    rows = []
    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)

    if not rows:
        print("Aucune ligne trouvée dans le CSV.")
        return

    print(f"Connexion à {SMTP_HOST}:{SMTP_PORT} …")
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.ehlo()
        smtp.starttls()
        try:
            smtp.login(sender, password)
        except smtplib.SMTPAuthenticationError as error:
            handle_auth_error(error)
        print("Connexion établie.\n")

        for row in rows:
            mail_client    = row["mail_client"].strip()
            numéro_client  = row["numéro_client"].strip()
            montant_client = row["montant_client"].strip()

            msg = build_message(sender, mail_client, numéro_client, montant_client, template)
            try:
                send_email(smtp, sender, msg)
                print(f"  ✓ Envoyé → {mail_client}  (n°{numéro_client}, {montant_client} €)")
            except Exception as e:
                print(f"  ✗ Échec  → {mail_client} : {e}")

    print("\nTerminé.")


def send_single(mail_client: str, numéro_client: str, montant_client: str) -> None:
    """Envoie un email à un seul destinataire."""
    sender, password = load_credentials()
    template         = load_template()
    msg              = build_message(sender, mail_client, numéro_client, montant_client, template)

    print(f"Connexion à {SMTP_HOST}:{SMTP_PORT} …")
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.ehlo()
        smtp.starttls()
        try:
            smtp.login(sender, password)
        except smtplib.SMTPAuthenticationError as error:
            handle_auth_error(error)
        send_email(smtp, sender, msg)

    print(f"✓ Email envoyé à {mail_client}")


# ─── Point d'entrée ───────────────────────────────────────────────────────────
if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Bot d'envoi d'emails Outlook")
    sub    = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("setup", help="Enregistrer les identifiants Outlook de manière sécurisée")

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
