"""
Bot d'envoi d'emails Outlook.
Utilise le Windows Credential Manager pour les identifiants (via keyring).
Exécutez d'abord setup_credentials.py pour enregistrer vos identifiants.
"""

import smtplib
import keyring
import csv
import sys
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from pathlib import Path

# ─── Configuration ────────────────────────────────────────────────────────────
SERVICE_NAME   = "email_bot_outlook"
SMTP_HOST      = "smtp.office365.com"
SMTP_PORT      = 587
TEMPLATE_FILE  = Path(__file__).parent / "template_email.txt"
# ──────────────────────────────────────────────────────────────────────────────


def load_credentials() -> tuple[str, str]:
    """Récupère les identifiants depuis le Windows Credential Manager."""
    email    = keyring.get_password(SERVICE_NAME, "email")
    password = keyring.get_password(SERVICE_NAME, "password")
    if not email or not password:
        print("Erreur : identifiants introuvables.")
        print("Exécutez d'abord : python setup_credentials.py")
        sys.exit(1)
    return email, password


def load_template() -> str:
    """Charge le template d'email depuis le fichier texte."""
    if not TEMPLATE_FILE.exists():
        print(f"Erreur : template introuvable → {TEMPLATE_FILE}")
        sys.exit(1)
    return TEMPLATE_FILE.read_text(encoding="utf-8")


def build_message(sender: str, mail_client: str, numéro_client: str, montant_client: str, template: str) -> MIMEMultipart:
    """Construit le message email à partir du template."""
    lines       = template.splitlines()
    subject_raw = lines[0].replace("Objet :", "").strip()
    body        = "\n".join(lines[2:])  # saute la ligne "Objet :" et la ligne vide

    subject = subject_raw.format(numéro_client=numéro_client, montant_client=montant_client)
    body    = body.format(numéro_client=numéro_client, montant_client=montant_client)

    msg = MIMEMultipart("alternative")
    msg["From"]    = sender
    msg["To"]      = mail_client
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain", "utf-8"))
    return msg


def send_email(smtp: smtplib.SMTP, sender: str, msg: MIMEMultipart) -> None:
    """Envoie un email via la connexion SMTP fournie."""
    smtp.sendmail(sender, msg["To"], msg.as_string())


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
        smtp.login(sender, password)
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
        smtp.login(sender, password)
        send_email(smtp, sender, msg)

    print(f"✓ Email envoyé à {mail_client}")


# ─── Point d'entrée ───────────────────────────────────────────────────────────
if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Bot d'envoi d'emails Outlook")
    sub    = parser.add_subparsers(dest="command", required=True)

    # Commande : envoi unique
    p_single = sub.add_parser("single", help="Envoyer un email à un seul destinataire")
    p_single.add_argument("--mail",    required=True, help="Email du client")
    p_single.add_argument("--numero",  required=True, help="Numéro client")
    p_single.add_argument("--montant", required=True, help="Montant (ex: 150.00)")

    # Commande : envoi en masse depuis CSV
    p_csv = sub.add_parser("csv", help="Envoyer depuis un fichier CSV")
    p_csv.add_argument("--file", required=True, help="Chemin vers le fichier CSV")

    args = parser.parse_args()

    if args.command == "single":
        send_single(args.mail, args.numero, args.montant)
    elif args.command == "csv":
        send_from_csv(args.file)
