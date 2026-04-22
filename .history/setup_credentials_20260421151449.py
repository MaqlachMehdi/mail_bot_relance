"""
Script de configuration des identifiants Outlook.
À exécuter UNE SEULE FOIS pour stocker vos identifiants dans le Windows Credential Manager.
"""

import keyring
import getpass

SERVICE_NAME = "email_bot_outlook"

def setup_credentials():
    print("=== Configuration des identifiants Outlook ===\n")
    email = input("Entrez votre adresse email Outlook : ").strip()
    password = getpass.getpass("Entrez votre mot de passe (ou mot de passe d'application) : ")

    keyring.set_password(SERVICE_NAME, "email", email)
    keyring.set_password(SERVICE_NAME, "password", password)

    print("\n✓ Identifiants stockés de manière sécurisée dans le Windows Credential Manager.")
    print("  Vous pouvez vérifier dans : Panneau de configuration > Gestionnaire d'informations d'identification")

if __name__ == "__main__":
    setup_credentials()
