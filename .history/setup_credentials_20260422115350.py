"""Compatibilité : redirige vers la commande setup du script principal."""

from email_bot import setup_credentials

if __name__ == "__main__":
    setup_credentials()
