# Email Bot Outlook (Microsoft Graph OAuth2)

Ce projet envoie des emails personnalisés avec un compte Outlook.
Il utilise Microsoft Graph + OAuth2 pour eviter les erreurs d'authentification SMTP.

## Stack technique

- Python 3: langage principal du script CLI.
- Microsoft Graph API: envoi des emails via `POST /me/sendMail`.
- OAuth2 Device Code Flow: connexion securisee avec code a valider dans le navigateur.
- keyring (Windows Credential Manager): stockage securise du `client_id` et du `refresh_token`.
- requests: appels HTTP vers Microsoft Identity et Microsoft Graph.
- CSV + template texte: personnalisation des emails en masse.

## Installation

```powershell
pip install -r requirements.txt
```

## Pre-requis Azure (une seule fois)

1. Creer une App Registration dans Azure.
2. Dans **Authentication**:
   - Ajouter la plateforme **Mobile and desktop applications**
   - Ajouter l'URI: `https://login.microsoftonline.com/common/oauth2/nativeclient`
   - Mettre **Allow public client flows** sur `Yes`
3. Dans **API permissions**:
   - Microsoft Graph -> Delegated permissions -> `Mail.Send`
4. Copier l'**Application (client) ID**.

## Commandes importantes

### 1) Configuration OAuth2 (obligatoire avant envoi)

```powershell
python email_bot.py setup
```

Usage:
- Collez le `Client ID` de votre app Azure.
- Ouvrez l'URL affichee et entrez le code utilisateur.
- Le token est stocke de facon securisee via keyring.

### 2) Envoi a un seul destinataire

```powershell
python email_bot.py single --mail client@example.com --numero C-00123 --montant 250.00
```

Usage:
- `--mail`: adresse du destinataire
- `--numero`: numero client injecte dans le template
- `--montant`: montant injecte dans le template

### 3) Envoi en masse depuis un CSV

```powershell
python email_bot.py csv --file clients_exemple.csv
```

Format attendu du CSV:

```csv
mail_client,numéro_client,montant_client
client1@example.com,C-00123,250.00
client2@example.com,C-00456,99.90
```

## Fichiers du projet

- `email_bot.py`: script principal CLI (setup + envoi single/csv).
- `template_email.txt`: modele de sujet/corps avec placeholders.
- `clients_exemple.csv`: exemple de fichier d'envoi en masse.
- `requirements.txt`: dependances Python.

## Personnalisation du template

Dans `template_email.txt`, utilisez les variables:
- `{numéro_client}`
- `{montant_client}`

Le sujet est lu sur la premiere ligne (`Objet : ...`) et le corps sur le reste du fichier.

## Depannage rapide

- Si `setup` echoue avec `AADSTS70002`:
  - Verifiez la plateforme Mobile/Desktop et `Allow public client flows = Yes`.
- Si l'envoi echoue avec erreur Graph API:
  - Verifiez la permission `Mail.Send` et le compte Microsoft utilise pendant le setup.
