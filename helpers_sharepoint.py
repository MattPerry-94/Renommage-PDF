import logging
import os
import re
import shutil
import configparser
import datetime
import time
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from cryptography.fernet import Fernet
from msal import ConfidentialClientApplication
from urllib.parse import quote
import requests

# Clés de chiffrement pour les mots de passe SharePoint et email
SHAREPOINT_FERNET_KEY = b'WIPVSOImL9zznQTiMR-PAC--e4m1-3F5EClMJ6oXbzg='
EMAIL_FERNET_KEY = b'g90QzoqiVCEu54eeWdv2wUQ6GrxN0knOx0Z-upI3EYk='
TENANT_ID = "2c2ab10a-7217-4b40-8641-3dade9eb9f84"

def upload_to_sharepoint(config, source_folder, valid_files=None):
    stats = {'copies': 0, 'errors': 0, 'copied_files': []}
    client_id = config['SHAREPOINT']['username']
    client_secret = config['SHAREPOINT']['password']
    sharepoint_domain = "ragnisas.sharepoint.com"
    site_path = "/sites/PlanPDFducoffrePDM"
    library_name = config['SHAREPOINT']['library']

    print(f"[LOG] Début du téléchargement vers {sharepoint_domain}{site_path}/{library_name} (via Microsoft Graph)")

    try:
        # Authentification via MSAL pour obtenir un token d'accès
        authority = f"https://login.microsoftonline.com/{TENANT_ID}"
        app = ConfidentialClientApplication(
            client_id,
            authority=authority,
            client_credential=client_secret
        )

        result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])

        if "access_token" not in result:
            print(f"[LOG] Échec du token: {result.get('error_description', 'Unknown error')}")
            print("[LOG] Vérifiez dans Azure AD:")
            print("- Client ID et Client Secret")
            print("- Permissions Sites.FullControl.All pour Microsoft Graph")
            print("- Consentement administrateur accordé")
            return False, stats

        access_token = result["access_token"]
        print("[LOG] Token Microsoft Graph obtenu avec succès")

        headers = {
            'Authorization': f'Bearer {access_token}',
            'Content-Type': 'application/json'
        }

        # Récupération des informations du site SharePoint
        site_response = requests.get(
            f"https://graph.microsoft.com/v1.0/sites/{sharepoint_domain}:{site_path}",
            headers=headers
        )

        try:
            site_response.raise_for_status()
        except requests.exceptions.HTTPError as e:
            print(f"[LOG] Erreur lors de l'accès au site: {e.response.status_code} - {e.response.text}")
            print("[LOG] Vérifiez que:")
            print("1. Le site existe bien à cette URL")
            print("2. L'application a les permissions Sites.FullControl.All")
            print("3. Le consentement administrateur a été accordé")
            return False, stats

        site = site_response.json()
        site_id = site.get('id')  # Utilise .get() pour éviter une KeyError
        if not site_id:
            print("[LOG] Impossible de récupérer l'ID du site SharePoint. Vérifiez la réponse de l'API.")
            return False, stats

        print(f"[LOG] Site ID obtenu: {site_id}")

        # Récupération des bibliothèques de documents du site
        drives_response = requests.get(
            f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives",
            headers=headers
        )

        try:
            drives_response.raise_for_status()
        except requests.exceptions.HTTPError as e:
            print(f"[LOG] Erreur lors de l'accès aux bibliothèques: {e.response.status_code} - {e.response.text}")
            return False, stats

        drives = drives_response.json().get('value', [])
        drive_id = None
        for drive in drives:
            if drive['name'].lower() == library_name.lower():
                drive_id = drive['id']
                break

        if not drive_id:
            print(f"[LOG] Bibliothèque '{library_name}' non trouvée")
            print("[LOG] Bibliothèques disponibles:")
            for drive in drives:
                print(f"- {drive['name']} (ID: {drive['id']})")
            return False, stats

        print(f"[LOG] Bibliothèque '{library_name}' trouvée (ID: {drive_id})")

        # Téléchargement des fichiers vers SharePoint (uniquement ceux dans valid_files)
        files_to_upload = valid_files if valid_files else os.listdir(source_folder)
        for fichier in files_to_upload:
            try:
                src = os.path.join(source_folder, fichier)
                if not os.path.isfile(src):
                    print(f"[LOG] {fichier} ignoré (n'est pas un fichier)")
                    continue

                print(f"[LOG] Téléchargement de {fichier} ({os.path.getsize(src)} octets)...")

                with open(src, 'rb') as f:
                    file_content = f.read()

                encoded_file_name = requests.utils.quote(fichier)
                upload_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root:/{encoded_file_name}:/content"

                upload_headers = {
                    'Authorization': f'Bearer {access_token}',
                    'Content-Type': 'application/octet-stream'
                }

                response = requests.put(upload_url, headers=upload_headers, data=file_content)

                try:
                    response.raise_for_status()
                    print(f"✅ Téléchargé: {fichier}")
                    stats['copies'] += 1
                    stats['copied_files'].append(fichier)
                except requests.exceptions.HTTPError as e:
                    print(f"❌ Erreur pour {fichier}: {e.response.status_code} - {e.response.text}")
                    stats['errors'] += 1

                time.sleep(1)

            except Exception as e:
                print(f"❌ Erreur inattendue pour {fichier}: {str(e)}")
                stats['errors'] += 1

        print(f"[LOG] Fin du traitement. {stats['copies']} fichiers téléchargés, {stats['errors']} erreurs.")
        return True, stats

    except Exception as e:
        print(f"[LOG] Erreur critique: {str(e)}")
        return False, stats



def afficher_introduction(config):
    """Affiche la configuration actuelle : dossiers source/intermédiaire, destination SharePoint et emails."""
    print("\n📌 Configuration SharePoint actuelle :")
    print(f"   → Dossier source : {config['source_folder']}")
    print(f"   → Dossier intermédiaire : {config['intermediate_folder']}")
    print(f"   → Destination SharePoint : {config['SHAREPOINT']['url']}/{quote(config['SHAREPOINT']['library'])}")
    if config.get('email_from'):
        print(f"   → Email : {config['email_from']} → {', '.join(config['email_to'])}")
    print("\n🔄 Lancement automatique du traitement SharePoint...")
    time.sleep(1)

def lire_configuration(path="tools_sharepoint.ini"):
    """Lit et déchiffre la configuration à partir du fichier INI.
    Args:
        path: Chemin vers le fichier de configuration.
    Returns:
        Dictionnaire avec les paramètres déchiffrés et validés.
    """
    config = configparser.ConfigParser()
    if not config.read(path):
        raise FileNotFoundError(f"Fichier {path} introuvable")

    # Initialisation des objets Fernet pour le déchiffrement
    fernet_sharepoint = Fernet(SHAREPOINT_FERNET_KEY)
    fernet_email = Fernet(EMAIL_FERNET_KEY)

    # Lecture et déchiffrement des paramètres
    config_default = {
        'source_folder': os.path.abspath(config.get('DEFAULT', 'source_folder', fallback='./source')),
        'intermediate_folder': os.path.abspath(config.get('DEFAULT', 'intermediate_folder', fallback='./intermediate')),
        'pause_time': int(config.get('DEFAULT', 'pause_time', fallback='300')),
        'email_from': config.get('EMAIL', 'email_from', fallback=''),
        'email_to': config.get('EMAIL', 'email_to', fallback='').split(';'),
        'smtp_server': config.get('EMAIL', 'smtp_server', fallback='smtp.office365.com'),
        'smtp_port': int(config.get('EMAIL', 'smtp_port', fallback='587')),
        'SHAREPOINT': {
            'url': config.get('SHAREPOINT', 'url', fallback=''),
            'username': config.get('SHAREPOINT', 'username', fallback=''),
            'library': config.get('SHAREPOINT', 'library', fallback='DocumentsPartages'),
            'password': ''
        }
    }

    # Déchiffrement du Client Secret SharePoint
    encrypted_sharepoint_secret = config.get('SHAREPOINT', 'password', fallback='')
    if encrypted_sharepoint_secret:
        try:
            config_default['SHAREPOINT']['password'] = fernet_sharepoint.decrypt(
                encrypted_sharepoint_secret.encode()).decode()
        except Exception as e:
            raise ValueError(f"Erreur de déchiffrement du Client Secret SharePoint: {str(e)}")

    # Déchiffrement du mot de passe email
    encrypted_email_password = config.get('EMAIL', 'email_password', fallback='')
    config_default['email_password'] = ''
    if encrypted_email_password:
        try:
            config_default['email_password'] = fernet_email.decrypt(
                encrypted_email_password.encode()).decode()
        except Exception as e:
            raise ValueError(f"Erreur de déchiffrement du mot de passe email: {str(e)}")

    # Création des dossiers s'ils n'existent pas
    os.makedirs(config_default['source_folder'], exist_ok=True)
    os.makedirs(config_default['intermediate_folder'], exist_ok=True)

    return config_default

def envoyer_email(config, stats, error_files=None):
    """Envoie un email de récapitulatif avec les fichiers en erreur ou un message de succès."""
    if not config['email_from'] or not config['email_to'] or not config['email_password']:
        print("\nℹ️ Configuration email incomplète - envoi ignoré")
        return False

    try:
        print("\n📧 Préparation de l'email de récapitulatif SharePoint...")
        sujet = f"📊 Rapport SharePoint - {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}"

        # Préparation des parties conditionnelles
        erreurs_html = ""
        if stats.get("erreurs", 0) > 0:
            # Liste des fichiers en erreur
            fichiers_erreurs_html = ""
            if error_files:
                fichiers_erreurs_html = "<ul>" + "".join(f"<li><code>{fichier}</code></li>" for fichier in error_files) + "</ul>"
            else:
                fichiers_erreurs_html = "<p>Aucun fichier spécifique en erreur répertorié.</p>"

            erreurs_html = f'''
            <h3 style="color: #e74c3c;">Erreurs rencontrées :</h3>
            <p style="margin: 5px 0 15px 0; padding-left: 15px;">
                Nombre d'erreurs : {stats["erreurs"] if stats["erreurs"] >= 0 else "1 (critique)"}<br>
                <strong>Fichiers concernés :</strong>
            </p>
            {fichiers_erreurs_html}
            '''

        # Section "Statut des erreurs" à la fin du mail
        statut_erreurs_html = ""
        if stats.get('erreurs', 0) == 0:
            statut_erreurs_html = '''
            <div style="background-color: #e8f8f0; padding: 15px; border-radius: 8px; border-left: 4px solid #2ecc71; margin-top: 20px;">
                <p style="margin: 0; font-weight: bold; color: #27ae60;">
                    ✅ Aucun problème détecté
                </p>
                <p style="margin: 5px 0 0 0; color: #27ae60;">
                    Tous les fichiers ont été traités sans erreur.
                </p>
            </div>
            '''
        elif stats.get('erreurs', 0) > 0:
            statut_erreurs_html = '''
            <div style="background-color: #fdecea; padding: 15px; border-radius: 8px; border-left: 4px solid #e74c3c; margin-top: 20px;">
                <p style="margin: 0; font-weight: bold; color: #e74c3c;">
                    ⚠️ Des erreurs ont été rencontrées
                </p>
                <p style="margin: 5px 0 0 0; color: #e74c3c;">
                    Voir la section "Erreurs rencontrées" pour plus de détails.
                </p>
            </div>
            '''
        else:
            statut_erreurs_html = '''
            <div style="background-color: #fdecea; padding: 15px; border-radius: 8px; border-left: 4px solid #e74c3c; margin-top: 20px;">
                <p style="margin: 0; font-weight: bold; color: #e74c3c;">
                    ❌ Erreur critique
                </p>
                <p style="margin: 5px 0 0 0; color: #e74c3c;">
                    Le traitement a été interrompu. Vérifiez les logs pour plus d'informations.
                </p>
            </div>
            '''

        conclusion_msg = ""
        conclusion_desc = ""
        if stats.get('erreurs', 0) == 0:
            conclusion_msg = "✅ Traitement SharePoint terminé avec succès !"
            conclusion_desc = "Tous les fichiers ont été traités correctement."
        elif stats.get('erreurs', 0) > 0:
            conclusion_msg = "⚠️ Traitement SharePoint terminé avec des erreurs"
            conclusion_desc = "Certains fichiers ont rencontré des problèmes."
        else:
            conclusion_msg = "❌ Traitement SharePoint interrompu (erreur critique)"
            conclusion_desc = "Le traitement a été interrompu."

        body = f"""
        <html>
            <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6; margin: 0; padding: 0;">
                <div style="max-width: 600px; margin: 0 auto; padding: 20px;">
                    <div style="background-color: #f5f5f5; padding: 20px; border-radius: 8px; border: 1px solid #ddd;">
                        <div style="text-align: center; margin-bottom: 20px;">
                            <h1 style="color: #2c3e50; font-size: 24px; margin-bottom: 5px;">📊 Rapport SharePoint</h1>
                            <p style="color: #7f8c8d; font-size: 14px; margin: 0;">Généré le {datetime.datetime.now().strftime('%d/%m/%Y à %H:%M')}</p>
                        </div>
                        <div style="background-color: white; padding: 20px; border-radius: 8px; border: 1px solid #ddd;">
                            <h2 style="color: #3498db; border-bottom: 2px solid #3498db; padding-bottom: 10px; margin-top: 0;">Détails</h2>
                            <table style="width: 100%; margin-bottom: 20px;">
                                <tr>
                                    <td style="width: 120px; font-weight: bold; color: #2c3e50; vertical-align: top;">Source :</td>
                                    <td style="padding-left: 10px;">{config['source_folder']}</td>
                                </tr>
                                <tr>
                                    <td style="width: 120px; font-weight: bold; color: #2c3e50; vertical-align: top;">Intermédiaire :</td>
                                    <td style="padding-left: 10px;">{config['intermediate_folder']}</td>
                                </tr>
                                <tr>
                                    <td style="width: 120px; font-weight: bold; color: #2c3e50; vertical-align: top;">Destination :</td>
                                    <td style="padding-left: 10px;">SharePoint: {config['SHAREPOINT']['url']}/{config['SHAREPOINT']['library']}</td>
                                </tr>
                                <tr>
                                    <td style="width: 120px; font-weight: bold; color: #2c3e50;">Total fichiers :</td>
                                    <td style="padding-left: 10px;">{stats.get('total', 0)}</td>
                                </tr>
                            </table>
                            <h2 style="color: #3498db; border-bottom: 2px solid #3498db; padding-bottom: 10px;">Statistiques</h2>
                            <table style="width: 100%; border-collapse: collapse; margin-bottom: 20px;">
                                <tr style="background-color: #3498db; color: white;">
                                    <th style="padding: 10px; text-align: left;">Type</th>
                                    <th style="padding: 10px; text-align: center;">Quantité</th>
                                </tr>
                                <tr>
                                    <td style="padding: 10px; border: 1px solid #ddd;">Fichiers renommés</td>
                                    <td style="padding: 10px; border: 1px solid #ddd; text-align: center;">{stats.get('renommes', 0)}</td>
                                </tr>
                                <tr>
                                    <td style="padding: 10px; border: 1px solid #ddd;">Fichiers téléchargés</td>
                                    <td style="padding: 10px; border: 1px solid #ddd; text-align: center;">{stats.get('copies', 0)}</td>
                                </tr>
                                <tr style="background-color: #f8f9fa;">
                                    <td style="padding: 10px; border: 1px solid #ddd;">Erreurs</td>
                                    <td style="padding: 10px; border: 1px solid #ddd; text-align: center; font-weight: bold; color: {'#e74c3c' if stats.get('erreurs', 0) > 0 else '#27ae60' if stats.get('erreurs', 0) == 0 else '#e74c3c'}">{stats.get('erreurs', 'Critique') if stats.get('erreurs', 0) >= 0 else 'Critique'}</td>
                                </tr>
                            </table>
                            <h2 style="color: #3498db; border-bottom: 2px solid #3498db; padding-bottom: 10px;">Détails des opérations</h2>
                            <h3 style="color: #2c3e50; margin-top: 0;">Fichiers renommés :</h3>
                            <p style="margin: 5px 0 15px 0; padding-left: 15px;">
                                Format attendu : <code>123 456.pdf</code><br>
                                Fichiers conformes : {stats.get('total', 0) - stats.get('renommes', 0)}<br>
                                Fichiers corrigés : {stats.get('renommes', 0)}
                            </p>
                            {'<p style="margin: 5px 0 15px 0; padding-left: 15px;"><strong>Liste des fichiers renommés :</strong><br>' +
                            '<br>'.join([f'→ {f}' for f in stats.get('renamed_files', [])]) + '</p>' if stats.get('renamed_files') else ''}
                            <h3 style="color: #2c3e50;">Fichiers supprimés :</h3>
                            <p style="margin: 5px 0 15px 0; padding-left: 15px;">
                                Fichiers non conformes supprimés : {stats.get('supprimes', 0)}
                            </p>
                            {'<p style="margin: 5px 0 15px 0; padding-left: 15px;"><strong>Liste des fichiers supprimés :</strong><br>' +
                            '<br>'.join([f'→ {f}' for f in stats.get('deleted_files', [])]) + '</p>' if stats.get('deleted_files') else ''}
                            <h3 style="color: #2c3e50;">Fichiers téléchargés :</h3>
                            <p style="margin: 5px 0 15px 0; padding-left: 15px;">
                                Fichiers téléchargés vers SharePoint : {stats.get('copies', 0)}
                            </p>
                            {'<p style="margin: 5px 0 15px 0; padding-left: 15px;"><strong>Liste des fichiers téléchargés :</strong><br>' +
                            '<br>'.join([f'→ {f}' for f in stats.get('copied_files', [])]) + '</p>' if stats.get('copied_files') else ''}
                            {erreurs_html}
                            <div style="background-color: #e8f4fc; padding: 15px; border-radius: 8px; border-left: 4px solid #3498db;">
                                <p style="margin: 0; font-weight: bold;">
                                    {conclusion_msg}
                                </p>
                                <p style="margin: 5px 0 0 0;">
                                    {conclusion_desc}
                                </p>
                            </div>
                            {statut_erreurs_html}
                        </div>
                        <div style="text-align: center; margin-top: 20px; padding-top: 15px; border-top: 1px solid #ddd; color: #7f8c8d; font-size: 14px;">
                            Rapport généré automatiquement par le système SharePoint
                        </div>
                    </div>
                </div>
            </body>
        </html>
        """

        # Création et envoi du message
        msg = MIMEMultipart()
        msg['From'] = config['email_from']
        msg['To'] = ", ".join(config['email_to'])
        msg['Subject'] = sujet
        msg.attach(MIMEText(body, 'html'))

        # Connexion et envoi via SMTP
        with smtplib.SMTP(config['smtp_server'], config['smtp_port']) as server:
            server.starttls()
            server.login(config['email_from'], config['email_password'])
            server.send_message(msg)
        logging.info("📧 Email envoyé avec succès!")
        return True
    except smtplib.SMTPAuthenticationError:
        logging.error("\n❌ Erreur d'authentification - Vérifiez que :")
        logging.error("   1. Votre mot de passe est correct")
        logging.error("   2. Vous utilisez bien smtp.office365.com comme serveur")
        logging.error("   3. Votre compte autorise les connexions sécurisées")
        return False
    except Exception as e:
        logging.error(f"\n❌ Erreur lors de l'envoi d'email: {str(e)}")
        return False

def traiter_dossier(config):
    """Traite les fichiers : copie, renommage, téléchargement vers SharePoint et nettoyage.
    Args:
        config: Configuration actuelle.
    Returns:
        Tuple (booléen indiquant si des fichiers ont été traités, dictionnaire de statistiques).
    """
    pattern = re.compile(r'^(\d{3})[ _](\d{3})')
    stats = {
        'renommes': 0,
        'supprimes': 0,
        'copies': 0,
        'copies_inter': 0,
        'erreurs': 0,
        'total': 0,
        'renamed_files': [],
        'copied_files': [],
        'valid_files': []  # Nouvelle liste pour les fichiers valides
    }
    error_files = []
    valid_files = []  # Liste des fichiers valides à télécharger

    try:
        # Étape 1 : Copie des fichiers vers le dossier intermédiaire
        logging.info("\n📂 Copie des fichiers vers dossier intermédiaire...")
        for nom_fichier in os.listdir(config['source_folder']):
            if pattern.search(nom_fichier):
                try:
                    src = os.path.join(config['source_folder'], nom_fichier)
                    dst = os.path.join(config['intermediate_folder'], nom_fichier)
                    if os.path.isfile(src):
                        shutil.copy2(src, dst)
                        logging.info(f"  📄 Copié vers intermédiaire: {nom_fichier}")
                        stats['copies_inter'] += 1
                        valid_files.append(nom_fichier)  # Ajoute à la liste des valides
                except Exception as e:
                    logging.error(f"  ❌ Erreur copie intermédiaire: {nom_fichier} - {str(e)[:50]}...")
                    stats['erreurs'] += 1
                    error_files.append(nom_fichier)

        logging.info(f"\n⏳ Pause de {config['pause_time']} secondes pour synchronisation serveur...")
        for remaining in range(config['pause_time'], 0, -1):
            mins, secs = divmod(remaining, 60)
            print(f"  Temps restant: {mins:02d}:{secs:02d}", end='\r')
            time.sleep(1)
        print(f"  Reprise du traitement...                     ")

        # Étape 2 : Vérification et traitement des fichiers
        logging.info("\n🔄 Traitement des fichiers dans le dossier intermédiaire...")
        stats['total'] = len([f for f in os.listdir(config['intermediate_folder'])
                            if os.path.isfile(os.path.join(config['intermediate_folder'], f))])
        fichier_a_traiter = False
        for nom_fichier in os.listdir(config['intermediate_folder']):
            if os.path.isfile(os.path.join(config['intermediate_folder'], nom_fichier)):
                match = pattern.search(nom_fichier)
                if not match:
                    fichier_a_traiter = True
                    break
                elif nom_fichier != f"{match.group(1)} {match.group(2)}.pdf":
                    fichier_a_traiter = True
                    break
        if not fichier_a_traiter:
            logging.info("✅ Tous les fichiers sont déjà au bon format!")
            # Ne télécharger que les fichiers valides
            valid_files_inter = [f for f in os.listdir(config['intermediate_folder'])
                                if os.path.isfile(os.path.join(config['intermediate_folder'], f))]
            logging.info("\n📂 Téléchargement vers SharePoint (fichiers valides)...")
            success, sharepoint_stats = upload_to_sharepoint(config, config['intermediate_folder'], valid_files=valid_files_inter)
            stats['copies'] = sharepoint_stats['copies']
            stats['copied_files'] = sharepoint_stats['copied_files']
            stats['erreurs'] += sharepoint_stats['errors']
            return False, stats

        # Renommage des fichiers non conformes
        for nom_fichier in os.listdir(config['intermediate_folder']):
            chemin_fichier = os.path.join(config['intermediate_folder'], nom_fichier)
            if os.path.isfile(chemin_fichier):
                try:
                    match = pattern.search(nom_fichier)
                    if not match:
                        os.remove(chemin_fichier)
                        logging.info(f"  🗑️ Supprimé: {nom_fichier}")
                        stats['supprimes'] += 1
                        if nom_fichier in valid_files:
                            valid_files.remove(nom_fichier)  # Retire si supprimé
                    else:
                        nouveau_nom = f"{match.group(1)} {match.group(2)}.pdf"
                        if nom_fichier != nouveau_nom:
                            nouveau_chemin = os.path.join(config['intermediate_folder'], nouveau_nom)
                            if os.path.exists(nouveau_chemin):
                                os.remove(nouveau_chemin)
                            os.rename(chemin_fichier, nouveau_chemin)
                            logging.info(f"  🔄 Renommé: {nom_fichier} → {os.path.basename(nouveau_chemin)}")
                            stats['renommes'] += 1
                            stats['renamed_files'].append(f"{nom_fichier} → {os.path.basename(nouveau_chemin)}")
                            # Mettre à jour la liste des fichiers valides
                            if nom_fichier in valid_files:
                                valid_files.remove(nom_fichier)
                                valid_files.append(os.path.basename(nouveau_chemin))
                except Exception as e:
                    logging.error(f"  ❌ Erreur traitement: {nom_fichier} - {str(e)[:50]}...")
                    stats['erreurs'] += 1
                    error_files.append(nom_fichier)
                    if nom_fichier in valid_files:
                        valid_files.remove(nom_fichier)  # Retire si erreur

        logging.info(f"\n⏳ Pause de {config['pause_time']} secondes pour synchronisation serveur...")
        for remaining in range(config['pause_time'], 0, -1):
            mins, secs = divmod(remaining, 60)
            print(f"  Temps restant: {mins:02d}:{secs:02d}", end='\r')
            time.sleep(1)
        print(f"  Reprise du traitement...                     ")

        # Étape 3 : Téléchargement vers SharePoint (uniquement les fichiers valides)
        logging.info("\n📂 Téléchargement vers SharePoint (fichiers valides)...")
        success, sharepoint_stats = upload_to_sharepoint(config, config['intermediate_folder'], valid_files=valid_files)
        stats['copies'] = sharepoint_stats['copies']
        stats['copied_files'] = sharepoint_stats['copied_files']
        stats['erreurs'] += sharepoint_stats['errors']

    except Exception as e:
        logging.critical(f"❌ Erreur critique lors du traitement: {e}", exc_info=True)
        stats['erreurs'] = -1

        logging.info(f"\n⏳ Pause de {config['pause_time']} secondes pour synchronisation serveur...")
        for remaining in range(config['pause_time'], 0, -1):
            mins, secs = divmod(remaining, 60)
            print(f"  Temps restant: {mins:02d}:{secs:02d}", end='\r')
            time.sleep(1)
        print(f"  Reprise du traitement...                     ")

    # Nettoyage du dossier intermédiaire
    try:
        logging.info("\n🧹 Nettoyage du dossier intermédiaire...")
        deleted_count = 0
        error_count = 0
        for fichier in os.listdir(config['intermediate_folder']):
            fichier_path = os.path.join(config['intermediate_folder'], fichier)
            try:
                if os.path.isfile(fichier_path):
                    os.remove(fichier_path)
                    deleted_count += 1
                    logging.info(f"  🗑️ Supprimé: {fichier}")
            except Exception as e:
                logging.warning(f"  ⚠️ Impossible de supprimer {fichier}: {str(e)}")
                error_count += 1
        logging.info(f"\n  Nettoyage terminé: {deleted_count} fichiers supprimés, {error_count} erreurs")
        
        # Suppression du dossier intermédiaire lui-même
        try:
            os.rmdir(config['intermediate_folder'])
            logging.info(f"  🗑️ Dossier intermédiaire supprimé: {config['intermediate_folder']}")
        except OSError as e:
             logging.warning(f"  ⚠️ Le dossier intermédiaire n'a pas pu être supprimé (peut-être pas vide ?): {e}")

    except Exception as e:
        logging.error(f"\n⚠️ Problème lors du nettoyage: {str(e)}")

    if error_files:
        logging.warning(f"\n⚠️ Certains fichiers ont posé problème: {', '.join(error_files[:5])}" + ("..." if len(error_files) > 5 else ""))
    elif stats['erreurs'] > 0:
        logging.warning("\n⚠️ Certaines opérations ont échoué (voir détails ci-dessus)")
    return True, stats
