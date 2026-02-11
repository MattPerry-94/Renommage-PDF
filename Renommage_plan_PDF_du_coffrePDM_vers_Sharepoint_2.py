import sys
import logging
from pathlib import Path

# Ajoute le chemin des fichiers intégrés au sys.path si le script est compilé en EXE (PyInstaller)
if getattr(sys, 'frozen', False):
    sys.path.append(sys._MEIPASS)

# Import des fonctions depuis le module helpers_sharepoint.py
from helpers_sharepoint import afficher_introduction, lire_configuration, envoyer_email, traiter_dossier



def setup_logging():
    """Configure le système de logs."""
    if getattr(sys, 'frozen', False):
        log_path = Path(sys.executable).parent / "historique_traitement.log"
    else:
        log_path = Path(__file__).parent / "historique_traitement.log"

    print(f"\n--- DIAGNOSTIC LOGS ---")
    print(f"📍 Le fichier de log DOIT être ici : {log_path}")
    
    # Réinitialise les handlers existants pour éviter les conflits
    root = logging.getLogger()
    if root.handlers:
        for handler in root.handlers:
            root.removeHandler(handler)
        
    try:
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            datefmt='%d/%m/%Y %H:%M:%S',
            handlers=[
                logging.FileHandler(log_path, encoding='utf-8', mode='a'),
                logging.StreamHandler(sys.stdout)
            ]
        )
        logging.info(f"Démarrage du script - Fichier de log : {log_path}")
        print("✅ Système de logs initialisé.")
        print("-----------------------\n")
    except Exception as e:
        print(f"❌ ERREUR CRITIQUE : Impossible de créer le fichier de log !")
        print(f"Raison : {e}")
        print("-----------------------\n")


def get_config_path():
    """Retourne le chemin du fichier de configuration tools_sharepoint.ini."""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent / "tools_sharepoint.ini"
    else:
        return Path(__file__).parent / "tools_sharepoint.ini"



def main(path):

    """Fonction principale : lit la configuration, traite les fichiers et envoie un email récapitulatif.
    Args:
        path: Chemin vers le fichier de configuration.
    """

    try:
        # Lecture de la configuration et affichage de l'introduction
        config = lire_configuration(path)
        afficher_introduction(config)

        # Traitement des fichiers et récupération des statistiques
        success, stats = traiter_dossier(config)

        # Affichage du résumé du traitement
        logging.info("\n📊 --- Résumé du traitement SharePoint ---")
        logging.info(f"🔄 Fichiers renommés: {stats['renommes']}")
        logging.info(f"🗑️ Fichiers supprimés: {stats['supprimes']}")
        logging.info(f"📥 Fichiers copiés: {stats['copies']}")
        logging.info(f"❌ Erreurs: {stats['erreurs']}")

        # Envoi de l'email récapitulatif
        envoyer_email(config, stats)

        # Message final selon le résultat du traitement
        if stats['erreurs'] == -1:
            logging.error("\n❌ Traitement terminé avec des erreurs critiques!")
        elif success:
            logging.info("\n🎉 Traitement SharePoint terminé avec succès!")
        else:
            logging.info("\nℹ️ Aucun traitement nécessaire (fichiers déjà conformes)")

    except Exception as e:
        # Gestion des erreurs inattendues
        logging.critical(f"\n❌ Erreur inattendue: {e}", exc_info=True)
        logging.critical("Le script s'est arrêté de manière inattendue")

    finally:
        # Pause avant fermeture si le script n'est pas compilé en EXE
        if not getattr(sys, 'frozen', False):  # Si pas en mode EXE
            print("\nTraitement terminé. Appuyez sur ENTRÉE pour fermer...")
            input()
        
        if getattr(sys, 'frozen', False):
             # Même en mode EXE, on peut vouloir une pause si lancé depuis console, 
             # mais généralement on veut que la fenêtre reste ouverte en cas de double clic
             # si c'est une app console.
             # Le code original ne faisait pas de pause en mode frozen ?
             # Ligne 80: if not getattr(sys, 'frozen', False): ...
             # Donc en mode EXE, ça se fermait tout de suite ?
             # L'utilisateur veut peut-être voir les logs.
             # Je vais laisser tel quel pour la pause, mais remplacer les prints d'erreur.
             pass


if __name__ == "__main__":
    # Configuration des logs
    setup_logging()

    # Récupération du chemin du fichier de configuration
    config_path = get_config_path()

    # Vérification de l'existence du fichier de configuration
    if not config_path.exists():
        logging.error(f"❌ Erreur : Le fichier 'tools_sharepoint.ini' est introuvable dans le dossier : {config_path.parent}")
        logging.error("→ Veuillez placer le fichier 'tools_sharepoint.ini' dans le même dossier que l'exécutable.")
        input("Appuyez sur ENTRÉE pour quitter...")
        sys.exit(1)

    logging.info(f"Utilisation du fichier de configuration: {config_path}")
    main(path=config_path)
