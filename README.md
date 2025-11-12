# Description du Projet

Ce projet est une application web Flask conçue pour analyser (parser) des fichiers texte en utilisant des configurations XML. Elle permet aux utilisateurs de télécharger des fichiers TXT, de sélectionner une configuration de parser XML, et d'exporter les données analysées au format Excel.

## Fonctionnalités Détaillées

- **Gestion des configurations de parser XML** : Interface web complète pour créer, modifier et gérer des configurations XML complexes
- **Téléchargement et analyse de fichiers TXT** : Support pour l'upload de fichiers texte volumineux (jusqu'à 200MB)
- **Support pour l'analyse hiérarchique du corps (body)** : Structure multi-niveaux avec niveaux, groupes et colonnes
- **Export des données analysées vers des fichiers Excel multi-feuilles** : Génération automatique de fichiers Excel avec feuilles séparées
- **Interface web pour la gestion des configurations** : Pages dédiées pour administration et utilisation finale
- **Support pour les types de parser** : body uniquement ou header-body-footer complet
- **Validation automatique des longueurs de sections** : Vérification que les configurations respectent les contraintes de longueur
- **Import de configurations depuis Excel** : Possibilité d'importer des configurations pré-existantes depuis des fichiers Excel
- **Architecture modulaire** : Séparation claire entre interface admin et interface utilisateur final

## Prérequis Système

- **Système d'exploitation** : Windows 10/11, macOS, ou Linux
- **Python** : Version 3.8 ou supérieure (recommandé : 3.9 ou 3.10)
- **Navigateur web** : Chrome, Firefox, Edge, ou Safari (version récente)
- **Espace disque** : Au minimum 500MB libres pour les fichiers temporaires

## Installation Détaillée

### Étape 1 : Installation de Python

Si Python n'est pas installé sur votre système :

#### Pour Windows :
1. Rendez-vous sur le site officiel : https://www.python.org/downloads/
2. Téléchargez la version **Python 3.9.7** (ou supérieure) pour Windows
3. Lancez l'installateur
4. **IMPORTANT** : Cochez "Add Python to PATH" pendant l'installation
5. Vérifiez l'installation en ouvrant l'invite de commande et tapant :
   ```
   python --version
   ```

#### Pour macOS :
1. Rendez-vous sur : https://www.python.org/downloads/
2. Téléchargez Python 3.9.7 pour macOS
3. Ouvrez le fichier .pkg et suivez les instructions
4. Vérifiez avec :
   ```
   python3 --version
   ```

#### Pour Linux (Ubuntu/Debian) :
```bash
sudo apt update
sudo apt install python3.9 python3.9-venv python3-pip
python3 --version
```

### Étape 2 : Téléchargement du Projet

1. Téléchargez tous les fichiers du projet dans un dossier de votre choix
2. Créez un dossier nommé `parsing_app` sur votre bureau ou dans vos documents
3. Placez tous les fichiers suivants dans ce dossier :
   - `app.py`
   - `requirements.txt`
   - Dossier `templates/` avec tous ses fichiers
   - Dossier `static/` avec tous ses fichiers
   - Dossier `configs/` (vide initialement)
   - Dossier `uploads/` (vide initialement)

### Étape 3 : Installation des Bibliothèques

#### Méthode 1 : Installation automatique (Recommandée)
1. Ouvrez l'invite de commande (Windows) ou le terminal (macOS/Linux)
2. Naviguez vers le dossier du projet :
   ```bash
   cd chemin/vers/votre/dossier/parsing_app
   ```
3. Installez les dépendances :
   ```bash
   pip install -r requirements.txt
   ```

#### Méthode 2 : Installation manuelle avec versions spécifiques
Si vous préférez installer manuellement ou si vous avez des problèmes avec requirements.txt :

```bash
pip install Flask==2.3.3
pip install pandas==1.5.3
pip install openpyxl==3.0.10
pip install Werkzeug==2.3.7
```

### Étape 4 : Vérification de l'Installation

Après l'installation, vérifiez que tout fonctionne :

```bash
python -c "import flask, pandas, openpyxl; print('Toutes les bibliothèques sont installées correctement')"
```

Les bibliothèques installées sont :
- **Flask 2.3.3** : Framework web pour l'application
- **pandas 1.5.3** : Manipulation et analyse de données
- **openpyxl 3.0.10** : Lecture/écriture de fichiers Excel
- **Werkzeug 2.3.7** : Outil WSGI pour Flask

## Étapes pour Lancer le Projet

### Démarrage de l'Application

1. **Ouvrez l'invite de commande ou le terminal** :
   - **Windows** : Recherchez "cmd" ou "Invite de commandes"
   - **macOS** : Ouvrez "Terminal" depuis Applications > Utilitaires
   - **Linux** : Ouvrez votre terminal habituel

2. **Naviguez vers le dossier du projet** :
   ```bash
   cd Bureau/parsing_app
   ```
   *(Remplacez "Bureau" par le chemin exact où vous avez placé le dossier)*

3. **Lancez l'application** :
   ```bash
   python app.py
   ```

4. **Vérifiez le démarrage** :
   Vous devriez voir un message comme :
   ```
   * Running on http://127.0.0.1:5000/ (Press CTRL+C to quit)
   [INFO] MAX_CONTENT_LENGTH = 209715200 bytes
   ```

### Accès à l'Application

1. **Ouvrez votre navigateur web** (Chrome, Firefox, Edge, etc.)

2. **Allez à l'adresse** : http://127.0.0.1:5000

3. **L'application est maintenant accessible** :
   - Page d'accueil : Liste des configurations
   - Interface admin : Gestion des parseurs XML
   - Interface utilisateur : Upload et parsing de fichiers

### Utilisation de Base

#### Pour les Administrateurs (Configuration)
1. Cliquez sur "Nouvelle configuration"
2. Remplissez le nom et les paramètres
3. Définissez les colonnes pour chaque section (Header/Body/Footer)
4. Sauvegardez la configuration

#### Pour les Utilisateurs Finaux
1. Allez à la page "/user" ou cliquez sur le lien approprié
2. Téléchargez votre fichier TXT
3. Sélectionnez un parseur dans la liste
4. Cliquez sur "Télécharger Excel"
5. Le fichier Excel sera automatiquement téléchargé

### Arrêt de l'Application

Pour arrêter l'application :
- Dans le terminal, appuyez sur `Ctrl + C` (Windows/Linux) ou `Cmd + C` (macOS)
- La fenêtre du terminal se fermera ou retournera à l'invite de commande

### Dépannage

#### Problème : "python n'est pas reconnu"
- Vérifiez que Python est bien installé et ajouté au PATH
- Essayez `python3` au lieu de `python`

#### Problème : "Module not found"
- Vérifiez que vous êtes dans le bon dossier
- Réinstallez les dépendances : `pip install -r requirements.txt`

#### Problème : "Port 5000 déjà utilisé"
- L'application utilise un autre port automatiquement
- Ou modifiez le port dans `app.py` (ligne 896)

#### Problème : Erreur de permissions
- Assurez-vous d'avoir les droits d'écriture dans le dossier du projet
- Évitez de placer le projet dans des dossiers système

### Structure des Fichiers Créés

L'application crée automatiquement :
- `configs/` : Stocke les fichiers XML de configuration
- `uploads/` : Stocke temporairement les fichiers uploadés
- Les fichiers Excel générés sont téléchargés automatiquement

**Note importante** : Cette application fonctionne indépendamment de Visual Studio Code. Elle peut être exécutée depuis n'importe quel emplacement sur votre ordinateur tant que Python et les bibliothèques sont installés.

## Support et Maintenance

### Versions Testées
- **Python** : 3.8, 3.9, 3.10, 3.11
- **Systèmes** : Windows 10/11, macOS 10.15+, Ubuntu 18.04+
- **Navigateurs** : Chrome 90+, Firefox 88+, Edge 90+, Safari 14+

### Limitations Connues
- Taille maximale de fichier : 200MB (configurable)
- Support uniquement pour les fichiers TXT encodés en UTF-8
- Excel généré limité à 1,048,576 lignes par feuille

### Sécurité
- Les fichiers uploadés sont stockés temporairement
- Validation des types de fichiers
- Protection contre les attaques par déni de service
- Nettoyage automatique des fichiers temporaires

### Personnalisation
L'application peut être étendue pour :
- Supporter d'autres formats de fichiers (CSV, JSON, etc.)
- Ajouter des types de données personnalisés
- Intégrer des bases de données
- Ajouter l'authentification utilisateur

---

*Cette documentation a été générée pour faciliter le déploiement et l'utilisation de l'application de parsing de fichiers texte. Pour toute question supplémentaire, consultez le code source ou les commentaires dans `app.py`.*

## Architecture et Fonctionnement du Projet

### Comment ça Marche

1. **Configuration** : L'administrateur définit la structure des données via une interface web
2. **Stockage XML** : Les configurations sont sauvegardées en XML avec une structure hiérarchique
3. **Parsing** : L'application lit les fichiers TXT selon les règles définies
4. **Export** : Les données extraites sont converties en Excel multi-feuilles

### Exemple d'Utilisation

Imaginons un fichier texte contenant des données clients :

```
NOM      PRENOM   VILLE      CODEPOSTAL
DUPONT   JEAN     PARIS      75001
MARTIN   MARIE    LYON       69000
```

Avec une configuration appropriée, l'application génère un Excel avec :
- Feuille 1 : Données clients structurées
- Validation automatique des formats
- Gestion des erreurs de parsing

## Structure Détaillée du Projet

### Fichiers Core
- **`app.py`** : Application Flask principale (897 lignes)
  - Routes pour toutes les fonctionnalités
  - Logique de parsing XML/TXT
  - Gestion des fichiers upload/téléchargement
  - Interface avec pandas/openpyxl

- **`requirements.txt`** : Dépendances Python
  - Flask==2.3.3
  - pandas==1.5.3
  - openpyxl==3.0.10

### Structure de Répertoires

```
parsing_app/
├── app.py                          # Application principale
├── requirements.txt                # Dépendances
├── README.md                      # Documentation
├── configs/                       # Configurations XML
│   ├── parseur1.xml
│   ├── parseur2.xml
│   └── ...
├── uploads/                       # Fichiers temporaires
│   ├── fichier1.txt
│   ├── fichier2.txt
│   └── ...
├── templates/                     # Templates HTML
│   ├── base.html                  # Template de base
│   ├── index.html                 # Page d'accueil
│   ├── configure_sections.html    # Configuration XML
│   ├── user.html                  # Interface utilisateur
│   ├── add.html                   # Ajout configuration
│   ├── list.html                  # Liste éléments
│   ├── columns.html               # Gestion colonnes
│   ├── section_rows.html          # Pagination sections
│   └── ...
└── static/                        # Ressources statiques
    ├── style.css                  # Styles CSS
    └── cfg_logo.png               # Logo application
```

### Technologies Utilisées

- **Backend** : Python 3.9+ avec Flask
- **Traitement de données** : pandas, openpyxl
- **Parsing XML** : xml.etree.ElementTree (natif Python)
- **Frontend** : HTML5, CSS3, Bootstrap 5, JavaScript pur
- **Icons** : FontAwesome
- **Architecture** : MVC (Model-View-Controller) simplifié

## Pages de l'Application

### Page Index (Page d'Accueil)

La page principale (`index.html`) sert de tableau de bord central pour gérer toutes les configurations XML :

#### Fonctionnalités

- **Liste des configurations** : Affiche toutes les configurations XML stockées avec :
  - Nom du parseur (cliquable pour consultation en lecture seule)
  - Type de parseur (body ou header-body-footer)
  - Longueur maximale de ligne (max_char)
  - État (Actif ou En attente)

- **Actions par configuration** :
  - **Configurer** : Édite la configuration (icône crayon)
  - **Télécharger** : Télécharge le fichier XML (icône download)
  - **Supprimer** : Supprime la configuration (icône poubelle avec confirmation)

- **Filtres et recherche** :
  - Filtre par état (Tous, Actif, En attente)
  - Recherche par nom de parseur (recherche en temps réel)

- **Création** : Bouton "Nouvelle configuration" pour accéder à la page d'ajout

#### Interface Utilisateur

- Table scrollable avec en-têtes fixes
- Style Bootstrap avec couleurs thématiques
- Icônes FontAwesome pour les actions
- Scrollbar personnalisée rouge
- Responsive design

### Page Configure Sections

[Voir description détaillée ci-dessus]

### Page User (Interface Utilisateur Final)

[Voir description détaillée ci-dessus]

## Utilisation

1. **Administration** :
   - Accédez à la page index pour voir toutes les configurations
   - Créez une nouvelle configuration ou modifiez une existante
   - Définissez les sections (header, body, footer) et leurs colonnes

2. **Utilisation finale** :
   - Téléchargez un fichier TXT à analyser
   - Sélectionnez la configuration appropriée
   - Téléchargez le fichier Excel généré avec les données analysées