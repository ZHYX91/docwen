# DocWen

<p align="center">
  <img src="https://raw.githubusercontent.com/ZHYX91/docwen/main/assets/icon.svg" alt="DocWen logo" width="120">
</p>

[English](https://github.com/ZHYX91/docwen/blob/main/README.md) · [简体中文](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.zh-CN.md) · [繁體中文](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.zh-TW.md) · [Deutsch](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.de-DE.md) · [Français](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.fr-FR.md) · [Español](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.es-ES.md) · [Português](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.pt-BR.md) · [Русский](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ru-RU.md) · [日本語](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ja-JP.md) · [한국어](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ko-KR.md) · [Tiếng Việt](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.vi-VN.md) · [العربية](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ar.md)

DocWen est un outil local de conversion de documents et de tableaux pour Word, Markdown, Excel et des formats bureautiques associés. Il privilégie des flux de travail hors ligne fiables et conserve le traitement des documents sur la machine de l'utilisateur.

La langue de l’interface contrôle les textes et la disposition de l’application. La langue de sortie, réglée séparément dans les paramètres généraux, contrôle les libellés générés, les styles et les commentaires de correction, sans traduire le contenu. Changer l’interface conserve la langue de sortie et le modèle enregistrés. OCR Automatique suit la langue de sortie. L’option créant un paragraphe Word par ligne de texte Markdown est désactivée par défaut.

## À quoi sert DocWen ?

Convertissez localement Word et Markdown, préparez des tableaux et des PDF ou vérifiez les textes selon vos règles. L’interface graphique sert au travail courant et la CLI aux tâches répétées. Les conversions varient selon les formats et logiciels disponibles : voir les [capacités](../capabilities.md).
## ✨ Fonctionnalités principales

- **📄 Conversion de format de document** - Conversion bidirectionnelle Word ↔ Markdown. Prend en charge la conversion de formules mathématiques, la conversion bidirectionnelle des séparateurs (les trois types de lignes de séparation de Markdown vs sauts de page, sauts de section et lignes horizontales de Word), ainsi que la restauration des marqueurs explicites `<` / `^` des tableaux Markdown en fusions rectangulaires de cellules Word. Prend en charge les formats tels que DOCX/DOC/WPS/RTF/ODT.
- **📊 Conversion de feuilles de calcul** – Excel ↔ Markdown pour XLSX/XLS/ET/ODS/CSV/TSV. À l’exportation des cellules fusionnées, choisissez de répéter le contenu, de laisser les cellules couvertes vides ou de conserver les fusions avec des marqueurs. Les modèles XLSX acceptent les champs YAML, les lignes et colonnes de tableaux, les images et les cellules fusionnées. Vous pouvez aussi regrouper plusieurs tableaux.
- **📑 PDF et fichiers de mise en page** - Conversion PDF/XPS/OFD vers Markdown ou DOCX. Prend en charge la fusion, la division de PDF et d'autres opérations.
- **🖼️ Traitement d'image** - Prend en charge la conversion bidirectionnelle et la compression des formats JPEG/PNG/GIF/BMP/TIFF/WebP/HEIC.
- **📥 Importation d'autres formats** - Prend en charge la conversion unidirectionnelle de HTML/MHTML/ENEX/EPUB/PPTX/PPT vers Markdown.
- **🔍 Reconnaissance de texte OCR** - RapidOCR intégré pour extraire du texte à partir d'images et de PDF.
- **✏️ Correction de texte** - Vérifie les fichiers Word (.docx) et Markdown (.md) pour les fautes de frappe, la ponctuation, les symboles et les mots sensibles en fonction de dictionnaires personnalisés. Les règles peuvent être modifiées dans l'interface des paramètres.
- **📝 Système de modèles** - Mécanisme de modèle flexible prenant en charge les formats de documents et de rapports personnalisés.
- **💻 Fonctionnement en double mode** - Interface utilisateur graphique (GUI) + Interface en ligne de commande (CLI).
- **🔒 Traitement local avec protection des sorties des dépendances** - La conversion ne dépend d’aucun service en ligne. Pendant l’exécution de DocWen, son processus Python bloque DNS et IPv4/IPv6 pour les dépendances internes ; les applications Office externes conservent la politique réseau du système.
- **🔗 Fonctionnement à instance unique** - Gère automatiquement les instances de programme et prend en charge l'intégration avec le plugin Obsidian associé.

## 📸 Captures d’écran

Importez un document Word et choisissez les options d’export Markdown (interface en anglais).

![Importez un document Word et choisissez les options d’export Markdown (interface en anglais).](../assets/screenshots/document-extraction-en.png)

Importez du Markdown et choisissez un modèle pour créer un document Word (interface en anglais).

![Importez du Markdown et choisissez un modèle pour créer un document Word (interface en anglais).](../assets/screenshots/markdown-generation-en.png)


Journal des modifications : voir [CHANGELOG.md](../../CHANGELOG.md)

## 🚀 Démarrage rapide

### Télécharger et lancer

Téléchargez l’archive adaptée depuis [Releases](https://github.com/ZHYX91/docwen/releases). Les paquets prennent en charge **Windows x64**, **Ubuntu 24.04 x64** et **Apple Silicon sous macOS 14+**, sans installation de Python. Extrayez toute l’archive : ouvrez `DocWen.exe` sous Windows, lancez `./DocWen` sous Ubuntu ; sous macOS, déplacez `DocWen.app` dans Applications et suivez le [guide de premier lancement](../guides/macos.md). Ubuntu et macOS disposent aussi de paquets CLI seuls. Les autres distributions Linux et les Mac Intel ne sont pas ciblés.

Les fichiers disponibles varient selon la version. Choisissez une archive réellement proposée pour votre système ; les anciennes versions peuvent ne pas contenir de paquet macOS.

### Guide de démarrage rapide

1.  **Préparer un fichier Markdown** :

    ```markdown
    ---
    Titre: Document de test
    ---

    ## Titre de test

    Ceci est le contenu du corps du test.
    ```

2.  **Conversion par glisser-déposer** :
    - Lancez le programme.
    - Faites glisser le fichier `.md` dans la fenêtre.
    - Pour cet exemple, choisissez **Modèle Général Français**. Les noms des champs YAML doivent correspondre exactement aux espaces réservés du modèle choisi, y compris la casse.
    - Choisissez DOCX comme format de sortie, puis cliquez sur **Générer**.

3.  **Obtenir les résultats** :
    - Votre fichier Markdown reste intact. Le nouveau document Word est enregistré à l’emplacement de sortie choisi.

**Conseil** : Vous pouvez utiliser les fichiers exemples dans le répertoire `samples/` pour essayer rapidement les fonctionnalités du logiciel.

### Exécuter depuis les sources

Pour développer ou installer depuis les sources, installez **Python 3.12** et **uv 0.12.0**, puis exécutez ces commandes dans le dépôt :

```bash
git clone https://github.com/ZHYX91/docwen.git
cd docwen
uv sync --frozen --all-extras
uv run --frozen docwen-gui
uv run --frozen docwen --help
```

`uv run --frozen` utilise l’environnement synchronisé sans activation manuelle. La CI et les versions de production utilisent uv 0.12.0. `pip install -e` n’est pas pris en charge, car pip ne peut pas appliquer la règle d’exclusion ciblée des dépendances du dépôt.

### Notes pour macOS

Les paquets Mac gardent une signature ad-hoc, sans Developer ID ni notarisation Apple. Voir [installation et premier lancement](../guides/macos.md).

**Support LibreOffice (Optionnel)**

Pour convertir des formats hérités comme `.doc` et `.xls`, installez LibreOffice :  
Téléchargement : https://www.libreoffice.org/download/

**Images HEIC/HEIF**

Les paquets utilisent leur propre moteur d’images. Vérifiez la version installée avec `DocWenCLI doctor --json` (chemin CLI macOS dans le guide ci-dessous). Installer `pillow-heif` dans Python système ne modifie pas l’application. Depuis les sources, `uv sync --frozen --all-extras` installe déjà `pillow-heif`. Si le moteur signale une bibliothèque native manquante sous macOS, exécutez `brew install libheif`, puis vérifiez avec `uv run --frozen docwen doctor --json`. La disponibilité dépend du build et du moteur utilisés.

### Prérequis GUI sous Linux

**Cible packagée prise en charge** : DocWen prend en charge la GUI et la CLI du paquet Ubuntu
24.04 x64. Ces prérequis n'étendent pas cet engagement à une autre distribution ou architecture.

- Environnement de bureau installé (GNOME, KDE, XFCE, etc.)
- L’interface graphique utilise PySide6 (Qt6). Si le démarrage échoue à cause de bibliothèques système manquantes, installez les dépendances Qt indiquées par l’erreur (souvent liées à OpenGL/X11).
- Sans environnement de bureau, lancez `./DocWenCLI` depuis le paquet CLI extrait, ou `uv run --frozen docwen` depuis les sources.

## 🖥️ Utilisation de l'interface graphique

Au démarrage d’une tâche, ses options réelles sont affichées. Recherchez les modèles par nom ou indication d’usage ; « Utilisés dans cette session » répertorie ceux des tâches démarrées sans changer le modèle par défaut. Pour les tableaux, consultez [le périmètre, les modes et la vérification du résultat](../guides/table-merge.md).

### Aperçu de l'interface

Le programme utilise une **mise en page adaptative à trois colonnes** :

| Zone | Description | Moment d'affichage |
| :--- | :--- | :--- |
| **Colonne centrale (Zone principale)** | Zone de glisser-déposer de fichier, panneau d'opération, barre d'état | Toujours affiché |
| **Colonne de droite** | Sélecteur de modèle / Panneau de conversion de format | S'étend automatiquement après la sélection d'un fichier |
| **Colonne de gauche** | Liste de fichiers par lots (groupés par type) | Affiché lors du passage en mode par lots |

### Flux d'opération de base

1.  **Lancer le programme** : Double-cliquez sur `DocWen.exe` (version Windows packagée) ou exécutez `uv run --frozen docwen-gui`.
2.  **Importer le fichier** :
    -   Méthode 1 : Faites glisser et déposez les fichiers directement dans la fenêtre.
    -   Méthode 2 : Cliquez sur le bouton "Ajouter" dans la zone de glisser-déposer pour sélectionner des fichiers.
3.  **Sélectionner le modèle** (si conversion nécessaire) : Le panneau de modèle droit s'étend automatiquement ; sélectionnez un modèle approprié.
4.  **Configurer les options** : Cochez les options de conversion/exportation requises dans le panneau d'opération.
5.  **Exécuter l'opération** : Cliquez sur le bouton de fonction correspondant (ex : "Exporter en Markdown", "Générer", etc.).
6.  **Voir le résultat** : Cliquez sur l’icône de dossier à côté du nom du fichier créé (**Localiser le fichier de sortie**) pour ouvrir son emplacement.

### Mode fichier unique vs Mode par lots

Le programme prend en charge deux modes de traitement, commutables via le bouton bascule dans la zone de glisser-déposer de fichier :

**Mode fichier unique** (Par défaut) :
-   Traite un fichier à la fois.
-   Interface simple, adaptée à une utilisation quotidienne.

**Mode par lots** :
-   Importe plusieurs fichiers simultanément.
-   La colonne de gauche affiche la liste des fichiers catégorisés (groupés par document/tableau/image, etc.).
-   Prend en charge l'ajout, la suppression et le tri par lots.
-   Cliquer sur un fichier dans la liste change la cible de l'opération actuelle.

### Fonctions du panneau d'opération

Le panneau d'opération ajuste automatiquement les options disponibles en fonction du type de fichier :

| Type de fichier | Opérations disponibles |
| :--- | :--- |
| Document Word | Exporter en Markdown, Convertir PDF, Correction texte, OCR |
| Markdown | Convertir DOCX, Convertir PDF, Correction texte |
| Tableau Excel | Exporter en Markdown, Convertir PDF, Résumé tableau |
| Fichier PDF | Exporter en Markdown, Fusionner, Diviser, OCR |
| Fichier Image | Conversion format, Compression, OCR |
| HTML/EPUB/PPTX etc. | Exporter en Markdown |

### Interface des paramètres

Ouvrez les paramètres avec l’icône en bas de la fenêtre ou **Ctrl+,**. La navigation latérale regroupe **Général**, **Types d’entrée**, **Contenu** et **Spécialisations**. Elle défile si la fenêtre est basse et devient une liste déroulante seulement si la largeur est insuffisante.

La page **OCR et images** regroupe la reconnaissance et la sortie des images dans Markdown. Les valeurs OCR propres à chaque type de fichier restent dans sa page d’entrée ; la conversion et la compression d’images restent dans **Images en entrée**. **Générer Markdown** contrôle la syntaxe et les extensions de sortie ; **Analyser Markdown** contrôle la reconnaissance, les extensions d’entrée et les correspondances Markdown vers Word. Tous les chemins d’entrée et toutes les optimisations ne prennent pas encore en charge chaque option de syntaxe. Activer une extension n’ajoute pas de capacité de reconnaissance.

Une optimisation n’apparaît que si elle est disponible pour la langue actuelle de l’interface et le format d’entrée détecté, avec les logiciels de conversion nécessaires. Sa page de paramètres n’apparaît également que si elle est applicable. Les optimisations intégrées pour les documents officiels chinois et les factures chinoises ne prennent actuellement en charge que l’interface en chinois simplifié (`zh_CN`). Dans les autres langues, leurs options et pages sont masquées et leurs valeurs par défaut enregistrées ne sont pas appliquées ; ces préférences sont conservées pour un retour à la langue compatible. Cette règle concerne les choix de l’interface graphique, pas les tâches explicitement définies par CLI ou Machine.

Dans toutes les langues, **Texte entrant → Numérotation (MD vers DOCX)** propose un seul choix de mode de sortie : **Texte** écrit les nouveaux numéros dans le texte du titre ; **Natif DOCX** utilise la numérotation à plusieurs niveaux de Word. **Commenter les nouveaux numéros de titres** est un réglage indépendant disponible dans les deux modes. En mode texte, les commentaires marquent le nouveau numéro ; en mode natif, ils marquent le premier caractère visible du titre. L’ajout de numéros aux titres doit être activé séparément.

Lorsque l’optimisation est applicable, les **Documents officiels** et les **Factures** ont chacun leur page. Pour les documents officiels, **Document → Markdown** règle la reconnaissance initiale et **Markdown → Document** les champs de modèle, avec une aide sur les annexes, les destinataires en copie, les dates et les notes. Les factures ont des valeurs distinctes pour **PDF / OFD → Markdown** et **Image → Markdown**. Ces valeurs ne fixent que le choix initial des fichiers compatibles, sans détecter automatiquement leur type. **Appliquer / OK** enregistre et **Annuler** écarte les changements non appliqués.

Indépendamment, `template_fill.gongwen_fields_enabled` (activé par défaut) contrôle le formatage des champs des documents officiels chinois pour **Markdown → Document**, quelle que soit la langue de l’interface ou de sortie. Masquer la page Documents officiels ne désactive pas cette fonction. Elle formate des champs de modèle chinois fixes et ne contrôle pas la reconnaissance Document → Markdown.

**Portée :** Le formatage spécialisé des champs vise les documents officiels chinois et l’optimisation de l’extraction vise les factures chinoises. Les autres fichiers peuvent toujours utiliser les conversions ordinaires.

### Raccourcis

-   **Faire glisser fichier externe** : Faites glisser directement dans la fenêtre pour importer.
-   **Clic droit élément modèle** : Ouvrir l'emplacement du fichier modèle.

---

## 🔧 Utilisation en ligne de commande

Les exemples CLI utilisent le nom `docwen`. Depuis les sources, ajoutez `uv run --frozen` devant la commande ; dans un paquet, utilisez `DocWenCLI.exe` (Windows) ou `./DocWenCLI` (Linux/macOS).

La ligne de commande (CLI) permet de vérifier et de convertir des fichiers depuis un terminal, ou d’automatiser les tâches locales. Pour intégrer DocWen à une autre application, utilisez l’interface Machine Protocol décrite ci-dessous.

### Flux recommandé pour l'automatisation

Pour les scripts d’automatisation locale, vous pouvez vérifier et exécuter une conversion dans cet ordre :

1. `inspect <file> [--json]` : détecter d'abord la catégorie réelle du fichier, son format et les actions prises en charge.
2. `resources list formats --json` : lire les routes réellement disponibles dans DocWen et leurs conditions de dépendance.
3. `schema convert` : lire le contrat lisible par machine et les contraintes conditionnelles de `convert`.
4. `convert <file> --to <fmt> (--output-dir <dir> | --output <path>) --dry-run --json` : prévisualiser détection, normalisation et routage sans écrire de sortie.
5. `convert <file> --to <fmt> (--output-dir <dir> | --output <path>) ...` : lancer ensuite la conversion réelle.

Les applications et les plugins se connectent via `serve --stdio` avec Machine Protocol v2 pour consulter les opérations disponibles, planifier une tâche et l’exécuter. C’est l’interface stable pour les intégrations ; CLI `--json` est destiné aux scripts de terminal. Utilisez `gui open|activate|status` pour ouvrir un fichier dans l’application de bureau ou afficher sa fenêtre au premier plan.

### Exemples courants

Les conversions vers Markdown créent toujours un dossier de résultats dans le dossier parent choisi avec `--output-dir DIR`. Une conversion depuis Markdown produisant un seul document ou classeur final l’enregistre directement dans ce dossier parent ; plusieurs fichiers ou un fichier d’audit annexe explicitement demandé utilisent un dossier de résultats. Les noms générés comprennent le nom source, l’horodatage et le format d’entrée. Utilisez `--output PATH` pour le chemin exact d’un seul fichier final, y compris depuis Markdown ; les résultats groupés nécessitent `--output-dir`.

```bash
# Paquet Windows
DocWenCLI.exe inspect document.docx --json

# Exporter le contrat de convert pour scripts / agents
DocWenCLI.exe schema convert

# Prévisualiser l'exécution sans écrire de fichiers
DocWenCLI.exe convert report.docx --to md --output-dir exports --extract-img --ocr --dry-run --json

# Exporter Word vers Markdown (extraction d'images + OCR)
DocWenCLI.exe convert report.docx --to md --output-dir exports --extract-img --ocr

# Markdown vers Word (modèle + mode de fusion titre/corps)
DocWenCLI.exe convert document.md --to docx --output-dir exports --template template.docx.abaa27b964bf8589a411a696f0f5781e0917b8950067268ca15c6941668e39e9 --heading-merge-mode punct_required

# Markdown vers Word puis relecture du DOCX généré avant publication
DocWenCLI.exe convert document.md --to docx --output-dir exports --proofread --check typo --check punct

# Contrôler le mode image et l'emplacement du texte OCR dans Markdown
DocWenCLI.exe convert report.docx --to md --output-dir exports --extract-img --image-mode file --ocr --ocr-placement image_md

# Consulter les capacités d’exécution et les portes de dépendance
DocWenCLI.exe doctor --json
DocWenCLI.exe resources list formats --json

# Vérification de documents
DocWenCLI.exe validate document.docx --check typo --check punct
DocWenCLI.exe validate input.md --check typo --check punct

# Depuis les sources / uv
# inspect -> schema -> dry-run -> convert
# docwen inspect document.docx --json
# docwen schema convert
# docwen convert document.docx --to md --output-dir exports --dry-run --json
# docwen convert document.docx --to md --output-dir exports
```

### Commandes et options courantes

Le tableau ci-dessous ne liste que les commandes les plus courantes. Pour la surface complete des commandes, utilisez `docwen --help` (code source / uv) ou `DocWenCLI --help` (version empaquetee).

| Commande / option | Description |
| --- | --- |
| `convert <file> --to <fmt> (--output-dir <dir> \| --output <path>)` | Point d'entrée unifié pour les conversions. |
| `convert <markdown> --to docx --output-dir <dir> --proofread [--check ...]` | Relit le DOCX généré après Markdown→DOCX ; `--check` avec `convert` nécessite `--proofread`. Sans `--check`, les valeurs de relecture configurées sont utilisées. |
| `convert <file> --to <fmt> (--output-dir <dir> \| --output <path>) --dry-run --json` | Prévisualise détection, normalisation, routage et options effectives sans exécuter la conversion réelle. |
| `schema convert` | Exporte le contrat lisible par machine, les valeurs par défaut, les conditions et les clés canoniques de `convert`. |
| `validate <file> --check ...` | Correction documentaire (`typo/punct/symbol/sensitive/all/none`). Utilisez `--json` pour l'enveloppe CLI ; `--report` est un chemin de fichier de rapport facultatif. |
| `inspect <file> [--json]` | Inspecte la catégorie/le format du fichier, les actions recommandées et les avertissements de décalage entre extension et contenu. |
| `doctor --json` | Retourne les diagnostics avec le résumé des capacités d’exécution et les portes de dépendance. |
| `resources list formats --json` | Liste les formats cibles par catégorie source avec des résumés des dépendances à l’exécution et des limitations. |
| `resources list optimizations --json` | Lister les ressources d’optimisation typées et leurs liaisons de route canoniques. |
| `resources list templates` | Liste les modèles disponibles. |
| `resources list numbering-schemes` | Liste les schémas de numérotation disponibles. |
| `gui open [ABSOLUTE_FILE] [--timeout <seconds>] [--json]` | Démarrer ou activer DocWen via le contrôle GUI local séparé et ouvrir éventuellement un fichier absolu. |
| `--template <id>` | ID canonique exact renvoyé par `resources list templates` ; les noms affichés, noms de fichier et chemins sont rejetés. Les ID DOCX s'appliquent à `docx/doc/odt/rtf/wps/pdf`, les ID XLSX à `xlsx/xls/ods/csv`. |
| `--extract-img` / `--no-extract-img` / `--ocr` | Extraction d'images et OCR pour `convert --to md`. |
| `--image-mode file\|base64\|embed\|omit` | Contrôle la façon dont les images sont émises pendant l'export Markdown. |
| `--ocr-placement image_md\|main_md` | Contrôle si le texte OCR est écrit dans le Markdown associé à l'image ou dans le Markdown principal. |
| `--heading-merge-mode punct_required\|always\|never` | Contrôle la stratégie de fusion titre + corps pour `convert --to docx`. |
| `--optimization <id>` | Active explicitement un profil d'optimisation (voir `resources list optimizations`). |
| `batch convert\|validate ... --jobs <n> [--continue-on-error]` | Contrôles de traitement par lot. |
| `--json` / `--quiet` / `--timing` | Afficher du JSON, réduire les journaux ou inclure le temps écoulé dans les scripts de terminal. |

En mode `punct_required`, la liste exacte par défaut est `。：！？.:!?`. Elle peut être modifiée dans les paramètres de mise en forme ; une valeur vide désactive la fusion dans ce mode. Les virgules, points-virgules, virgules d'énumération, tirets et points de suspension sont exclus par défaut.


Autres exemples CLI : recherchez les identifiants des optimisations avant de les utiliser ; un rapport de correction n’est créé qu’avec `--report`.

```bash
DocWenCLI.exe resources list optimizations --json
DocWenCLI.exe convert report.docx --to md --output-dir exports --optimization gongwen
DocWenCLI.exe validate input.md --check typo --report report.json
```

## 📝 Conventions de syntaxe Markdown

**Vous utilisez des extensions Markdown d’Obsidian ?** Quatre extensions facultatives sont **désactivées après une nouvelle installation** de DocWen : `structural_tables` (cellules fusionnées et en-têtes multiples), `captions_references` (légendes et renvois Number Suite), `extended_headings` (H7–H9) et `typed_endnotes` (notes de fin typées).

- **Markdown → Word :** dans **Paramètres → Analyser Markdown**, activez les extensions nécessaires ou le préréglage **Utiliser les extensions Obsidian** pour l’entrée. Sinon, certains marqueurs restent du texte ordinaire.
- **Word → Markdown :** activez les extensions de sortie correspondantes dans **Paramètres → Générer Markdown** (ou le préréglage de cette page). Sinon, les structures peuvent être simplifiées ou normalisées avec des avertissements.

Conservez le Markdown d’origine et vérifiez le DOCX obtenu. La numérotation Word dépend des options de conversion de DocWen ; la reconversion ne garantit pas une restitution identique des marqueurs et espaces. Voir la [référence de compatibilité](../specs/markdown-compatibility.md).

### Mappage des niveaux d'en-tête

Pour faciliter la mémorisation pour les collègues sans connaissances de base, les en-têtes Markdown dans ce logiciel correspondent **un à un** aux en-têtes Word :
- Le titre du document (title) et le sous-titre (subtitle) sont placés dans les métadonnées YAML.
- Markdown `# En-tête 1` correspond à Word "Titre 1".
- Markdown `## En-tête 2` correspond à Word "Titre 2".
- Et ainsi de suite, prenant en charge jusqu'à 9 niveaux d'en-tête.

**Astuce** : Si vous préférez utiliser l'en-tête de premier niveau de Markdown (`#`) comme titre du document, en commençant par les en-têtes de deuxième niveau (`##`) pour les sous-titres du corps, vous pouvez styliser « Titre 1 » dans le modèle Word pour qu'il ressemble à un titre de document (par exemple, centré, gras, plus grande taille de police), et sélectionner un schéma de numérotation qui ignore la numérotation des en-têtes de premier niveau dans les paramètres. Ainsi, vos en-têtes de premier niveau apparaîtront comme des titres de document.

### Sauts de ligne et paragraphes

**Règle de base** : Les simples retours à la ligne Markdown ne créent **pas** de paragraphes Word distincts par défaut. Activez **Une ligne par paragraphe** sous **Paramètres → Analyser Markdown** pour séparer les lignes de prose. Listes, citations, code et sauts explicites conservent leurs propres règles.

**Paragraphes mixtes** : Lorsqu'un sous-titre doit être mélangé avec le corps du texte dans le même paragraphe (mode par défaut : « Ponctuation requise »), les conditions suivantes doivent être remplies :
1.  Le sous-titre se termine par un signe de ponctuation de fin (prend en charge la ponctuation multilingue, y compris les points, les points d'interrogation, les points d'exclamation et autres signes de ponctuation de fin courants).
2.  Le corps du texte est situé sur la **ligne immédiatement suivante** du sous-titre.
3.  La ligne du corps du texte ne peut pas être un élément Markdown spécial (comme les en-têtes, blocs de code, tableaux, listes, citations, blocs de formule, séparateurs, etc.).

**Exemple** :
```markdown
## I. Exigences de travail.
Cette réunion exige que toutes les unités mettent sérieusement en œuvre...
```
Les deux lignes ci-dessus seront fusionnées dans le même paragraphe, où "I. Exigences de travail." conserve le format de sous-titre, et "Cette réunion..." conserve le format du corps du texte.

**Remarque** :
- Il ne peut pas y avoir de ligne vide entre le sous-titre et le corps du texte ; sinon, ils seront reconnus comme des paragraphes séparés.
- Par défaut (mode « Ponctuation requise »), si le sous-titre ne se termine pas par une ponctuation de fin, il ne fusionne pas avec la ligne suivante même sans ligne vide.
- Modifiez le mode et les caractères déclencheurs dans **Paramètres → Texte entrant → Markdown vers Document — Traitement du format → Mode de fusion titre + corps**.

### Conversion bidirectionnelle des séparateurs

Prend en charge la conversion bidirectionnelle entre les séparateurs Markdown et les sauts de page/sauts de section/lignes horizontales Word :

-   **DOCX → MD** : Les sauts de page, sauts de section et lignes horizontales Word sont automatiquement convertis en séparateurs Markdown.
-   **MD → DOCX** : Markdown `---`, `***`, `___` sont automatiquement convertis en éléments Word correspondants.
-   **Configurable** : Les relations de mappage spécifiques peuvent être personnalisées dans l’interface des paramètres.

### Listes de tâches

Prend en charge la conversion bidirectionnelle des listes de tâches GFM :

```markdown
- [ ] À faire
- [x] Terminé
```

-   **MD → DOCX** : Rendu sous forme de liste à puces avec préfixe texte `☐` / `☑`.
-   **DOCX → MD** : Convertit les éléments de liste commençant par `☐` / `☑` / `☒` en `- [ ]` / `- [x]`.
-   **Note sur les polices** : `☐`/`☑` peuvent ne pas s’afficher avec certaines polices. Si nécessaire, utilisez des polices comme « Segoe UI Symbol » dans votre modèle Word.

### Insertion d’images et taille

Prend en charge l’insertion d’images Obsidian/Wiki et Markdown standard, avec taille optionnelle (px) :

```markdown
![[image.png]]
![[image.png|300]]
![[image.png\|300]]
![alt](image.png =300x200)
![alt](image.png =300x)
![alt|300](image.png)
```

- Sans taille : taille d’origine, limitée par la largeur disponible (page/cellule)
- Avec taille : agrandissement autorisé, toujours limité par la largeur disponible
- Paragraphe uniquement image : utilise le style de paragraphe « Image » (centré, interligne simple)

### Gestion des liens

Prend en charge les liens cliquables en Markdown -> DOCX :

```markdown
[Docwen](https://example.com)
[[Target]]
[[Target|Open target]]
<https://example.com>
<user@example.com>
```

- Les liens Markdown et Wiki sont convertis par défaut en hyperliens Word
- Les liens Wiki sont résolus en liens locaux `file:///` lorsque le fichier cible est trouvé
- Les autolinks entre chevrons prennent en charge `https://...` et les e-mails `mailto:...`
- La création automatique de liens pour les URL nues est évaluée par requête pour Markdown -> DOCX, désactivée par défaut et activée par `[non_embed_links].auto_link_bare_url` dans `configs/link.toml`
- Markdown -> XLSX ne génère pas de placeholders d'hyperliens DOCX et conserve la syntaxe d'origine

## 📖 Guide d'utilisation détaillé

### Word vers Markdown

1.  Faites glisser le fichier `.docx` dans la fenêtre du programme.
2. Choisissez les options d’exportation, puis cliquez sur **Exporter en Markdown**.
3.  Génère un fichier `.md` contenant des métadonnées YAML.

**Formats pris en charge** :
-   `.docx` - Document Word standard.
-   `.doc` - Automatiquement converti en DOCX pour le traitement.
-   `.wps` - Document WPS automatiquement converti.
- `.rtf`, `.odt` - Convertis en DOCX avant traitement. Comme `.doc` et `.wps`, ils nécessitent un logiciel Office local compatible pour la conversion.

**Options d'exportation** :

| Option | Description |
| :--- | :--- |
| **Extraire les images** | Si coché, les images du document sont extraites dans le dossier de sortie et les liens d'image sont insérés dans le fichier MD. |
| **OCR** | Reconnaît le texte des images. Selon le réglage de sortie OCR, il est enregistré dans un fichier Markdown par image ou dans le fichier Markdown principal. |
| **Optimisation** | Applique une optimisation pour le type de document choisi, par exemple l’extraction des champs de documents administratifs chinois. Si cette option est désactivée, la conversion standard est utilisée. Les optimisations intégrées d’export des documents officiels chinois et des factures chinoises ne sont proposées dans la GUI qu’avec l’interface en chinois simplifié (`zh_CN`) et un parcours d’entrée compatible. Cette limite de la GUI n’empêche pas la sélection explicite de `gongwen` ou `invoice_cn` via CLI/Machine. |
| **Suppr. num.** | Si coché, supprime les numéros avant les sous-titres (ex: "一、", "（一）", "1.", etc.) et les convertit en texte de titre pur. |
| **Ajout num.** | Si coché, ajoute automatiquement des numéros en fonction des niveaux d'en-tête (le schéma de numérotation peut être configuré dans les paramètres). |

Les numéros de titres issus des listes à plusieurs niveaux de Word/WPS sont conservés à l’exportation. Activez **Suppr. num.** pour les supprimer sans modifier les niveaux de titre.

### Markdown vers Word

1.  Préparez un fichier `.md` avec un en-tête YAML.
2.  Faites-le glisser dans la fenêtre du programme et sélectionnez le modèle Word correspondant.
3. Sélectionnez DOCX comme format de destination et cliquez sur **Générer** pour remplir le modèle et enregistrer le document.

**Options de conversion** :

| Option | Description |
| :--- | :--- |
| **Suppr. num.** | Si coché, supprime les numéros avant les sous-titres. |
| **Ajout num.** | Si coché, ajoute automatiquement des numéros en fonction des niveaux d'en-tête. |

**Remarque** : S'il y a des paragraphes où les sous-titres et le corps du texte sont mélangés dans le document, des sauts de ligne stricts doivent être maintenus dans le fichier MD (voir "Sauts de ligne et paragraphes" ci-dessus).

### Traitement automatique des styles de modèle

Le convertisseur détecte et traite automatiquement les styles de modèle lors de la conversion Markdown → DOCX :

#### Classification des styles

**Style de paragraphe** : Appliqué à l'ensemble du paragraphe.

| Style | Comportement de détection | Injection si manquant | Source |
| :--- | :--- | :--- | :--- |
| En-tête (1~9) | Détecte le style de paragraphe | Styles d'en-tête de modèle | Word Intégré |
| Bloc de code | Détecte le style de paragraphe | Police Consolas + Fond gris | Défini par le logiciel |
| Citation (1~9) | Détecte le style de paragraphe | Fond gris + Bordure gauche | Défini par le logiciel |
| Bloc de formule | Détecte le style de paragraphe | Style spécifique formule | Défini par le logiciel |
| Séparateur (1~3) | Détecte le style de paragraphe | Style de paragraphe bordure inférieure | Défini par le logiciel |

**Style de caractère** : Appliqué au texte sélectionné.

| Style | Comportement de détection | Injection si manquant | Source |
| :--- | :--- | :--- | :--- |
| Code en ligne | Détecte le style de caractère | Police Consolas + Ombrage gris | Défini par le logiciel |
| Formule en ligne | Détecte le style de caractère | Style spécifique formule | Défini par le logiciel |

**Style de tableau** : Appliqué à l'ensemble du tableau.

| Style | Comportement de détection | Injection si manquant | Source |
| :--- | :--- | :--- | :--- |
| Tableau à trois lignes | Priorité config utilisateur | Définition style tableau à trois lignes | Défini par le logiciel |
| Tableau grille | Priorité config utilisateur | Définition style tableau grille | Défini par le logiciel |

**Définition de numérotation** : Utilisé pour les formats de liste.

| Type | Comportement de détection | Traitement si manquant |
| :--- | :--- | :--- |
| Numérotation de liste | Analyse les définitions de liste ordonnée/non ordonnée existantes dans le modèle | Utilise le préréglage décimal/puce |

#### Internationalisation des noms de style

-   **Styles intégrés Word** (heading 1~9) :
    -   Les noms de style utilisent les noms anglais standard de Word (ex: `heading 1`).
    -   Word affiche automatiquement les noms localisés en fonction de la langue du système (ex: "Titre 1" sur les systèmes français).
-   **Styles définis par le logiciel** (Bloc de code, Citation, Formule, Séparateur, Tableau, etc.) :
    -   Les nouveaux styles gérés suivent la **langue de sortie de la tâche** des paramètres généraux, non la langue de l’interface. Changer cette dernière ne renomme pas les styles déjà présents dans le modèle.

**Suggestion** : Après avoir personnalisé les styles dans le modèle, le convertisseur utilisera automatiquement vos styles ; s'ils ne sont pas présents dans le modèle, il utilisera les styles prédéfinis intégrés.

### Traitement des fichiers de feuille de calcul

1. **Excel/CSV vers Markdown** : Ajoutez un fichier `.xlsx` ou `.csv`, puis cliquez sur **Exporter en Markdown**.
2.  **Markdown vers Excel** : Les tableaux Markdown peuvent être exportés en XLSX. Les modèles XLSX prennent en charge les champs YAML, les placeholders de colonne et d'image, ainsi que les cellules fusionnées ou protégées.

**Formats pris en charge** :
-   `.xlsx` - Document Excel standard.
-   `.xls` - Automatiquement converti en XLSX pour le traitement.
-   `.et` - Feuille de calcul WPS automatiquement convertie.
-   `.csv` - Tableau texte CSV.
-   `.tsv` - Tableau TSV séparé par des tabulations.


### Fonction de correction de texte

Le programme fournit quatre règles de correction personnalisables :

1.  **Vérification de l'appariement de la ponctuation** - Détecte si la ponctuation par paire comme les parenthèses et les guillemets correspond.
2.  **Correction de symboles** - Détecte l'utilisation mixte de la ponctuation chinoise et anglaise.
3.  **Vérification des fautes de frappe** - Vérifie les fautes de frappe courantes en fonction d'un dictionnaire personnalisé.
4.  **Détection de mots sensibles** - Détecte les mots sensibles en fonction d'un dictionnaire personnalisé.

**Dictionnaires personnalisés** : Modifiez visuellement les dictionnaires de fautes de frappe et de mots sensibles dans l'interface "Paramètres".

**Utilisation** :
1.  Faites glisser le document Word ou le fichier Markdown à vérifier dans le programme.
2.  Cochez les règles de correction requises.
3.  Cliquez sur le bouton "Correction de texte".
4.  Les résultats de la correction sont affichés sous forme de commentaires dans le document. Pour les fichiers Markdown, un rapport JSON est généré.

Note (rapport JSON de correction Markdown) :
- Moteur : `text_rules` + adaptateur Markdown `md_spell`
- Sortie : l'entrée CLI actuelle de correction est `validate` ; utilisez `--json` pour l'enveloppe CLI. `--report` est un chemin de fichier de rapport facultatif.

- Différent de `--json` (JSON enveloppe CLI)

## 🛠️ Système de modèles

### Utilisation de modèles existants

Gérez les modèles DOCX/XLSX dans **Paramètres → Modèles** : activation, désactivation, ordre et modèle par défaut. Les modèles intégrés sont en lecture seule ; les modèles personnalisés sont stockés dans un dossier utilisateur accessible en écriture. MSIX ne nécessite aucune modification de WindowsApps.

### Modèles personnalisés

1. Copiez et modifiez un modèle intégré, ou importez un fichier DOCX/XLSX existant.
2. Modifiez le contenu, les styles et les espaces réservés de la copie dans Word, Excel ou WPS ; les règles figurent ci-dessous.
3. Enregistrez le fichier puis actualisez la liste dans DocWen. Aucun redémarrage nécessaire.

### Utilisation des espaces réservés

#### Espaces réservés de modèle Word

**Espaces réservés de champ YAML** : Utilisez le format `{{NomChamp}}` dans le modèle, qui sera remplacé par la valeur correspondante dans l'en-tête YAML du fichier Markdown lors de la conversion.

| Espace réservé | Description |
| :--- | :--- |
| `{{Titre}}` | Titre du document (Règles de récupération voir ci-dessous)  |
| `{{Corps}}` | Position d'insertion du contenu du corps Markdown |
| Autres | Prend en charge tout champ personnalisé |

**Priorité de récupération du titre** :

| Priorité | Source | Description |
| :--- | :--- | :--- |
| 1 | Champ YAML `Titre` | Priorité la plus élevée |
| 2 | Champ YAML `aliases` | Prend le premier élément de la liste, ou la valeur de chaîne |
| 3 | Nom de fichier | Nom de fichier sans extension `.md` |

**Support multilingue** : Les espaces réservés titre et corps supportent plusieurs langues, ex: titre peut être `{{Titre}}`, `{{title}}`, `{{标题}}`, etc., corps peut être `{{Corps}}`, `{{body}}`, `{{正文}}`, etc.

#### Espaces réservés de modèle Excel

Les modèles XLSX prennent en charge les champs YAML, les placeholders verticaux `{{↓champ}}` et horizontaux `{{→champ}}`, les placeholders d'image, ainsi que les cellules fusionnées ou protégées.

**1. Espace réservé de champ YAML** `{{NomChamp}}`

Utilisé pour remplir une valeur unique à partir de l'en-tête YAML du fichier Markdown :

```markdown
---
ReportName: Statistiques de ventes annuelles 2024
Unit: Service des ventes
---
```

`{{ReportName}}`, `{{Unit}}` dans le modèle seront remplacés par les valeurs correspondantes. Le champ titre suit également les règles de priorité.

**2. Espace réservé de remplissage de colonne** `{{↓NomChamp}}`

Extrait les données du tableau Markdown et remplit **vers le bas** ligne par ligne à partir de la position de l'espace réservé :

```markdown
| NomProduit | Quantité |
|:--- |:--- |
| Produit A | 100 |
| Produit B | 200 |
```

`{{↓NomProduit}}` dans le modèle Excel sera remplacé par "Produit A", et la ligne suivante sera remplie avec "Produit B".

**3. Espace réservé de remplissage de ligne** `{{→NomChamp}}`

Extrait les données du tableau Markdown et remplit **vers la droite** colonne par colonne à partir de la position de l'espace réservé :

```markdown
| Mois |
|:--- |
| Jan |
| Fév |
| Mar |
```

`{{→Mois}}` dans le modèle Excel sera rempli séquentiellement avec "Jan", "Fév", "Mar" vers la droite.

**Traitement des cellules fusionnées** :

- Markdown -> Excel conserve les merged ranges d'origine du modèle.
- Dans les zones de modèle en colonnes connues composées de placeholders contigus `{{↓NomChamp}}`, le programme peut restaurer des fusions rectangulaires à partir de marqueurs explicites `<` / `^` dans les tableaux Markdown.
- Seules les cellules dont le contenu, une fois les espaces de début et de fin supprimés, est exactement `<` ou `^` participent à la détection des fusions ; `\<` et `\^` restent du texte littéral.
- Les rectangles invalides ou les conflits avec les merged ranges existants du modèle sont rétrogradés en texte normal avec un avertissement, au lieu d'écraser de force la structure du modèle.

**Fusion de données multi-tableaux** : S'il y a plusieurs tableaux dans Markdown utilisant le même nom d'en-tête, les données seront fusionnées dans l'ordre et remplies séquentiellement.

## 🔌 Plugin Obsidian

Un plugin Obsidian compagnon est publié séparément et fonctionne avec le convertisseur :

### Fonctionnalités principales

-   **🚀 Lancement en un clic** - Icône de la barre latérale pour lancer rapidement le convertisseur.
-   **📂 Transfert automatique** - Passe automatiquement le chemin du fichier actuellement ouvert.
-   **🔄 Réutiliser la fenêtre ouverte** - Ouvre un autre fichier dans le convertisseur sans le redémarrer.

### Utilisation du plugin

DocWen Assistant prend en charge les postes de bureau Windows et Linux. Sous Windows, l’installation Microsoft Store peut être détectée automatiquement ; sous Linux, un paquet compatible extrait est sélectionné manuellement. Assistant ne prend actuellement pas en charge macOS.

1.  **Premier clic** → Lance le convertisseur et ouvre le fichier actuel.
2.  **Nouveau clic avec un fichier ouvert** → Remplace le fichier d’entrée actuel par ce fichier (mode fichier unique).
3.  **Nouveau clic sans fichier ouvert** → Ramène la fenêtre du convertisseur au premier plan.

### Installation

Installez DocWen séparément, puis choisissez une [version publiée de DocWen Assistant](https://github.com/ZHYX91/obsidian-docwen-assistant/releases) compatible. L’extension n’installe pas le programme principal : consultez les notes de version au lieu de vous fier à un numéro figé dans ce guide. Les intégrations utilisent Machine Protocol v2 et Artifact Bundle v3.

## 🔌 OpenClaw (Plugin + Skill)

[docwen-openclaw](https://github.com/ZHYX91/docwen-openclaw/blob/main/docs/user-guides/README.fr-FR.md) utilise DocWen installé séparément pour convertir et vérifier des fichiers locaux. Consultez les [versions publiées du plugin](https://github.com/ZHYX91/docwen-openclaw/releases) pour la compatibilité et [Machine Protocol v2 et Artifact Bundle v3](../specs/machine-protocol-v2.md) pour le développement.

## DeepSeek Harness Web

[DocWen pour DeepSeek Harness](https://github.com/ZHYX91/docwen-dsh) permet d’exporter une réponse terminée de Harness Web vers Word et d’ajouter des sections d’un document à un brouillon. Le guide d’installation précise les versions de Harness et de DocWen requises.

## ❓ Foire aux questions (FAQ)

### Que faire si la conversion échoue ?

-   Vérifiez si le fichier est occupé par un autre programme.
-   Confirmez que le format du fichier est correct.
-   Consultez dans les paramètres le champ « Chemin réel actuel du fichier journal » ou vérifiez les journaux d'erreurs dans le répertoire de journaux utilisateur du système ; si la vérification du paquet utilise `DOCWEN_LOG_DIR`, consultez à la place le répertoire surchargé.

### Le modèle ne s'affiche pas ?

- Dans **Paramètres → Modèles**, vérifiez que le modèle est activé et correspond au format de sortie.
- Vérifiez que le fichier DOCX/XLSX peut être ouvert normalement.
- Actualisez après une modification externe ; importez les nouveaux fichiers.

### La fonction de correction ne fonctionne pas ?

- CLI `validate` vérifie directement `.md` et `.docx`. Il accepte également `.doc`, `.wps`, `.rtf` et `.odt`, après conversion préalable en DOCX par un programme Office local compatible. Vérifiez cette dépendance en cas d’échec.
- Par défaut, seuls les résultats sont affichés. Ajoutez `--report` pour enregistrer un rapport JSON pour Markdown ou un document distinct avec des commentaires pour Word.
-   Vérifiez si le document contient du texte modifiable.
-   Confirmez que les règles de correction sont activées dans les paramètres.

### Format de sortie non conforme aux attentes ?

- Ouvrez **Paramètres → Modèles**. Copiez les modèles intégrés avant de les modifier ; les modèles personnalisés sont directement modifiables.
- Ajustez les styles dans Word, Excel ou WPS, enregistrez puis actualisez la liste.
- Sélectionnez le modèle personnalisé avant de générer de nouveaux fichiers.

### Les cellules de formule sont vides après la conversion Excel vers Markdown ?

C'est un comportement attendu. Le programme lit les **valeurs mises en cache** des cellules plutôt que les formules elles-mêmes.

**Raison technique** :
-   Dans les fichiers Excel, les cellules de formule stockent à la fois la formule et le dernier résultat calculé (valeur mise en cache).
- DocWen lit le dernier résultat de la formule enregistré dans le classeur.
-   Si le fichier n'a jamais été ouvert dans Excel (par exemple, généré par un programme), ou a été édité mais pas ré-enregistré, la valeur mise en cache sera vide.

**Solution** :
1.  Ouvrez le fichier dans Excel.
2.  Attendez que le calcul des formules soit terminé.
3.  Enregistrez le fichier.
4.  Convertissez à nouveau.

## 🔒 Sécurité et confidentialité

DocWen traite les fichiers sur votre ordinateur et ne propose ni téléversement de fichiers, ni télémétrie, ni téléchargement en ligne, ni service réseau. Il limite l’accès au réseau de ses propres composants Python. Si cette protection ne peut pas être activée, DocWen ne poursuit pas son exécution.

Les programmes lancés séparément, tels que Word/Office, WPS et LibreOffice, y compris leurs processus auxiliaires, suivent leurs propres réglages réseau et ceux du système. Cette restriction ne les couvre pas. Vérifiez aussi leurs réglages lorsque vous traitez des fichiers sensibles.

La [documentation d’architecture](../architecture.md) explique le fonctionnement et les limites de cette protection. En cas d’échec du démarrage ou d’une conversion, consultez le [guide de dépannage](../maintenance/troubleshooting.md).

## 📜 Licence

Ce projet est sous licence **GNU Affero General Public License (AGPL-3.0-or-later)**.

[![License: AGPL v3](https://img.shields.io/badge/License-AGPL%20v3-blue.svg)](https://www.gnu.org/licenses/agpl-3.0)

- Les paquets utilisent les versions AGPL de PyMuPDF, PyMuPDF4LLM et PyMuPDF Layout. Consultez le [code source correspondant](../../SOURCE_CODE.txt).
- La GUI actuelle peut utiliser `PySide6-Fluent-Widgets` (QFluentWidgets) sur les chemins d’hôte pris en charge ; cette dépendance suit un modèle de double licence `GPLv3 / commerciale`, tandis que ce dépôt continue d’être distribué sous AGPL.
-   Vous êtes libre d'utiliser, de modifier et de distribuer ce logiciel.
-   Si vous modifiez ce logiciel et fournissez des services sur un réseau, vous devez fournir le code source modifié aux utilisateurs.
-   Pour des informations détaillées sur la licence, veuillez consulter le fichier [LICENSE](../../LICENSE).
- Pour les mentions des composants tiers, consultez [LICENSE_THIRD_PARTY.txt](../../LICENSE_THIRD_PARTY.txt) ; le resume de distribution se trouve dans [NOTICE.txt](../../NOTICE.txt).

### Contact

- [Questions, anomalies et suggestions](https://github.com/ZHYX91/docwen/issues/new/choose)
- [Signaler un problème sensible en privé](https://github.com/ZHYX91/docwen/security/advisories/new)

---

**Auteur** : ZhengYX
