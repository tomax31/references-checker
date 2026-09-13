[**Français**](./README.md) | [English](./README.en.md)

# References Checker

**Vérificateur de cohérence entre citations et bibliographie**

Un outil pour vérifier automatiquement que toutes les citations dans un texte ont une référence correspondante dans la bibliographie, et inversement.

Développé par [Thomas Perrin](mailto:thomas.perrin@cnrs.fr) — CNRS, UMR 5608 TRACES

---

## 🎯 À quoi ça sert ?

Vous rédigez ou relisez un article, un mémoire ou une thèse et vous voulez vérifier que :

- ✅ Toutes les citations dans le texte ont bien leur référence dans la bibliographie.
- ✅ Toutes les références de la bibliographie sont bien citées quelque part dans le texte.
- ✅ Il n'y a pas de doublons (même auteur, même année).
- ✅ Les références multiples d'un même auteur pour une même année sont bien différenciées (`2018a`, `2018b`, ...).
- ✅ La bibliographie respecte un style défini (APA, IEEE, BSPF, Gallia Préhistoire, etc.).

**References Checker** fait tout ça automatiquement et génère un rapport HTML avec les problèmes détectés, ainsi qu'un rapport CSV pour l'analyse.

---

## ✨ Fonctionnalités

### Formats supportés

- **DOCX** (Word) — avec notes de bas de page et de fin.
- **ODT** (OpenDocument/LibreOffice) — avec notes de bas de page.
- **PDF** (PDF texte, pas les scans).
- **TXT** et **MD** (Markdown).

### Deux modes d'analyse

- **Deux fichiers séparés** : un manuscrit + une bibliographie.
- **Un seul fichier** : détection automatique de la section bibliographie (fonctionne avec `Bibliographie`, `Bibliography`, `Références`, `References`, `Works Cited`, etc.).

### Interface

- 🌍 **Bilingue** : français / anglais.
- 🖥️ **Interface graphique** (Tkinter) — pas besoin de ligne de commande.
- 📦 **Distribuable** en exécutable autonome (Windows, macOS, Linux).

### Détection intelligente

- **Noms composés** : `Aubry et al.`, `Bridault et Chaix`, `Martí Oliver et Hernández Pérez`, `Fat Cheung`, `Albrecht et Moser`.
- **Particules** : `de`, `du`, `van`, `von`, `i` (catalan), `y` (espagnol), `e` (italien), `und` (allemand).
- **Rôles** : `dir.`, `éd.`, `(dir.)`, `[dir.]`.
- **Co-auteurs** : `et al.`, `&`, `and`, `et`.
- **Multiples citations** : `(Dupont, 2020 ; Durand, 2021)`, `(Cadenel 2022, 2023)`.
- **Variantes** : tirets, accents, majuscules/minuscules, ponctuation.

### Vérification de style

Vérification **légère** de la conformité des références à un style bibliographique :

- APA 7th edition
   BSPF (Bulletin de la Société préhistorique française)
- Chicago (author-date et notes-bibliography)
- Gallia Préhistoire
- Harvard
- IEEE
- ISO 690
- MLA 9th edition
- Nature
- Vancouver

Attention : les enrichissements typographiques (gras, italiques, etc.) ne sont pas testés.

### Rapports

- **Rapport HTML** interactif :
  - Tableaux triables par clic sur les en-têtes.
  - Ancres pour naviguer entre les sections.
  - Boutons "Copier la liste" pour coller les résultats dans un courriel ou un document texte.
  - Code couleur clair (vert = OK, orange = avertissement, rouge = erreur).
- **Rapport CSV** : export complet pour analyse dans Excel/LibreOffice.

---
## ⚠️ Avertissement

**References Checker** est un outil d'assistance, pas un outil de validation automatique. Ses résultats doivent toujours être vérifiés manuellement.

### Faux négatifs possibles

La détection est conçue pour être **très tolérante** (variantes d'orthographe, accents, tirets, particules, noms composés, `et al.`, `dir.`, `éd.`, etc.), mais elle ne peut pas tout détecter. Des faux négatifs peuvent survenir dans les cas suivants :

- **Non-respect des règles typographiques de base** dans le manuscrit ou la   bibliographie (par exemple : auteur et année non séparés par une virgule, absence de parenthèses, ponctuation incohérente, etc.).
- **Références citées dans des fichiers externes** : images, tableaux, annexes, notes de fin non standard, fichiers joints, etc. Seuls les fichiers fournis en entrée sont analysés.
- **Fautes de frappe** dans les noms d'auteurs ou les années : une différence d'un seul caractère peut empêcher la reconnaissance (par exemple `Dupond` au lieu de `Dupont`).
- **Formats de citations très éloignés** des conventions courantes (auteur-date).
- **Bibliographies numérotées** (style IEEE, Vancouver) : la détection des citations numérotées dans le texte n'est pas prise en charge actuellement.
- **Notes de bas de page ou de fin** dans les formats PDF : leur extraction est parfois incomplète selon la qualité du PDF.

### Outil de cohérence stylistique : indicatif uniquement

La vérification de conformité à un style bibliographique (APA, IEEE, BSPF, Gallia Préhistoire, etc.) est **actuellement indicative**. Elle repose sur des règles simples (présence de parenthèses, ordre des éléments, ponctuation) et **ne contrôle pas** :
- Les enrichissements typographiques (gras, italiques, petites capitales, etc.)
- Les règles fines de chaque style (ponctuation exacte, ordre des prénoms, etc.)
- La cohérence entre l'appel dans le texte et le style de la bibliographie

Les non-conformités signalées doivent donc être **interprétées avec discernement** et vérifiées manuellement.

### En résumé

> **References Checker** vous aide à repérer les incohérences les plus fréquentes, mais **ne remplace pas une relecture humaine attentive**.
> Considérez ses résultats comme une aide à la vérification, et non comme une vérité absolue.

---


## 🚀 Installation

### Option 1 : Utiliser l'exécutable (recommandé pour les utilisateurs)

Téléchargez le fichier `.exe` (Windows), `.app` (macOS) ou le binaire (Linux) depuis la page [Releases](../../releases) et lancez-le par double-clic.

Aucune installation de Python n'est nécessaire.

> **Note** : au premier lancement **sous Windows**, votre antivirus peut signaler un faux positif. C'est un problème connu avec les exécutables générés par PyInstaller. Cliquez sur « Informations complémentaires » puis « Exécuter quand même ».
> Sous **macOS** : References-checker est une application "non signée", ce qui déclenchera un message d'avertissement au premier lancement. Faire un clic droit > "Ouvrir" pour contourner le blocage.

### Option 2 : Lancer depuis les sources (pour les développeurs)

**Prérequis** : Python 3.9 ou supérieur.

```bash
# Cloner le dépôt
git clone https://github.com/tomax31/references-checker.git
cd references_checker

# Installer les dépendances
pip install -r requirements.txt

# Lancer l'application
python references_checker.py
```

**Dépendances** :
- `python-docx` (lecture DOCX)
- `odfpy` (lecture ODT)
- `pypdf` (lecture PDF)

Ces dépendances sont installées automatiquement au premier lancement si elles sont manquantes.

---

## 📖 Utilisation

### Mode 1 : Deux fichiers séparés

1. Sélectionnez votre **manuscrit** (DOCX, ODT, PDF, TXT, MD)
2. Sélectionnez votre **bibliographie** (même chose)
3. Cliquez sur **Vérifier**

### Mode 2 : Un seul fichier

1. Sélectionnez votre **document complet**
2. Indiquez le titre de la section bibliographie (par défaut : `Bibliographie`)
3. Cliquez sur **Vérifier**

### Options

- **Seuil de suggestions** : nombre d'années d'écart pour proposer des corrections (par défaut : 2 ans)
- **Style bibliographique** : choisissez un style à vérifier ou laissez « aucune vérification »

### Résultat

Deux fichiers sont générés à côté du document source :

- `<nom>_rapport_references.html` — rapport visuel interactif
- `<nom>_rapport_references.csv` — données brutes pour analyse

---

## 🖼️ Aperçu

### Interface

![Interface de References Checker](docs/interface_fr.png)

### Rapport HTML

![Rapport HTML avec tableaux colorés](docs/rapport_html_fr.png)

---

## 🛠️ Compilation d'un exécutable

Pour créer un exécutable autonome avec PyInstaller :

```bash
# Installer PyInstaller
pip install pyinstaller

# Compiler
pyinstaller --onefile --windowed \
    --icon=icon_ref_checker.ico \
    --add-data "icon_ref_checker.ico;." \
    references_checker.py
```

L'exécutable sera dans le dossier `dist/`.

**Notes** :
- Sous macOS/Linux, remplacer `;` par `:` dans `--add-data`
- PyInstaller **ne compile pas de façon croisée** : un `.exe` Windows doit être compilé sous Windows, un `.app` macOS sous macOS, etc.

---

## 📄 Licence

Ce projet est distribué sous licence **MIT**. Voir le fichier [LICENSE](LICENSE) pour plus de détails.

En résumé : vous pouvez utiliser, modifier et redistribuer ce logiciel librement, y compris dans un cadre commercial, à condition de conserver la mention de copyright.

---

## 📚 Citation

Si vous utilisez cet outil dans un travail de recherche, vous pouvez le citer comme suit :

```bibtex
@software{perrin_references_checker_2026,
  author    = {Perrin, Thomas},
  title     = {References Checker},
  year      = {2026},
  version   = {1.0.0},
  publisher = {CNRS, UMR 5608 TRACES},
  url       = {https://github.com/tomax31/references-checker.git}
}
```

---

## 🤝 Contribution

Les retours, suggestions et contributions sont les bienvenus.

- **Bug ou problème** : ouvrez une [issue](../../issues) en décrivant le problème
- **Suggestion** : ouvrez une issue avec le label `enhancement`
- **Pull request** : bienvenue ! Merci d'expliquer le contexte dans la description

---

## 🙏 Remerciements
Merci aux collègues qui ont testé l'outil et signalé des cas particuliers

---

## 📞 Contact

**Thomas Perrin**
CNRS, UMR 5608 TRACES
📧 thomas.perrin@cnrs.fr

Pour toute question ou suggestion, n'hésitez pas à ouvrir une issue sur GitHub ou à me contacter directement.
