# References Checker

**Vérificateur de cohérence entre citations et bibliographie**

References Checker est un outil destiné aux auteurs, chercheurs, étudiants et éditeurs scientifiques. Il permet de vérifier automatiquement la cohérence entre les citations présentes dans un texte et les références de sa bibliographie.

Développé par Thomas Perrin — CNRS, UMR 5608 TRACES.

---

## 🎯 À quoi ça sert ?

References Checker permet notamment de vérifier que :

- Toutes les citations du texte possèdent une référence correspondante dans la bibliographie.
- Toutes les références bibliographiques sont effectivement citées dans le texte.
- Les références ne comportent pas de doublons.
- Les références d'un même auteur publiées la même année sont correctement distinguées (`2018a`, `2018b`, etc.).
- La bibliographie respecte un ordre alphabétique cohérent.
- Les variantes de graphie des noms d'auteurs sont repérées.

L'application génère un rapport HTML interactif et un rapport CSV permettant d'examiner les résultats.

---

## 🔔 Suivre les mises à jour

Pour être informé des nouvelles versions de References Checker, des améliorations et des corrections, vous pouvez vous inscrire à la liste de diffusion :

👉 [References Checker – News](https://listes.services.cnrs.fr/wws/info/references-checker_news)

L'inscription est libre et vous pouvez vous désabonner à tout moment.

---

## ✨ Fonctionnalités

### Formats pris en charge

- **DOCX** (Microsoft Word), avec notes de bas de page et de fin.
- **ODT** (OpenDocument / LibreOffice), avec notes de bas de page.
- **PDF** (PDF contenant du texte, non scanné).
- **TXT** (texte brut).
- **MD** (Markdown).

### Deux modes d'analyse

- **Deux fichiers séparés** : un manuscrit et une bibliographie.
- **Un seul fichier** : détection de la section bibliographique dans le document complet.

Les intitulés de section reconnus comprennent notamment `Bibliographie`, `Bibliography`, `Références`, `References` et `Works Cited`.

### Détection des citations et des auteurs

- Citations parenthétiques et narratives.
- Citations de plusieurs auteurs : `et al.`, `et`, `&`, `and`.
- Noms composés et noms comportant des particules : `de`, `du`, `van`, `von`, `der`, `i`, `y`, `e`, `und`, etc.
- Indications de responsabilité : `dir.`, `éd.`, `(dir.)`, `[éd.]`, etc.
- Plusieurs citations regroupées dans une même parenthèse.
- Variantes orthographiques : accents, tirets et espaces, particules, majuscules et minuscules, ponctuation.

Les différentes formes d'une citation correspondant à une même référence bibliographique sont regroupées dans le rapport.

### Contrôles bibliographiques

- Citations absentes de la bibliographie.
- Références bibliographiques non citées.
- Doublons (même auteur, même année).
- Années ambiguës, notamment lorsque plusieurs références portent les suffixes `a`, `b`, etc.
- Suggestions de correspondances lorsque l'année citée est proche de celle d'une référence.
- Contrôle de l'ordre alphabétique des références.

### Interface

- Interface graphique avec Tkinter.
- Application bilingue français / anglais.
- Utilisation sans ligne de commande.
- Possibilité de distribuer l'application sous forme d'exécutable autonome.

### Vérification du style bibliographique

Une vérification indicative de la conformité à différents styles est proposée :

- APA 7th edition
- BSPF (Bulletin de la Société préhistorique française)
- Chicago
- Gallia Préhistoire
- Harvard
- IEEE
- ISO 690
- MLA 9th edition
- Nature
- Vancouver

Cette vérification repose sur des règles simplifiées et ne constitue pas une validation complète du style.

### Rapports

**Rapport HTML interactif :**
- Tableaux triables par clic sur les en-têtes.
- Navigation entre les différentes sections.
- Boutons permettant de copier les listes de résultats.
- Code couleur pour distinguer les correspondances, avertissements et erreurs.

**Rapport CSV :**
- Export des résultats pour une analyse complémentaire dans Excel ou LibreOffice.
- Conservation des informations sur les citations et les références détectées.

---

## ⚠️ Avertissement

References Checker est un outil d'assistance à la relecture, et non un outil de validation automatique. Ses résultats doivent toujours être vérifiés manuellement.

La détection repose sur des règles de reconnaissance des citations et des références. Des erreurs ou des omissions restent possibles, notamment dans les cas suivants :

- Formats de citation très éloignés des conventions auteur-date.
- Fautes de frappe importantes dans les noms ou les années.
- Citations présentes dans des images, tableaux, annexes ou fichiers externes non analysés.
- Bibliographies numérotées (IEEE, Vancouver) : la reconnaissance des appels numérotés dans le texte n'est pas prise en charge.
- Extraction incomplète de certaines notes ou de certains PDF.

La détection des variantes orthographiques peut également produire des rapprochements qui nécessitent une vérification humaine.

La vérification des styles bibliographiques est indicative : elle ne contrôle pas toutes les règles typographiques ou éditoriales propres à chaque revue.

---

## 🚀 Installation

### Option 1 : utiliser un exécutable

Téléchargez l'exécutable correspondant à votre système depuis la page [Releases](../../releases).

Aucune installation de Python n'est nécessaire.

Sous **Windows**, un avertissement antivirus peut apparaître au premier lancement.

Sous **macOS**, lors du premier lancement, vous pouvez obtenir un avertissement comme quoi "References Checker provient d'un développeur non identifié". Cela est normal (dû à l'absence de signature Apple Developer) et ne signifie absolument pas que l'application présente un risque. Deux méthodes permettent de lancer l'application 

- **Méthode 1 – Depuis le Finder**
	1. Localisez References Checker.app dans le Finder.
	2. Faites un clic droit (ou Ctrl + clic) sur l'application.
	3. Sélectionnez Ouvrir.
	4. Confirmez en cliquant à nouveau sur Ouvrir dans la fenêtre d'avertissement.

- **Méthode 2 – Depuis les réglages de macOS**
	1. Essayez d'ouvrir l'application une première fois.
	2. Ouvrez Réglages Système > Confidentialité et sécurité.
	3. Dans la rubrique Sécurité, repérez le message concernant References Checker.
	4. Cliquez sur Ouvrir quand même, puis confirmez votre choix.

Ces manipulations ne sont nécessaires qu'au premier lancement. Elles permettent d'autoriser individuellement References Checker sans désactiver les protections générales de macOS.

*Important : n'utilisez ces méthodes que si vous avez téléchargé l'application depuis le dépôt officiel References Checker sur GitHub.*

### Option 2 : lancer depuis les sources

Prérequis : Python 3.9 ou supérieur.

```bash
git clone https://github.com/tomax31/references-checker.git
cd references-checker
python references_checker.py
```

Les dépendances nécessaires sont installées automatiquement au premier lancement si elles sont manquantes.

Dépendances principales :
- `python-docx`
- `odfpy`
- `pypdf`

---

## 📖 Utilisation

### Mode 1 : deux fichiers séparés

1. Sélectionnez le manuscrit.
2. Sélectionnez le fichier contenant la bibliographie.
3. Cliquez sur « Vérifier ».

### Mode 2 : un seul fichier

1. Sélectionnez le document complet.
2. Indiquez le titre de la section bibliographique.
3. Cliquez sur « Vérifier ».

### Résultats

Deux fichiers sont générés :

- `<nom>_rapport_references.html` : rapport interactif.
- `<nom>_rapport_references.csv` : export des résultats.

---

## 🧪 Fichiers de test

Le dépôt contient un dossier de tests permettant de vérifier le fonctionnement de l'application :

- Mode un fichier et mode deux fichiers.
- Français et anglais.
- Formats DOCX, ODT, PDF, TXT et MD.

Les documents de test comportent volontairement plusieurs anomalies bibliographiques afin de vérifier les différentes fonctionnalités.

Consultez le README présent dans le dossier des tests pour les instructions détaillées.

---

## 🛠️ Compilation d'un exécutable

L'application peut être compilée avec PyInstaller :

```bash
pip install pyinstaller

pyinstaller --onefile --windowed \
    --icon=icon_ref_checker.ico \
    --add-data "icon_ref_checker.ico;." \
    references_checker.py
```

L'exécutable est généré dans le dossier `dist/`.

Sous macOS et Linux, remplacer le point-virgule `;` par deux-points `:` dans l'option `--add-data`.

PyInstaller ne réalise pas de compilation croisée : un exécutable Windows doit être compilé sous Windows, un exécutable macOS sous macOS, etc.

---

## 📄 Licence

Ce projet est distribué sous licence MIT. Voir le fichier [LICENSE](LICENSE).

---

## 📚 Citation

Si vous utilisez cet outil dans un travail de recherche, vous pouvez le citer comme suit :

```bibtex
@software{perrin_references_checker_2026,
  author    = {Perrin, Thomas},
  title     = {References Checker},
  year      = {2026},
  version   = {1.1.0},
  publisher = {CNRS, UMR 5608 TRACES},
  url       = {https://github.com/tomax31/references-checker}
}
```

---

## 🤝 Contribution

Les retours, suggestions et contributions sont les bienvenus.

- Bug ou problème : ouvrir une [issue](../../issues).
- Suggestion : ouvrir une issue avec le label `enhancement`.
- Contribution : les pull requests sont les bienvenues.

---

## 🙏 Remerciements

Merci aux collègues qui ont testé l'application et signalé des cas particuliers.

---

## 📞 Contact

**Thomas Perrin**  
CNRS, UMR 5608 TRACES  
thomas.perrin@cnrs.fr

Pour toute question ou suggestion, vous pouvez ouvrir une issue sur GitHub ou me contacter directement.
