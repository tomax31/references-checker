# REFERENCES CHECKER – TEST FILES
# Fichiers de test

Version : 1.1.0
Date : November 2026

---

## 1. Purpose / Objectif

**FR**

Ce dossier rassemble des fichiers destinés à tester le fonctionnement de References Checker.

Les documents sont fictifs. Ils permettent de vérifier la lecture des différents formats, la détection des citations dans le texte et leur correspondance avec les références bibliographiques, ainsi que l'identification de différentes anomalies.

**EN**

This folder contains files designed to test the functionality of References Checker.

The documents are fictional. They are intended to check the reading of different file formats, the detection of in-text citations and their matching with bibliographic references, as well as the identification of various anomalies.

## 2. Folder structure / Organisation des dossiers

Les fichiers sont organisés en quatre sous-dossiers correspondant aux deux modes de fonctionnement et aux deux langues disponibles.

The files are organised into four subfolders corresponding to the two operating modes and the two available languages.

### `tests_1_fichier_fr`

Mode un fichier – Français.

Contient cinq versions du même document de test, dans les formats suivants :

- DOCX
- ODT
- TXT
- PDF
- MD

### `tests_1_file_en`

Single-file mode – English.

Contains five versions of the same test document, in the following formats:

- DOCX
- ODT
- TXT
- PDF
- MD

### `tests_2_fichiers_fr`

Mode deux fichiers – Français.

Contient deux séries de cinq fichiers :

- `test_2_fichiers_ref_fr` : cinq versions du document contenant uniquement les références bibliographiques.
- `test_2_fichiers_txt_fr` : cinq versions du document contenant le texte principal.

### `tests_2_files_en`

Two-file mode – English.

Contains two series of five files:

- `test_2_files_ref_en` : five versions of the document containing only the bibliographic references.
- `test_2_files_txt_en` : five versions of the document containing the main text.

Les formats disponibles dans chaque série sont DOCX, ODT, TXT, PDF et MD.

The available formats in each series are DOCX, ODT, TXT, PDF and MD.

## 3. Recommended tests / Tests recommandés

**FR**

Pour vérifier le fonctionnement de l'application, il est recommandé de tester successivement les quatre dossiers :

1. Mode un fichier en français.
2. Mode un fichier en anglais.
3. Mode deux fichiers en français.
4. Mode deux fichiers en anglais.

Pour chaque dossier, tester les cinq formats disponibles.

**EN**

To check the application, the four folders should be tested in succession:

1. Single-file mode in French.
2. Single-file mode in English.
3. Two-file mode in French.
4. Two-file mode in English.

Test all five available formats in each folder.

## 4. Deliberate bibliographic anomalies / Anomalies bibliographiques volontaires

Les documents contiennent plusieurs anomalies introduites intentionnellement afin de vérifier les fonctions de contrôle de References Checker.

The documents contain several deliberately introduced anomalies to test the checking functions of References Checker.

| Anomaly / Anomalie | Description |
|---|---|
| Duplicate reference | The Garcia et al. (2016) reference appears twice. / La référence Garcia et al. (2016) apparaît deux fois. |
| Spelling discrepancy | The author's name appears as both Lefèvre and Lefevre. / Le nom de l'auteur apparaît sous les formes Lefèvre et Lefevre. |
| Uncited reference | Simon (2017) is included in the bibliography but is not cited in the text. / Simon (2017) figure dans la bibliographie mais n'est pas cité dans le texte. |
| Bibliographic ordering | The references are not arranged in strict alphabetical order. / Les références ne sont pas classées dans un ordre strictement alphabétique. |

## 5. Expected results / Résultats attendus

**FR**

Les tests doivent permettre de vérifier que :

- les cinq formats sont correctement lus ;
- les citations sont rapprochées des références bibliographiques ;
- les références en double sont identifiées ;
- les différences d'orthographe des noms d'auteurs sont signalées ;
- les références non citées sont détectées ;
- les problèmes de classement bibliographique sont repérés ;
- les deux modes de fonctionnement sont opérationnels en français et en anglais.

**EN**

The tests should make it possible to verify that:

- all five formats are correctly read;
- in-text citations are matched with bibliographic references;
- duplicate references are identified;
- spelling discrepancies in author names are flagged;
- uncited references are detected;
- bibliographic ordering issues are identified;
- both operating modes work correctly in French and English.

## 6. Important note / Remarque importante

**FR**

Tous les noms, titres et périodiques de ces documents sont fictifs. Ces fichiers sont exclusivement destinés aux tests logiciels et ne doivent pas être utilisés comme références scientifiques.

**EN**

All names, titles and journals in these documents are fictional. These files are intended exclusively for software testing and must not be used as scientific references.