# REFERENCES CHECKER — TEST FILES
# FICHIERS DE TEST

---

# VERSION FRANÇAISE

## 1. Objectif

Ce dossier contient des fichiers destinés à tester les différentes fonctionnalités de References Checker.

Les documents permettent notamment de vérifier :
- La lecture des différents formats de fichiers.
- Le fonctionnement des modes « un fichier » et « deux fichiers ».
- La détection des citations et des références bibliographiques.
- Le repérage des citations absentes de la bibliographie.
- Le repérage des références bibliographiques non citées.
- La détection des doublons et des années ambiguës.
- La reconnaissance des variantes orthographiques des noms d'auteurs.
- Le regroupement des différentes formes de citation correspondant à une même référence.
- Le contrôle de l'ordre alphabétique de la bibliographie.

Les documents français et anglais contiennent des anomalies bibliographiques volontairement introduites.

Toutes les références, les personnes, les titres et les revues mentionnés dans ces documents sont fictifs.

## 2. Organisation des fichiers

Le dossier est organisé de la manière suivante :

```text
Tests/
├── README.txt
│
├── tests_1_fichier_fr/
│   ├── test_1_fichier_fr.docx
│   ├── test_1_fichier_fr.odt
│   ├── test_1_fichier_fr.txt
│   ├── test_1_fichier_fr.pdf
│   └── test_1_fichier_fr.md
│
├── tests_1_file_en/
│   ├── test_1_file_en.docx
│   ├── test_1_file_en.odt
│   ├── test_1_file_en.txt
│   ├── test_1_file_en.pdf
│   └── test_1_file_en.md
│
├── tests_2_fichiers_fr/
│   ├── test_2_fichiers_ref_fr.*
│   └── test_2_fichiers_txt_fr.*
│
└── tests_2_files_en/
    ├── test_2_files_ref_en.*
    └── test_2_files_txt_en.*
```

Chaque dossier contient les versions DOCX, ODT, TXT, PDF et MD des documents correspondants.

## 3. Tests à effectuer

### Mode « Un fichier »

Dossiers :
- `tests_1_fichier_fr`
- `tests_1_file_en`

Chaque document contient à la fois le texte et sa bibliographie.

Sélectionner le document dans le mode « Un fichier », puis lancer la vérification en indiquant le titre de la section bibliographique.

### Mode « Deux fichiers »

Dossiers :
- `tests_2_fichiers_fr`
- `tests_2_files_en`

Chaque ensemble comprend deux documents :
- Un fichier contenant le texte.
- Un fichier contenant uniquement la bibliographie.

Sélectionner les deux fichiers dans le mode « Deux fichiers », puis lancer la vérification.

## 4. Anomalies bibliographiques volontairement introduites

Les documents comportent plusieurs cas destinés à tester les capacités de détection de l'application.

| Anomalie | Cas testé |
|---|---|
| Citation absente de la bibliographie | Une citation présente dans le texte ne possède pas de référence correspondante. |
| Référence non citée | Une référence figure dans la bibliographie mais n'est jamais appelée dans le texte. |
| Doublon | Une même référence apparaît deux fois dans la bibliographie. |
| Variante orthographique | Différence de graphie entre le nom cité et celui de la bibliographie. |
| Noms composés et particules | Reconnaissance de noms tels que « van der Stuck » ou « de Broër ». |
| Citations de plusieurs auteurs | Reconnaissance des formes « et », « & », « et al. », etc. |
| Années suffixées | Distinction entre deux références d'un même auteur publiées la même année (1968a, 1968b). |
| Citation sans suffixe | Une citation indique seulement 1968 alors que deux références 1968a et 1968b existent. |
| Ordre bibliographique | Vérification de l'ordre alphabétique des références. |

## 5. Résultats de référence

Les résultats ci-dessous correspondent au test du fichier :

`test_1_fichier_fr.odt`

Mode : un fichier — français.

### 5.1. Statistiques générales

| Indicateur | Résultat attendu |
|---|---:|
| Citations détectées | 11 |
| Références bibliographiques détectées | 12 |
| Correspondances trouvées | 9 |
| Citations absentes de la bibliographie | 2 |
| Références bibliographiques non citées | 3 |
| Suggestions de corrections | 0 |
| Non-conformités au style | 0 |

### 5.2. Correspondances trouvées

Neuf lignes de correspondance sont affichées.

Les cas particuliers sont les suivants :

- **De Broër / De Broer (2019)** : les deux formes sont regroupées sur une seule ligne. Les différences d'accents et de graphie sont signalées.
- **van der Stuck / Van Stuck (1995)** : la différence de particules est signalée.
- **Garcia (2016)** : deux correspondances apparaissent car la référence est présente deux fois dans la bibliographie. Le doublon est également signalé dans la section correspondante.

### 5.3. Citations absentes de la bibliographie

Deux citations sont signalées :

- Escalon de Fonton (1968).
- Perrin (2012).

Le cas d'Escalon de Fonton est particulier : deux références existent dans la bibliographie, mais elles portent les suffixes 1968a et 1968b.

### 5.4. Références bibliographiques non citées

Trois références sont signalées :

- Escalon de Fonton (1968a).
- Escalon de Fonton (1968b).
- Simon (2017).

### 5.5. Doublons

La référence Garcia (2016) apparaît deux fois dans la bibliographie.

Les deux occurrences sont signalées.

### 5.6. Plusieurs références pour le même auteur et la même année

Deux références d'Escalon de Fonton portent la même année de publication :

- Escalon de Fonton (1968a).
- Escalon de Fonton (1968b).

Le texte contient une citation sans suffixe : « Escalon de Fonton (1968) ».

Le rapport doit signaler explicitement que cette citation ne permet pas de distinguer les deux publications.

Ce cas illustre la différence entre une citation absente au sens strict de la comparaison automatique et une ambiguïté bibliographique qui nécessite une correction dans le texte.

### 5.7. Conformité au style bibliographique

Le test ne fait apparaître aucune non-conformité au style sélectionné.

Ce résultat ne constitue pas une validation exhaustive de la mise en forme bibliographique.

## 6. Comparaison des formats

Les cinq formats sont destinés à contenir le même texte et les mêmes anomalies bibliographiques.

Les résultats de fond attendus sont donc équivalents entre DOCX, ODT, TXT, PDF et MD, même si certaines différences d'extraction ou de mise en forme peuvent apparaître.

Les tests permettent notamment de vérifier que :
- Les titres de sections sont correctement reconnus.
- Les accents et caractères spéciaux sont conservés.
- Les paragraphes et les références sont correctement extraits.
- Les citations sont identifiées de manière cohérente.
- Les rapports HTML et CSV sont correctement générés.

## 7. Remarque importante

Les documents de test sont volontairement construits pour provoquer des alertes.

Une alerte ne signifie donc pas nécessairement que l'application fonctionne mal : elle peut correspondre à une anomalie introduite intentionnellement dans le document.

L'objectif est de vérifier que References Checker détecte correctement ces cas et fournit des informations suffisamment précises pour permettre une vérification humaine.

---

# ENGLISH VERSION

## 1. Purpose

This folder contains test files designed to check the different features of References Checker.

The documents are intended to test:
- Reading of the supported file formats.
- Single-file and two-file analysis modes.
- Detection of in-text citations and bibliography entries.
- Identification of citations missing from the bibliography.
- Identification of uncited bibliography entries.
- Detection of duplicate references and ambiguous publication years.
- Recognition of spelling variations in author names.
- Grouping of different citation forms matching the same bibliography entry.
- Checking the alphabetical order of bibliography entries.

The French and English documents contain deliberately introduced bibliographic inconsistencies.

All references, people, titles and journals mentioned in these documents are fictional.

## 2. Folder structure

The folder is organised as follows:

```text
Tests/
├── README.txt
│
├── tests_1_fichier_fr/
│   ├── test_1_fichier_fr.docx
│   ├── test_1_fichier_fr.odt
│   ├── test_1_fichier_fr.txt
│   ├── test_1_fichier_fr.pdf
│   └── test_1_fichier_fr.md
│
├── tests_1_file_en/
│   ├── test_1_file_en.docx
│   ├── test_1_file_en.odt
│   ├── test_1_file_en.txt
│   ├── test_1_file_en.pdf
│   └── test_1_file_en.md
│
├── tests_2_fichiers_fr/
│   ├── test_2_fichiers_ref_fr.*
│   └── test_2_fichiers_txt_fr.*
│
└── tests_2_files_en/
    ├── test_2_files_ref_en.*
    └── test_2_files_txt_en.*
```

Each folder contains DOCX, ODT, TXT, PDF and MD versions of the corresponding documents.

## 3. Tests to perform

### Single-file mode

Folders:
- `tests_1_fichier_fr`
- `tests_1_file_en`

Each document contains both the text and its bibliography.

Select the document in Single-file mode, specify the bibliography section heading and run the check.

### Two-file mode

Folders:
- `tests_2_fichiers_fr`
- `tests_2_files_en`

Each set contains two documents:
- A file containing the text.
- A file containing only the bibliography.

Select both files in Two-file mode and run the check.

## 4. Deliberately introduced bibliographic inconsistencies

The documents include several cases designed to test the application's detection capabilities.

| Inconsistency | Test case |
|---|---|
| Citation missing from bibliography | An in-text citation has no matching bibliography entry. |
| Uncited reference | A bibliography entry is never cited in the text. |
| Duplicate | The same reference appears twice in the bibliography. |
| Spelling variation | The cited author name differs from the bibliography spelling. |
| Compound names and particles | Recognition of names such as "van der Stuck" or "de Broër". |
| Multiple authors | Recognition of "et", "&", "et al.", etc. |
| Year suffixes | Distinguishing two references by the same author published in the same year (1968a, 1968b). |
| Citation without suffix | The text cites 1968 while two references 1968a and 1968b exist. |
| Bibliographic order | Checking the alphabetical order of references. |

## 5. Reference results

The results below correspond to the following test file:

`test_1_fichier_fr.odt`

Mode: single file — French.

### 5.1. General statistics

| Indicator | Expected result |
|---|---:|
| Citations detected | 11 |
| Bibliography entries detected | 12 |
| Matches found | 9 |
| Citations missing from bibliography | 2 |
| Uncited bibliography entries | 3 |
| Correction suggestions | 0 |
| Style non-compliances | 0 |

### 5.2. Matches found

Nine match rows are displayed.

The following cases are noteworthy:

- **De Broër / De Broer (2019)**: both forms are grouped into a single row. Differences in accents and spelling are reported.
- **van der Stuck / Van Stuck (1995)**: the difference in name particles is reported.
- **Garcia (2016)**: two matches are displayed because the reference occurs twice in the bibliography. The duplicate is also reported in the corresponding section.

### 5.3. Citations missing from the bibliography

Two citations are reported:

- Escalon de Fonton (1968).
- Perrin (2012).

The Escalon de Fonton case is noteworthy: two bibliography entries exist, but they use the suffixes 1968a and 1968b.

### 5.4. Uncited bibliography entries

Three references are reported:

- Escalon de Fonton (1968a).
- Escalon de Fonton (1968b).
- Simon (2017).

### 5.5. Duplicates

The Garcia (2016) reference appears twice in the bibliography.

Both occurrences are reported.

### 5.6. Multiple references by the same author in the same year

Two references by Escalon de Fonton share the same publication year:

- Escalon de Fonton (1968a).
- Escalon de Fonton (1968b).

The text contains a citation without a suffix: "Escalon de Fonton (1968)".

The report should explicitly indicate that this citation does not distinguish between the two publications.

This case illustrates the difference between a citation that is technically unmatched by the automatic comparison and a bibliographic ambiguity that requires correction in the text.

### 5.7. Bibliographic style checking

The test does not report any non-compliance with the selected style.

This result does not constitute exhaustive validation of bibliography formatting.

## 6. Comparison across file formats

The five formats are intended to contain the same text and the same bibliographic inconsistencies.

The substantive results should therefore be equivalent across DOCX, ODT, TXT, PDF and MD, although some differences in extraction or formatting may occur.

The tests are intended to check that:
- Section headings are correctly recognised.
- Accents and special characters are preserved.
- Paragraphs and bibliography entries are correctly extracted.
- Citations are consistently identified.
- HTML and CSV reports are correctly generated.

## 7. Important note

The test documents are deliberately designed to generate warnings.

A warning does not necessarily mean that the application is malfunctioning: it may correspond to an inconsistency intentionally introduced into the document.

The purpose of these tests is to check that References Checker correctly detects these cases and provides sufficiently precise information for human verification.

