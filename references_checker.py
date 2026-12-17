#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Vérificateur de références bibliographiques
Fonctionnalités :
- Interface bilingue FR / EN
- Modes : deux fichiers séparés OU un seul fichier avec section bibliographie
- Formats : DOCX, ODT, TXT, PDF, MD
- Contrôles :
  * citations absentes de la bibliographie
  * références non citées
  * doublons auteur + année
  * 2018a / 2018b
  * noms composés et particules
  * "et al.", "dir.", "éd."
  * variantes simples de ponctuation / tiret
- Rapport HTML + CSV

Dépendances : python-docx, odfpy, pypdf
"""

import csv
import html
import re
import subprocess
import sys
import os
import json
import threading
import urllib.request
import urllib.error
import webbrowser
import platform
from collections import defaultdict
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# -------------------- chemin absolu --------------------

def resource_path(relative_path):
    """Retourne le chemin absolu d'une ressource (compilé ou non)."""
    try:
        # PyInstaller crée un dossier temporaire _MEIPASS
        base_path = sys._MEIPASS
    except AttributeError:
        # Mode normal : dossier du script
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# -------------------- configurations --------------------

APP_VERSION = "1.1.1"
APP_UPDATE = "12/2026"

# -------------------- traductions --------------------

TRANSLATIONS = {
    "fr": {
        "title": "Vérificateur de références bibliographiques",
        "subtitle": "Version {version} ({update}) — modes 2 fichiers / 1 fichier, FR/EN",
        "app_title": "VÉRIFICATEUR DE RÉFÉRENCES",
        "author_credit": "Développé par Thomas Perrin — CNRS, UMR 5608 TRACES",
        "about_menu": "À propos",
        "about_title": "À propos de References Checker",
        "about_description": "Outil de vérification de cohérence entre les citations du texte et la bibliographie.",
        "about_close": "Fermer",
        "show_report": "Afficher le rapport HTML",
        "open_report_error": "Impossible d'ouvrir le rapport HTML :\n{error}",
        
        "mode_frame": "Mode d'analyse",
        "mode_two_files": "Deux fichiers séparés (manuscrit + bibliographie)",
        "mode_one_file": "Un seul fichier (avec section bibliographie intégrée)",

        "formats_supported": "Formats : ODT, DOCX, TXT, PDF, MD",
        
        "manuscript": "Manuscrit :",
        "bibliography": "Bibliographie :",
        "document": "Document :",
        "bib_section": "Titre section biblio :",
        "bib_section_hint": '(ex: "Bibliographie", "Références", "References", "Works Cited")',
        "choose": "Choisir…",
        
        "year_threshold": "Seuil suggestions (années) :",
        "years": "ans",
        
        "options_frame": "Options d'analyse",
        "checks_frame": "Contrôles effectués",
        "check_missing": "Citations absentes de la bibliographie",
        "check_uncited": "Références bibliographiques jamais citées",
        "check_duplicates": "Doublons auteur + année",
        "check_ambiguous": "Plusieurs références du même auteur pour une même année",
        "check_variants": "Variantes : tirets, accents, noms composés",
        "check_etal": "Gestion de « et al. », « dir. », « éd. »",
        "check_coauthors": "Gestion des co-auteurs (et al., &, and)",
        "check_suggestions": "Suggestions de corrections (années proches)",
        "check_style": "Vérification de la conformité à un style (APA, IEEE, etc.)",
        "check_order": "Vérification de l'ordre alphabétique de la bibliographie (selon la règle sélectionnée)",
        
        "verify": "Vérifier",
        "language": "Langue :",
        "check_updates": "Vérifier les mises à jour",
        "update_available_title": "Mise à jour disponible",
        "update_available_msg": (
            "Une nouvelle version de References Checker est disponible.\n\n"
            "Version installée : {current}\n"
            "Dernière version : {latest}\n\n"
            "Voulez-vous ouvrir la page de téléchargement ?"
        ),
        "up_to_date_title": "Aucune mise à jour disponible",
        "up_to_date_msg": "Vous utilisez déjà la dernière version de References Checker ({version}).",
        "update_error_title": "Vérification impossible",
        "update_error_msg": "Impossible de vérifier les mises à jour. Vérifiez votre connexion Internet ou réessayez plus tard.",
        
        "status_initial": "Choisissez le mode et les fichiers.",
        "status_done": "Terminé — {missing} citation(s) absente(s), {suggestions} suggestion(s), {matches} correspondance(s).",
        
        "warning_files_missing_title": "Fichiers manquants",
        "warning_files_missing_msg": "Veuillez sélectionner les deux fichiers.",
        "warning_file_missing_title": "Fichier manquant",
        "warning_file_missing_msg": "Veuillez sélectionner le fichier.",
        "error_read_title": "Erreur de lecture",
        "error_read_msg": "Impossible de lire les fichiers :\n\n{error}",
        "error_bib_section_title": "Section bibliographie introuvable",
        "error_bib_section_msg": (
            "Impossible de trouver la section bibliographie dans le fichier.\n\n"
            "Vérifiez que le titre de la section est bien présent "
            "(par exemple : 'Bibliographie', 'Références', 'References', etc.)\n\n"
            "Vous pouvez aussi utiliser le mode 'Deux fichiers séparés'."
        ),
        "error_title": "Erreur",
        "error_msg": "Une erreur est survenue :\n\n{error}",
        
        "done_title": "Vérification terminée",
        "open_report_prompt": "Voulez-vous ouvrir le rapport HTML dans votre navigateur ?",
        "done_msg": (
            "Résumé de l'analyse :\n\n"
            "• Citations détectées : {citations}\n"
            "• Références détectées : {bibliography}\n"
            "• Correspondances exactes : {matches}\n"
            "• Citations absentes : {missing}\n"
            "• Suggestions de corrections : {suggestions}\n"
            "• Références non citées : {uncited}\n"
            "• Doublons : {duplicates}\n\n"
            "• Non-conformités au style : {style_problems}\n"
            "• Anomalies d'ordre bibliographique : {order_problems}\n"
            "  Règle utilisée : {order_label}"
        ),
        
        "install_title": "Modules manquants",
        "install_msg": (
            "Le programme a besoin des modules suivants :\n\n{modules}\n\n"
            "Voulez-vous que Python tente de les installer automatiquement ?\n\n"
            "Une connexion Internet peut être nécessaire."
        ),
        "install_error_title": "Installation impossible",
        "install_error_msg": (
            "L'installation automatique a échoué.\n\n"
            "Commande à exécuter manuellement :\n{cmd}\n\n"
            "Détail : {error}"
        ),

        # Vérification du style
        "style_frame": "Style bibliographique à vérifier :",
        "style_none": "(aucune vérification)",
        "html_style_title": "6. Conformité au style bibliographique",
        "html_style_note": "Vérification légère basée sur les caractéristiques discriminantes du style sélectionné.",
        "html_cards_style": "Non-conformités au style",
        "col_reference_short": "Référence",
        "col_rule": "Règle non respectée",
        "col_severity": "Sévérité",
        "severity_error": "Erreur",
        "severity_warn": "Avertissement",
        "style_ok": "Toutes les références semblent conformes au style.",
        
        # Rapport HTML
        "html_title": "Rapport de vérification bibliographique",
        "html_h1": "Vérification des références bibliographiques",
        "html_source": "Source",
        "html_matches_found": "correspondances trouvées",
        "html_cards_citations": "Citations détectées",
        "html_cards_bib": "Références détectées",
        "html_cards_missing": "Citations absentes",
        "html_cards_uncited": "Références non citées",
        "html_cards_suggestions": "Suggestions de corrections",
        "html_matches_title": "Correspondances trouvées",
        "html_missing_title": "1. Citations absentes de la bibliographie",
        "html_close_title": "2. Suggestions de corrections",
        "html_close_note": "Citations qui pourraient correspondre à des références avec une année proche.",
        "html_uncited_title": "3. Références bibliographiques non citées",
        "html_dup_title": "4. Doublons auteur + année",
        "html_amb_title": "5. Plusieurs références pour le même auteur et la même année",
        "html_amb_note": "Ces références devraient probablement utiliser des suffixes a, b, c...",

        "order_frame": "Ordre de classement de la bibliographie :",
        "order_none": "(aucune vérification)",
        "order_rule1": "Règle 1 — premier auteur puis année",
        "order_rule2": "Règle 2 — auteur seul, puis coauteurs par année",
        "order_rule3": "Règle 3 — auteur seul, puis coauteurs par ordre alphabétique",
        "html_order_title": "7. Ordre alphabétique de la bibliographie",
        "html_order_note": "Les positions indiquées sont celles de la liste extraite. La position attendue est calculée selon la règle sélectionnée ; aucune référence n'est déplacée automatiquement.",
        "html_cards_order": "Erreurs d'ordre bibliographique",
        "order_position": "Position actuelle",
        "order_expected": "Position attendue",
        "order_reference": "Référence mal classée",
        "order_ok": "Aucune anomalie de classement détectée.",
        
        "col_citation": "Citation",
        "col_author_extracted": "Auteur extrait",
        "col_year": "Année",
        "col_match": "Correspond dans bibliographie",
        "col_author": "Auteur",
        "col_reference": "Référence",
        "col_suggestions": "Suggestions (année diff.)",

        "report_footer_line1": "Rapport généré par References Checker {version} ({update})",
        "report_footer_line2": "Développé par Thomas Perrin — CNRS, UMR 5608 TRACES",
        
        "none": "Aucune",
        "no_match": "Aucune correspondance",
        "no_suggestion": "Aucune suggestion",
        "report_created": "Les rapports HTML et CSV sont créés à côté du fichier source.",
        
        "pdf_scan_warning": (
            "[ATTENTION] Le PDF '{path}' semble être un scan. "
            "L'analyse risque d'être incomplète (OCR nécessaire)."
        ),
        "pdf_page_error": "[ATTENTION] Erreur extraction PDF page {page}: {error}",
        
        "read_pdf_formats": "PDF",
    },
    
    "en": {
        "title": "Bibliography References Checker",
        "subtitle": "Version {version} ({update}) — 2-file / 1-file modes, FR/EN",
        "app_title": "REFERENCES CHECKER",
        "author_credit": "Developed by Thomas Perrin — CNRS, UMR 5608 TRACES",
        "about_menu": "About",
        "about_title": "About References Checker",
        "about_description": "A tool for checking consistency between in-text citations and the bibliography.",
        "about_close": "Close",
        "show_report": "Open HTML report",
        "open_report_error": "Unable to open the HTML report:\n{error}",
        
        "mode_frame": "Analysis mode",
        "mode_two_files": "Two separate files (manuscript + bibliography)",
        "mode_one_file": "Single file (with built-in bibliography section)",

        "formats_supported": "Formats: ODT, DOCX, TXT, PDF, MD",
        
        "manuscript": "Manuscript:",
        "bibliography": "Bibliography:",
        "document": "Document:",
        "bib_section": "Bibliography section title:",
        "bib_section_hint": '(e.g. "Bibliography", "References", "Works Cited", "Bibliographie")',
        "choose": "Browse…",
        
        "year_threshold": "Suggestion threshold (years):",
        "years": "years",
        
        "options_frame": "Analysis options",
        "checks_frame": "Checks performed",
        "check_missing": "Citations missing from bibliography",
        "check_uncited": "Bibliography entries never cited",
        "check_duplicates": "Duplicate author + year",
        "check_ambiguous": "Multiple references for the same author and year",
        "check_variants": "Variants: hyphens, accents, compound names",
        "check_etal": 'Handling of "et al.", "ed.", "dir."',
        "check_coauthors": 'Co-authors handling ("et al.", "&", "and")',
        "check_suggestions": "Correction suggestions (close years)",
        "check_style": "Style conformity check (APA, IEEE, etc.)",
        "check_order": "Bibliography alphabetical order check (according to the selected rule)",
        
        "verify": "Check",
        "language": "Language:",
        "check_updates": "Check for updates",
        "update_available_title": "Update available",
        "update_available_msg": (
            "A new version of References Checker is available.\n\n"
            "Installed version: {current}\n"
            "Latest version: {latest}\n\n"
            "Would you like to open the download page?"
        ),
        "up_to_date_title": "No update available",
        "up_to_date_msg": "You are already using the latest version of References Checker ({version}).",
        "update_error_title": "Unable to check for updates",
        "update_error_msg": "Unable to check for updates. Please check your Internet connection or try again later.",
        
        "status_initial": "Select the mode and files.",
        "status_done": "Done — {missing} missing citation(s), {suggestions} suggestion(s), {matches} match(es).",
        
        "warning_files_missing_title": "Missing files",
        "warning_files_missing_msg": "Please select both files.",
        "warning_file_missing_title": "Missing file",
        "warning_file_missing_msg": "Please select the file.",
        "error_read_title": "Read error",
        "error_read_msg": "Cannot read the files:\n\n{error}",
        "error_bib_section_title": "Bibliography section not found",
        "error_bib_section_msg": (
            "Could not find the bibliography section in the file.\n\n"
            "Check that the section title is present "
            "(e.g. 'Bibliography', 'References', 'Works Cited', etc.)\n\n"
            "You can also use the 'Two separate files' mode."
        ),
        "error_title": "Error",
        "error_msg": "An error occurred:\n\n{error}",
        
        "done_title": "Check completed",
        "open_report_prompt": "Would you like to open the HTML report in your browser?",
        "done_msg": (
            "Analysis summary:\n\n"
            "• Citations detected: {citations}\n"
            "• References detected: {bibliography}\n"
            "• Exact matches: {matches}\n"
            "• Missing citations: {missing}\n"
            "• Correction suggestions: {suggestions}\n"
            "• Uncited references: {uncited}\n"
            "• Duplicates: {duplicates}\n\n"
            "• Style non-conformities: {style_problems}\n"
            "• Bibliography order anomalies: {order_problems}\n"
            "  Rule used: {order_label}"
        ),
        
        "install_title": "Missing modules",
        "install_msg": (
            "The program requires the following modules:\n\n{modules}\n\n"
            "Do you want Python to attempt to install them automatically?\n\n"
            "An Internet connection may be required."
        ),
        "install_error_title": "Installation failed",
        "install_error_msg": (
            "Automatic installation failed.\n\n"
            "Command to run manually:\n{cmd}\n\n"
            "Details: {error}"
        ),

        # Style check
        "style_frame": "Bibliographic style to check:",
        "style_none": "(no check)",
        "html_style_title": "6. Bibliographic style conformity",
        "html_style_note": "Light check based on distinguishing features of the selected style.",
        "html_cards_style": "Style non-conformities",
        "col_reference_short": "Reference",
        "col_rule": "Rule not respected",
        "col_severity": "Severity",
        "severity_error": "Error",
        "severity_warn": "Warning",
        "style_ok": "All references seem to conform to the style.",
        
        # HTML report
        "html_title": "Bibliography check report",
        "html_h1": "Bibliography reference check",
        "html_source": "Source",
        "html_matches_found": "matches found",
        "html_cards_citations": "Citations detected",
        "html_cards_bib": "References detected",
        "html_cards_missing": "Missing citations",
        "html_cards_uncited": "Uncited references",
        "html_cards_suggestions": "Correction suggestions",
        "html_matches_title": "Matches found",
        "html_missing_title": "1. Citations missing from bibliography",
        "html_close_title": "2. Correction suggestions",
        "html_close_note": "Citations that may match references with a close year.",
        "html_uncited_title": "3. Bibliography entries never cited",
        "html_dup_title": "4. Duplicate author + year",
        "html_amb_title": "5. Multiple references for the same author and year",
        "html_amb_note": "These references should probably use suffixes a, b, c...",

        "order_frame": "Bibliography ordering rule:",
        "order_none": "(no check)",
        "order_rule1": "Rule 1 — first author, then year",
        "order_rule2": "Rule 2 — sole author, then co-authored works by year",
        "order_rule3": "Rule 3 — sole author, then co-authored works alphabetically by co-authors",
        "html_order_title": "7. Alphabetical order of the bibliography",
        "html_order_note": "Positions refer to the extracted list. Expected positions are calculated using the selected rule; references are never reordered automatically.",
        "html_cards_order": "Bibliography ordering errors",
        "order_position": "Current position",
        "order_expected": "Expected position",
        "order_reference": "Misordered reference",
        "order_ok": "No ordering problem detected.",
        
        "col_citation": "Citation",
        "col_author_extracted": "Extracted author",
        "col_year": "Year",
        "col_match": "Matches in bibliography",
        "col_author": "Author",
        "col_reference": "Reference",
        "col_suggestions": "Suggestions (year diff.)",

        "report_footer_line1": "Report generated by References Checker {version} ({update})",
        "report_footer_line2": "Developed by Thomas Perrin — CNRS, UMR 5608 TRACES",
        
        "none": "None",
        "no_match": "No match",
        "no_suggestion": "No suggestion",
        "report_created": "HTML and CSV reports are created next to the source file.",
        
        "pdf_scan_warning": (
            "[WARNING] PDF '{path}' appears to be a scan. "
            "Analysis may be incomplete (OCR required)."
        ),
        "pdf_page_error": "[WARNING] PDF extraction error on page {page}: {error}",
        
        "read_pdf_formats": "PDF",
    },
}


def tr(lang, key, **kwargs):
    """Traduit une clé selon la langue."""
    text = TRANSLATIONS.get(lang, TRANSLATIONS["fr"]).get(key, key)
    if kwargs:
        return text.format(**kwargs)
    return text


# Variable globale pour la langue courante (utilisée par les fonctions de lecture)
_current_lang = "fr"


def set_lang(lang):
    global _current_lang
    _current_lang = lang


# -------------------- styles bibliographiques --------------------

STYLE_RULES = {
    "APA": {
        "label": "APA 7th edition",
        "rules": [
            {
                "name": "Année entre parenthèses après l'auteur",
                "regex": r"\(\d{4}[a-z]?\)",
                "expected": True,
                "severity": "error",
            },
            {
                "name": "Initiales du prénom après le nom (A.)",
                "regex": r"[A-Z]\.\s",
                "expected": True,
                "severity": "warn",
            },
            {
                "name": "Pas de numérotation entre crochets",
                "regex": r"^\s*\[\d+\]",
                "expected": False,
                "severity": "error",
            },
        ],
    },
    "BSPF": {
        "label": "BSPF (Bull. Soc. préhist. fr.)",
        "rules": [
            {
                "name": "Année entre parenthèses suivie d'un tiret (–)",
                "regex": r"\(\d{4}[a-z]?\)\s*[–\-]",
                "expected": True,
                "severity": "error",
            },
            {
                "name": "Auteur en majuscules ou petites capitales",
                "regex": r"^[A-ZÀ-ÖØ-Þ][A-ZÀ-ÖØ-Þ\s\-'\.]{2,}",
                "expected": True,
                "severity": "warn",
            },
            {
                "name": "Pas d'année en gras isolée après l'auteur (spécifique à Gallia)",
                "regex": r"^[A-Za-zÀ-ÿ\s\-']+\s\d{4}\s*[–\-]",
                "expected": False,
                "severity": "warn",
            },
        ],
    },
    "CHICAGO_AUTHOR_DATE": {
        "label": "Chicago (author-date)",
        "rules": [
            {
                "name": "Année sans parenthèses après l'auteur",
                "regex": r"^[A-Z][a-zà-öø-ÿ]+,\s.*\d{4}\.",
                "expected": True,
                "severity": "error",
            },
        ],
    },
    "CHICAGO_NOTES": {
        "label": "Chicago (notes-bibliography)",
        "rules": [
            {
                "name": "Mention d'édition (Éd., Press, University Press)",
                "regex": r"(Éd\.|Press|Ed\.|Publisher|University)",
                "expected": True,
                "severity": "warn",
            },
        ],
    },
    "GALLIA_PREHISTOIRE": {
        "label": "Gallia Préhistoire",
        "rules": [
            {
                "name": "Année sans parenthèses suivie d'un tiret (–)",
                "regex": r"^[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÿ\s\-'\.]+\s\d{4}\s*[–\-]",
                "expected": True,
                "severity": "error",
            },
            {
                "name": "Année sans parenthèses (pas de (2020))",
                "regex": r"\(\d{4}[a-z]?\)",
                "expected": False,
                "severity": "warn",
            },
            {
                "name": "Format 'Auteur Année – Titre'",
                "regex": r"^[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÿ\s\-'\.]+\s\d{4}\s*[–\-]\s*.+",
                "expected": True,
                "severity": "warn",
            },
        ],
    },
    "HARVARD": {
        "label": "Harvard",
        "rules": [
            {
                "name": "Année entre parenthèses",
                "regex": r"\(\d{4}[a-z]?\)",
                "expected": True,
                "severity": "error",
            },
        ],
    },
    "IEEE": {
        "label": "IEEE",
        "rules": [
            {
                "name": "Numérotation entre crochets en début de référence",
                "regex": r"^\s*\[\d+\]",
                "expected": True,
                "severity": "error",
            },
            {
                "name": "Pas d'année entre parenthèses",
                "regex": r"\(\d{4}\)",
                "expected": False,
                "severity": "warn",
            },
        ],
    },
    "ISO690": {
        "label": "ISO 690",
        "rules": [
            {
                "name": "Auteur en majuscules en début",
                "regex": r"^[A-ZÀ-ÖØ-Þ][A-ZÀ-ÖØ-Þ\s\-]+",
                "expected": True,
                "severity": "warn",
            },
        ],
    },
    "MLA": {
        "label": "MLA 9th edition",
        "rules": [
            {
                "name": "Titre entre guillemets",
                "regex": r'"[^"]{5,}"',
                "expected": True,
                "severity": "warn",
            },
        ],
    },
    "NATURE": {
        "label": "Nature",
        "rules": [
            {
                "name": "Numérotation en début de référence",
                "regex": r"^\s*\d+\.",
                "expected": True,
                "severity": "error",
            },
            {
                "name": "Pas d'initiale après le nom en début",
                "regex": r"^[A-Z][a-z]+\s[A-Z]\.",
                "expected": False,
                "severity": "warn",
            },
        ],
    },
    "VANCOUVER": {
        "label": "Vancouver",
        "rules": [
            {
                "name": "Numérotation en début de référence",
                "regex": r"^\s*\d+\.",
                "expected": True,
                "severity": "error",
            },
        ],
    },
}


def check_style_conformity(bibliography, style_key):
    """
    Vérifie la conformité des références à un style donné.
    Retourne une liste de problèmes : liste de dict avec entry, rule_name, severity.
    """
    style = STYLE_RULES.get(style_key)
    if not style:
        return []
    
    problems = []
    rules = style["rules"]
    
    for entry in bibliography:
        text = entry["text"]
        for rule in rules:
            matches = bool(re.search(rule["regex"], text, re.MULTILINE))
            expected = rule["expected"]
            
            # Si le résultat ne correspond pas à ce qui est attendu
            if matches != expected:
                problems.append({
                    "entry": entry,
                    "rule_name": rule["name"],
                    "expected": expected,
                    "severity": rule["severity"],
                })
    
    return problems

# -------------------- dépendances --------------------

def check_dependencies():
    missing = []
    try:
        import docx  # noqa
    except ImportError:
        missing.append("python-docx")
    try:
        import odf  # noqa
    except ImportError:
        missing.append("odfpy")
    try:
        import pypdf  # noqa
    except ImportError:
        missing.append("pypdf")
    return missing


def install_dependencies(lang="fr"):
    missing = check_dependencies()
    if not missing:
        return True

    cmd = [sys.executable, "-m", "pip", "install", *missing]
    modules_text = "\n".join("• " + x for x in missing)
    
    answer = messagebox.askyesno(
        tr(lang, "install_title"),
        tr(lang, "install_msg", modules=modules_text)
    )
    if not answer:
        return False

    try:
        subprocess.check_call(cmd)
        return True
    except Exception as e:
        messagebox.showerror(
            tr(lang, "install_error_title"),
            tr(lang, "install_error_msg",
               cmd=' '.join(cmd),
               error=str(e))
        )
        return False


# -------------------- lecture fichiers --------------------

def read_txt(path):
    """
    Lit un fichier .txt ou .md.
    Pour .md, nettoie la syntaxe Markdown (gras, italique, liens, etc.).
    Retourne (texte, notes). Pour ces formats, pas de notes séparées.
    """
    try:
        text = Path(path).read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        text = Path(path).read_text(encoding="cp1252")
    
    # Nettoyage Markdown si c'est un .md
    if Path(path).suffix.lower() == ".md":
        # Blocs de code ```...``` → supprimer le contenu (souvent du code, pas utile)
        # (mais conserver le reste, donc on remplace par rien)
        text = re.sub(r'```.*?```', '', text, flags=re.DOTALL)
        
        # Images ![alt](url) → alt (fait AVANT les liens, car syntaxe proche)
        text = re.sub(r'!\[([^\]]*)\]\([^)]+\)', r'\1', text)
        
        # Liens [texte](url) → texte
        text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
        
        # Références de liens [texte][ref] → texte
        text = re.sub(r'\[([^\]]+)\]\[[^\]]*\]', r'\1', text)
        
        # Codes inline `code` → code
        text = re.sub(r'`([^`]+)`', r'\1', text)
        
        # Gras + italique ***texte*** → texte (fait AVANT ** et *)
        text = re.sub(r'\*\*\*(.+?)\*\*\*', r'\1', text)
        
        # Gras **texte** ou __texte__ → texte
        text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
        text = re.sub(r'__(.+?)__', r'\1', text)
        
        # Italique *texte* ou _texte_ → texte
        # Attention : ne pas matcher les puces de liste "- item" ou "* item"
        # On ne remplace que si * est collé au texte des deux côtés
        text = re.sub(r'(?<!\s)\*(?!\s)(.+?)(?<!\s)\*(?!\w)', r'\1', text)
        text = re.sub(r'(?<!\w)_(.+?)_(?!\w)', r'\1', text) #supprime l'italique défini par _texte_ mais bug possible si nom de fichier avec _ comme : mon_fichier.txt. Si pb, supprimer la ligne
        
        # Barré ~~texte~~ → texte
        text = re.sub(r'~~(.+?)~~', r'\1', text)
        
        # Titres ATX : # Titre → Titre (on garde le texte du titre)
        text = re.sub(r'^#{1,6}\s+', '', text, flags=re.MULTILINE)
        
        # Titres Setext : "Titre\n=====" ou "Titre\n-----"
        # On laisse tel quel car la détection de section gère les = et -
        
        # Listes : "- item" ou "* item" ou "+ item" ou "1. item"
        # On enlève les puces pour ne garder que le texte
        text = re.sub(r'^\s*[-*+]\s+', '', text, flags=re.MULTILINE)
        text = re.sub(r'^\s*\d+\.\s+', '', text, flags=re.MULTILINE)
        
        # Citations (> citation) → citation
        text = re.sub(r'^\s*>\s?', '', text, flags=re.MULTILINE)
        
        # Règles horizontales (---, ***, ___) → supprimer la ligne
        text = re.sub(r'^\s*[-*_]{3,}\s*$', '', text, flags=re.MULTILINE)
        
        # Tableaux Markdown : | col1 | col2 | → col1  col2
        text = re.sub(r'^\s*\|(.+)\|\s*$', lambda m: m.group(1).replace('|', ' '), text, flags=re.MULTILINE)
        # Lignes de séparation de tableau |---|---| → supprimer
        text = re.sub(r'^\s*\|?[\s\-:|]+\|?\s*$', '', text, flags=re.MULTILINE)
        
        # Normaliser les espaces multiples créés par le nettoyage
        text = re.sub(r'[ \t]+', ' ', text)
        # Normaliser les lignes vides multiples
        text = re.sub(r'\n{3,}', '\n\n', text)
    
    return text, ""


def read_docx(path):
    """
    Lit un fichier .docx : paragraphes + tableaux + notes de bas de page et de fin.
    Retourne (texte_principal, notes_bas_de_page).
    """
    import zipfile
    from docx import Document
    from xml.etree import ElementTree as ET
    
    # 1. Texte principal
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    parts.append(cell.text)
    
    # 2. DÉFINIR main_text (c'était la ligne manquante !)
    main_text = "\n".join(parts)
    
    # 3. Notes de bas de page et de fin
    notes = []
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    w_ns = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    
    try:
        with zipfile.ZipFile(path, 'r') as z:
            for xml_name in ('word/footnotes.xml', 'word/endnotes.xml'):
                if xml_name not in z.namelist():
                    continue
                with z.open(xml_name) as f:
                    root = ET.parse(f).getroot()
                    note_tag = 'footnote' if 'footnotes' in xml_name else 'endnote'
                    for note in root.findall(f'w:{note_tag}', ns):
                        note_id = note.get(w_ns + 'id')
                        try:
                            if note_id is None or int(note_id) < 1:
                                continue
                        except (ValueError, TypeError):
                            pass
                        texts = [t.text for t in note.findall('.//w:t', ns) if t.text]
                        note_text = ''.join(texts).strip()
                        if note_text:
                            notes.append(note_text)
    except Exception as e:
        print(f"[WARN] Lecture des notes DOCX impossible : {e}")
    
    # 4. Retourner le tuple
    return main_text, "\n".join(notes)

def read_odt(path):
    """
    Lit un fichier .odt : paragraphes + titres + notes de bas de page.
    Conserve l'ordre réel des éléments du document.
    Retourne (texte_principal, notes_bas_de_page).
    """
    from odf.opendocument import load
    from odf import text, teletype

    doc = load(path)
    parts = []

    def extract_blocks(node):
        for child in getattr(node, "childNodes", []):

            # Récupérer le nom de l'élément sans supposer
            # que tous les objets possèdent un attribut qname
            tag = getattr(child, "tagName", None)

            if tag in ("text:p", "text:h"):
                s = teletype.extractText(child)
                if s.strip():
                    parts.append(s)

            # Ne pas intégrer les notes au texte principal
            elif tag == "text:note":
                continue

            else:
                extract_blocks(child)

    extract_blocks(doc.text)

    main_text = "\n".join(parts)

    # Notes de bas de page
    notes = []
    try:
        for note in doc.getElementsByType(text.Note):
            s = teletype.extractText(note)
            if s.strip():
                notes.append(s)
    except Exception as e:
        print(f"[WARN] Lecture des notes ODT impossible : {e}")

    return main_text, "\n".join(notes)

def read_pdf(path):
    """
    Extrait le texte d'un fichier PDF.
    """
    from pypdf import PdfReader
    
    reader = PdfReader(path)
    parts = []
    
    for page_num, page in enumerate(reader.pages, 1):
        try:
            text = page.extract_text()
            if text and text.strip():
                parts.append(text)
        except Exception as e:
            print(tr(_current_lang, "pdf_page_error", page=page_num, error=str(e)))
            continue
    
    full_text = "\n".join(parts)
    
    if len(full_text) < 100 * len(reader.pages):
        print(tr(_current_lang, "pdf_scan_warning", path=path))
    
    # Nettoyer les artefacts d'extraction PDF
    # 1. Supprimer les lignes de caractères parasites (suites de ¡¢£¤¥¦§...)
    lines = full_text.split('\n')
    cleaned_lines = []
    
    # Pattern de caractères parasites courants dans les PDF
    noise_pattern = re.compile(r'^[\s¡¢£¤¥¦§¨©ª«¬®¯°±²³´µ¶·¸¹º»¼½¾¿ÀÁÂÃÄÅÆÇÈÉÊËÌÍÎÏÐÑÒÓÔÕÖ×ØÙÚÛÜÝÞßàáâãäåæçèéêëìíîïðñòóôõö÷øùúûüýþÿ]+$')
    
    for line in lines:
        stripped = line.strip()
        # Ignorer les lignes qui ne contiennent que des caractères parasites
        if stripped and noise_pattern.match(stripped):
            continue
        # Ignorer les lignes de numéros de page seuls
        if re.match(r'^\d+$', stripped):
            continue
        # Ignorer les lignes "Page | N" ou "===== Page N ====="
        if re.match(r'^[=\s]*Page\s*\|?\s*\d+[=\s]*$', stripped, re.IGNORECASE):
            continue
        if re.match(r'^=+\s*Page\s+\d+\s*=+$', stripped):
            continue
        cleaned_lines.append(line)
    
    full_text = '\n'.join(cleaned_lines)
    
    # Reconstituer les paragraphes coupés par les sauts de ligne
    lines = full_text.split("\n")
    merged = []
    buffer = ""
    
    for line in lines:
        line = line.strip()
        if not line:
            if buffer:
                merged.append(buffer)
                buffer = ""
            continue
        
        if buffer:
            buffer += " " + line
        else:
            buffer = line

        # Ne pas couper après une initiale d'auteur (ex. Bernard, L.)
        # mais conserver la fin des autres lignes de paragraphe.
        is_author_initial = bool(
            re.search(r'\b[A-ZÀ-ÖØ-Þ]\.$', line)
        )

        if line.endswith(('.', '!', '?', ':', ';')) and not is_author_initial:
            merged.append(buffer)
            buffer = ""

    if buffer:
        merged.append(buffer)

    return "\n".join(merged), ""

def read_file(path):
    ext = Path(path).suffix.lower()
    if ext in (".txt", ".md"):
        return read_txt(path)
    if ext == ".docx":
        return read_docx(path)
    if ext == ".odt":
        return read_odt(path)
    if ext == ".pdf":
        return read_pdf(path)
    raise ValueError(f"Format non pris en charge / Unsupported format : {ext}")


# -------------------- détection de la section bibliographie --------------------

DEFAULT_SECTION_TITLES = [
    # Français
    "Bibliographie",
    "Références",
    "Références bibliographiques",
    "Ouvrages cités",
    "Sources",
    "Bibliographie générale",
    # Anglais
    "Bibliography",
    "References",
    "Works Cited",
    "Literature Cited",
    "Reference List",
    # Allemand
    "Literaturverzeichnis",
    "Literatur",
    "Quellen",
    # Espagnol
    "Bibliografía",
    "Referencias",
    # Italien
    "Bibliografia",
    "Riferimenti",
]


def find_bibliography_section(text, section_titles=None):
    """
    Trouve la section bibliographie dans un texte et la sépare du reste.
    Gère :
    - titres markdown (#, ##)
    - numérotation
    - table des matières à ignorer
    - titre suivi directement de la première référence
    """
    if section_titles is None:
        section_titles = DEFAULT_SECTION_TITLES
    
    escaped_titles = [re.escape(t) for t in section_titles]
    titles_pattern = '|'.join(escaped_titles)
    
    lines = text.split('\n')
    bib_start = None
    bib_line_content = None  # Pour stocker la partie après le titre sur la même ligne
    
    # Pattern pour détecter les entrées de table des matières (à ignorer)
    # Caractéristiques : présence de points de conduite (....) ou de plusieurs tabulations
    toc_pattern = re.compile(
        r'\.{3,}|'  # 3+ points consécutifs
        r'(?:\t.*){2,}|'  # 2+ tabulations
        r'^\s*(?:Table des matières|Sommaire|Table of Contents|Contents)\s*$',
        re.IGNORECASE
    )
    
    # Pattern pour détecter le titre (strict ou avec texte après)
    # Le titre peut être suivi de rien, ou du début d'une référence
    title_pattern = re.compile(
        r'^\s*[#*=\-]*\s*'
        r'(?:(?:\d+|[IVX]+)[\.\)]?\s*)?'
        r'(?:' + titles_pattern + r')'
        r'(?:\s*[#*=\-]*\s*|\s+(?P<rest>\S.*))?$',
        re.IGNORECASE
    )
    
    # Étape 1 : trouver le dernier "Bibliographie" qui n'est pas dans la table des matières
    candidates = []
    
    for i, line in enumerate(lines):
        stripped = line.strip()
        if not stripped:
            continue
        
        # Ignorer les lignes de table des matières
        if toc_pattern.search(stripped):
            continue
        
        # Chercher le titre dans la ligne
        match = title_pattern.match(stripped)
        if match:
            rest = match.group('rest') if 'rest' in match.groupdict() else None
            candidates.append({
                'line_num': i,
                'line': line,
                'rest': rest,
            })
    
    if not candidates:
        return text, ""
    
    # Choisir le candidat : on préfère celui dont le titre est SEUL sur sa ligne
    # (plus fiable), sinon on prend le dernier (le plus probable)
    # Mais on évite aussi ceux qui ont du texte après s'il y a d'autres candidats purs
    
    pure_candidates = [c for c in candidates if not c['rest']]
    
    if pure_candidates:
        # Prendre le premier candidat pur (le plus probable)
        chosen = pure_candidates[0]
    else:
        # Prendre le dernier (souvent le vrai titre en fin de document)
        chosen = candidates[-1]
    
    bib_start = chosen['line_num']
    bib_line_content = chosen['rest']
      
    # Le texte principal est avant la section bibliographie
    main_text = '\n'.join(lines[:bib_start])
    
    # La bibliographie commence par ce qui suit le titre sur la même ligne
    # (s'il y a du texte), puis par les lignes suivantes
    bib_parts = []
    if bib_line_content:
        bib_parts.append(bib_line_content)
    bib_parts.extend(lines[bib_start + 1:])
    bib_text = '\n'.join(bib_parts)
    
    return main_text, bib_text


def extract_bibliography_from_single_file(text, section_titles=None, lang="fr"):
    """
    Extrait la bibliographie d'un fichier unique.
    """
    main_text, bib_text = find_bibliography_section(text, section_titles)
    
    if not bib_text:
        raise ValueError(tr(lang, "error_bib_section_msg"))
    
    return main_text, bib_text


# -------------------- normalisation --------------------

def norm(s):
    s = s.lower()
    s = s.replace("’", "'").replace("–", "-").replace("—", "-")
    s = re.sub(r"[.,;:()\[\]{}]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def strip_diacritics(s):
    import unicodedata
    return "".join(
        c for c in unicodedata.normalize("NFD", s)
        if unicodedata.category(c) != "Mn"
    )


def clean_author_name(name):
    """Nettoyage agressif d'un nom d'auteur."""
    if not name:
        return ""
    
    # Sécurité : si c'est une liste, prendre le premier élément
    if isinstance(name, list):
        name = name[0] if name else ""
    if not isinstance(name, str):
        name = str(name)
    
    cleaned = name.strip()
    
    cleaned = re.sub(r'\s+et\s+al\.?\s*$', '', cleaned, flags=re.I)
    cleaned = re.sub(r',\s+et\s+al\.?\s*$', '', cleaned, flags=re.I)
    
    # Supprimer les crochets ET les parenthèses contenant dir./éd.
    cleaned = re.sub(r'\s*\([^)]*(?:dir|éd)[^)]*\)\s*', ' ', cleaned, flags=re.I)
    cleaned = re.sub(r'\s*\[[^\]]*(?:dir|éd)[^\]]*\]\s*', ' ', cleaned, flags=re.I)
    # Supprimer aussi les crochets vides ou quelconques
    cleaned = re.sub(r'\s*\[[^\]]*\]\s*', ' ', cleaned)
    # Supprimer les parenthèses vides restantes
    cleaned = re.sub(r'\s*\([^)]*\)\s*', ' ', cleaned)
    
    cleaned = re.sub(r'\s+dir\.?\s*', ' ', cleaned, flags=re.I)
    cleaned = re.sub(r'\s+éd\.?\s*', ' ', cleaned, flags=re.I)
    cleaned = re.sub(r'\s+\.\s*', ' ', cleaned)
    
    if ',' in cleaned:
        cleaned = cleaned.split(',')[0].strip()
    
    cleaned = re.sub(r'\s+[A-Z]\.?-?[A-Z]?\.?\s*$', '', cleaned)
    cleaned = re.sub(r',\s*[A-Z]\.?-?[A-Z]?\.?\s*$', '', cleaned)
    cleaned = re.sub(r'\s+[A-Z]\.?\s+', ' ', cleaned)
    cleaned = re.sub(r'[,.;:]', ' ', cleaned)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()
    
    return cleaned


def get_surname(name):
    """Extrait le nom de famille en conservant ses particules."""

    if not name:
        return ""

    cleaned = clean_author_name(name)
    words = cleaned.split()

    if not words:
        return ""

    particles = {
        'le', 'la', 'les', 'du', 'des',
        'van', 'von', 'der', 'den', 'di',
        'da', 'i', 'y', 'e', 'und'
    }

    start = len(words) - 1

    while start > 0 and words[start - 1].lower() in particles:
        start -= 1

    return " ".join(words[start:])


def surname_variants(author):
    """Produit des variantes contrôlées d'un nom d'auteur."""
    if not author:
        return set()

    clean = clean_author_name(author)
    surname = get_surname(author)

    particles = {
        'de', 'du', 'des', 'le', 'la', 'les',
        'van', 'von', 'der', 'den', 'di',
        'da', 'i', 'y', 'e', 'und'
    }

    variants = set()

    # Travailler sur le nom complet et le patronyme extrait
    for name in (clean, surname):

        name_norm = norm(name)

        if not name_norm:
            continue

        variants.add(name_norm)

        # Variantes tiret / espace
        variants.add(name_norm.replace("-", " "))
        variants.add(name_norm.replace(" ", "-"))

        # Variante sans les particules intermédiaires.
        # On conserve toujours la première particule éventuelle.
        words = name_norm.split()

        if len(words) > 1:
            first_is_particle = words[0] in particles

            if first_is_particle:
                reduced = [
                    words[0]
                ] + [
                    word for word in words[1:]
                    if word not in particles
                ]
            else:
                reduced = [
                    word for word in words
                    if word not in particles
                ]

            reduced_name = " ".join(reduced)

            if reduced_name:
                variants.add(reduced_name)

    # Variantes sans accents
    variants |= {
        strip_diacritics(v)
        for v in list(variants)
    }

    return {v for v in variants if v}


# Patterns pour les citations
YEAR = r"(?:18|19|20)\d{2}[a-z]?"

PARTICLES = r"(?:de|du|des|van|von|der|den|la|le|del|di|da|i|y|e|und)"

AUTHOR_SIMPLE = (
    r"(?:(?i:" + PARTICLES + r")\s+){0,3}"
    r"[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ'’\-]+"
    r"(?:\s+(?i:" + PARTICLES + r"))?"
    r"(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ'’\-]+){0,2}"
)

AUTHOR = AUTHOR_SIMPLE + r"(?:\s+[A-Z]\.?)?"

AUTHOR_CITATION = (
    AUTHOR +
    r"(?:\s+(?:et|&|and)\s+" + AUTHOR + r"|"
    r"\s+et\s+al\.?)?"
)

CIT = re.compile(
    r"(?P<author>" + AUTHOR + r")\s*[, ]\s*(?P<year>" + YEAR + r")"
)
PAREN = re.compile(r"\(([^()\n]{2,400})\)")


# -------------------- citations --------------------

def split_citation_block(s):
    """
    Sépare les citations multiples dans un bloc entre parenthèses.
    Gère :
    - (Auteur1, 2020 ; Auteur2, 2021)
    - Auteur1, 2020 et Auteur2, 2021 (liaison "et" entre citations)
    - Auteur1 et Auteur2, 2020 (auteurs multiples d'une même référence)
    - Auteur1 2020, 2022 (même auteur, plusieurs années)
    """
    if not s:
        return []
    
    # Étape 1 : séparer par les points-virgules
    parts = re.split(r'\s*;\s*', s)
    result = []
    
    year_pattern = re.compile(YEAR)
    
    for part in parts:
        part = part.strip()
        if not part:
            continue
        
        # Étape 2 : séparer par " et " SEULEMENT si c'est une liaison entre citations
        # Condition : une année existe AVANT le "et" (nom déjà cité)
        sub_parts = []
        last_end = 0
        for m in re.finditer(r'\s+et\s+', part):
            before_et = part[last_end:m.start()]
            after_et = part[m.end():]
            
            # Séparer seulement si :
            # 1. Une année est déjà présente AVANT le "et"
            # 2. Après le "et", il y a un nom suivi d'une année ou "et al."
            if (re.search(YEAR, before_et) and
                re.match(
                    r'[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+\s*'
                    r'(?:et\s+al\.?|,?\s*' + YEAR + r')',
                    after_et
                )):
                sub_parts.append(part[last_end:m.start()])
                last_end = m.end()
        sub_parts.append(part[last_end:])
        
        if not sub_parts:
            sub_parts = [part]
        
        # Étape 3 : pour chaque sous-partie, traiter les années multiples
        for sub_part in sub_parts:
            sub_part = sub_part.strip()
            if not sub_part:
                continue
            
            author_match = re.match(
                r'^([A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+'
                r'(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+){0,2})',
                sub_part
            )
            if author_match:
                author = author_match.group(1).strip()
                years = year_pattern.findall(sub_part)
                if len(years) > 1:
                    for year in years:
                        year_clean = re.sub(r'[^0-9a-z]', '', year)
                        if year_clean:
                            result.append(f"{author}, {year_clean}")
                    continue
            
            result.append(sub_part)
    
    return [x for x in result if x]


def extract_authors_from_citation(text, parenthetical=False):
    """
    Extrait le premier auteur d'une citation.
    Gère les co-auteurs et les particules initiales.
    """
    text_clean = text.strip()

    # Dans les citations narratives, supprimer le "de"
    # lorsqu'il s'agit d'une préposition grammaticale.
    # Dans les citations parenthétiques, le conserver.
    if not parenthetical:
        text_clean = re.sub(
            r'^de\s+(?=[A-ZÀ-ÖØ-Þ])',
            '',
            text_clean,
            flags=re.I
        )

    # Supprimer les indications dir./éd.
    text_clean = re.sub(
        r'\s+(?:dir|éd)\.?\s*$',
        '',
        text_clean,
        flags=re.I
    )

    # Ne conserver que le premier auteur
    text_clean = re.split(
        r'\s+(?:et\s+al\.?|et|&|and)\s+',
        text_clean,
        maxsplit=1,
        flags=re.I
    )[0]

    # Ne pas conserver les éventuelles indications après une virgule
    text_clean = text_clean.split(',')[0].strip()

    match = re.match(AUTHOR_SIMPLE, text_clean)

    if match:
        return [match.group(0).strip()]

    return []

def extract_citations(text, is_notes=False):
    """
    Extrait les citations d'un texte.
    Si is_notes=True, on accepte aussi les citations SANS parenthèses
    (fréquent dans les notes de bas de page).
    """
    found = {}

    # === PASSE 1 : citations entre parenthèses ===
    for pm in PAREN.finditer(text):

        for part in split_citation_block(pm.group(1)):
            part_clean = re.sub(r'\b(?:dir|éd)\.?\s*[,.]?\s*', '', part, flags=re.I)
            part_clean = re.sub(r'[\[\(]\s*(?:dir|éd)\.?\s*[\]\)]', '', part_clean, flags=re.I)
            part_clean = re.sub(r'\[\s*\]', '', part_clean)
            
            part_clean = re.sub(
                r'([A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+'
                r'(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+){0,2})'
                r'\s+et\s+al\.?\s*[,.]?\s*(' + YEAR + r')',
                r'\1, \2',
                part_clean,
                flags=re.I
            )
            
            for cm in CIT.finditer(part_clean):
                # Éviter de détecter le second auteur d'une citation narrative
                # comme une référence indépendante.
                if re.search(
                    r'\b[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'’\-]+'
                    r'\s+(?:et|&|and)\s*$',
                    part_clean[:cm.start("author")],
                    re.I
                ):
                    continue

                author = cm.group("author").strip()
                year = cm.group("year").lower()
                
                authors = extract_authors_from_citation(
                    author,
                    parenthetical=True
                )

                if not authors:
                    continue
                
                auth = authors[0]
                author_clean = clean_author_name(auth)
                author_surname = get_surname(auth)
                
                key = (norm(author_clean), year)
                if key not in found:
                    found[key] = {
                        "author": author_clean,
                        "surname": author_surname,
                        "year": year,
                        "raw": cm.group(0),
                    }

    # === PASSE 2 : citations hors parenthèses (notes de bas de page) ===
    if is_notes:
        # Nettoyer "et al." dans tout le texte des notes
        # pour faciliter la détection
        text_clean = re.sub(
            r'([A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+'
            r'(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+){0,2})'
            r'\s+et\s+al\.?\s*[,.]?\s*(' + YEAR + r')',
            r'\1, \2',
            text,
            flags=re.I
        )
        
        # Chercher toutes les citations de type "Auteur, année" ou "Auteur année"
        for cm in CIT.finditer(text_clean):
            author = cm.group("author").strip()
            year = cm.group("year").lower()
            
            start = cm.start()
            end = cm.end()
            
            # Contexte avant et après
            context_before = text_clean[max(0, start-60):start]
            context_after = text_clean[end:end+10]
            
            # Indices que c'est bien une citation :
            # 1. Précédé d'un ':' (intro de liste)
            # 2. Précédé d'un ';' (citation précédente)
            # 3. Précédé de "voir", "cf.", "comp.", "notamment", "entre autres"
            # 4. Précédé de "et " (liaison avec la citation précédente)
            # 5. Suivi d'un ';' (autre citation après)
            # 6. Suivi d'un point final '.'
            is_citation_context = bool(
                re.search(r':\s*$', context_before) or
                re.search(r';\s*$', context_before) or
                re.search(r'\b(?:voir|cf\.|comp\.|notamment|entre autres|synthèse\s*:?)\s*$', 
                         context_before, re.I) or
                re.search(r'\bet\s+$', context_before) or
                re.match(r'\s*;', context_after) or
                re.match(r'\s*\.\s*$', context_after) or
                re.match(r'\s*\.\s', context_after)
            )
            
            if not is_citation_context:
                continue
            
            authors = extract_authors_from_citation(author)
            if not authors:
                continue
            
            auth = authors[0]
            author_clean = clean_author_name(auth)
            author_surname = get_surname(auth)
            
            key = (norm(author_clean), year)
            if key not in found:
                found[key] = {
                    "author": author_clean,
                    "surname": author_surname,
                    "year": year,
                    "raw": cm.group(0),
                }

    # === PASSE 3 : forme narrative Auteur (année) ===
    narrative = re.compile(
        r"(?P<author>" + AUTHOR_CITATION +
        r")\s*\(\s*(?P<year>" + YEAR + r")"
        r"(?:\s*[,;:]\s*[^)]*)?\)"
    )

    for cm in narrative.finditer(text):
        author_text = cm.group("author").strip()

        authors = extract_authors_from_citation(author_text)
        if not authors:
            continue

        author = authors[0]
        year = cm.group("year").lower()

        author_clean = clean_author_name(author)
        author_surname = get_surname(author)

        key = (norm(author_clean), year)

        if key not in found:
            found[key] = {
                "author": author_clean,
                "surname": author_surname,
                "year": year,
                "raw": cm.group(0),
                "display": re.sub(
                    r'^\s*de\s+(?=[A-ZÀ-ÖØ-Þ])',
                    '',
                    cm.group(0),
                    flags=re.I
                ),
            }

    return list(found.values())


# -------------------- bibliographie --------------------

def extract_author_from_ref(text):
    """
    Extrait le nom du PREMIER auteur d'une référence bibliographique.
    Retourne une CHAÎNE.
    """
    if not text:
        return None
    
    # Sécurité : si c'est une liste, prendre le premier élément
    if isinstance(text, list):
        text = text[0] if text else ""
    if not isinstance(text, str):
        text = str(text)
    
    text = text.strip()
    
    # Utiliser extract_all_authors_from_ref et prendre le premier
    authors = extract_all_authors_from_ref(text)
    if authors:
        return authors[0]
    
    return None


def extract_all_authors_from_ref(text):
    """
    Extrait tous les auteurs d'une référence bibliographique.
    Retourne une LISTE de chaînes.
    """
    if not text:
        return []
    
    if isinstance(text, list):
        text = text[0] if text else ""
    if not isinstance(text, str):
        text = str(text)
    
    text = text.strip()
    
    # Supprimer "et al." en fin
    text = re.sub(r'\s+et\s+al\.?\s*$', '', text, flags=re.I)
    text = re.sub(r',\s+et\s+al\.?\s*$', '', text, flags=re.I)
    text = re.sub(r'\s+&\s+[A-Za-zÀ-ÖØ-öø-ÿ\'\-]+\s*$', '', text)
    
    # Nettoyer les indications de rôle
    text_clean = re.sub(r'\s*\([^)]*(?:dir|éd)[^)]*\)\s*', ' ', text, flags=re.I)
    text_clean = re.sub(r'\s*\[[^\]]*(?:dir|éd)[^\]]*\]\s*', ' ', text_clean, flags=re.I)
    text_clean = re.sub(r'\s+(?:dir|éd)\.?\s*', ' ', text_clean, flags=re.I)
    text_clean = re.sub(r'\s*[\(\[][^\)\]]*[\)\]]\s*', ' ', text_clean)
    text_clean = re.sub(r'\s+\.\s*', ' ', text_clean)
    text_clean = re.sub(r'\s+', ' ', text_clean).strip()
    
    authors = []

    # Pattern pour capturer un nom complet,
    # y compris les particules initiales en minuscules.
    name_pattern = re.compile(
    r'^('
    r'(?:(?i:de|du|des|van|von|der|den|la|le|del|di|da|i|y|e|und)\s+){0,3}'
    r'[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+'
    r'(?:'
    r'(?:\s+(?i:de|du|des|van|von|der|den|la|le|del|di|da|i|y|e|und))?'
    r'(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]{2,})'
    r')*'
    r')'
)
    
    # Si plusieurs auteurs séparés par des virgules
    if ',' in text_clean:
        before_paren = re.split(r'[\(\[]', text_clean)[0].strip()
        parts = [p.strip() for p in before_paren.split(',') if p.strip()]
        
        for part in parts:
            match = name_pattern.match(part)
            if match:
                surname = match.group(1).strip()
                if surname and surname not in authors:
                    authors.append(surname)
    
    # Si on n'a qu'un seul auteur via les virgules, essayer avec "et" ou "&"
    if len(authors) <= 1:
        match = re.search(
            r'([A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+'
            r'(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]{2,})*)'
            r'(?:\s+et\s+|\s*&\s*)'
            r'([A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]+'
            r'(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ\'\-]{2,})*)',
            text_clean
        )
        if match:
            for name in [match.group(1), match.group(2)]:
                name = name.strip()
                if name and name not in authors:
                    authors.append(name)
    
    # Si toujours rien, extraire le premier nom trouvé
    if not authors:
        match = name_pattern.match(text_clean)
        if match:
            authors.append(match.group(1).strip())
    
    return authors

def extract_sort_author_names(author_text, fallback_author="", fallback_authors=None):
    """Extract author surnames in bibliography order, preserving compound names."""
    text = (author_text or "").strip()
    text = re.sub(r"^\s*(?:\[\d+\]|\d+[.)])\s*", "", text)
    text = re.sub(r"\s+et\s+al\.?\s*$", "", text, flags=re.I)
    text = re.sub(r"\s*\([^)]*(?:dir|éd)[^)]*\)\s*", " ", text, flags=re.I)
    text = re.sub(r"\s*\[[^\]]*(?:dir|éd)[^\]]*\]\s*", " ", text, flags=re.I)

    particle = r"(?:de|du|des|van|von|der|den|la|le|del|di|da|della|ten|ter)"
    word = r"[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ'’\-]+"
    surname = rf"(?:(?:{particle})\s+)*(?:{word})(?:\s+(?:(?:{particle})\s+)?{word})*"
    initials = r"(?:[A-Z](?:\.)?\s*){1,4}"
    pattern = re.compile(rf"(?P<name>{surname})\s*,\s*(?P<initials>{initials})")
    names = [m.group("name").strip() for m in pattern.finditer(text)]

    if len(names) < 2 and fallback_authors and len(fallback_authors) > len(names):
        names = list(fallback_authors)

    if not names and fallback_author:
        names = [fallback_author]

    return [
        re.sub(r"\s+", " ", str(name)).strip(" ,.;")
        for name in names if str(name).strip()
    ]


def bibliography_order_key(entry, rule="rule1"):
    """Build the stable sorting key for the selected bibliography rule."""
    names = entry.get("authors_for_sorting") or [entry.get("author", "")]
    names = [norm(strip_diacritics(str(n))) for n in names if str(n).strip()]
    if not names:
        names = [norm(strip_diacritics(entry.get("author", "")))]

    year_match = re.match(r"(\d{4})([a-z]?)", str(entry.get("year", "")).lower())
    year_key = (int(year_match.group(1)), year_match.group(2)) if year_match else (9999, "")

    if rule == "rule2":
        # Auteur seul d'abord, puis publications collectives par année,
        # sans tenir compte de l'identité des coauteurs.
        return (names[0], 0 if len(names) == 1 else 1, year_key)

    if rule == "rule3":
        # Auteur seul d'abord, puis coauteurs par ordre alphabétique,
        # et enfin année lorsque la liste des auteurs est identique.
        return (names[0], 0 if len(names) == 1 else 1, tuple(names[1:]), year_key)

    # Règle 1 : premier auteur, puis année.
    return (names[0], year_key)


def check_bibliography_order(entries, rule="rule1"):
    """Return entries whose current position differs from the expected position."""

    if rule not in ("rule1", "rule2", "rule3") or not entries:
        return []

    indexed = list(enumerate(entries))

    ordered = sorted(
        indexed,
        key=lambda item: bibliography_order_key(item[1], rule)
    )

    expected_positions = {
        original: expected + 1
        for expected, (original, _) in enumerate(ordered)
    }

    problems = []

    for original, entry in indexed:
        expected = expected_positions[original]
        current = original + 1

        if current != expected:
            problems.append({
                "entry": entry,
                "position": current,
                "expected_position": expected,
                "rule": rule
            })

    return problems

def bibliography_entries(text):
    chunks = [x.strip() for x in re.split(r"\n+", text) if x.strip()]
    entries = []

    for chunk in chunks:
        #Supprimer un éventuel reliquat du titre de bibliographie
        chunk = re.sub(
            r'^(?:(?:références\s+)?bibliographiques|'
            r'références|bibliographie|bibliography|references)\s+',
            '',
            chunk,
            flags=re.IGNORECASE
        )

        ym = re.search(r"\b(?P<year>" + YEAR + r")\b", chunk)
        if not ym:
            continue

        year = ym.group("year").lower()
        before = chunk[:ym.start()].strip()
        
        before = re.sub(r"^\s*(?:\[\d+\]|\d+[\.\)])\s*", "", before)
        
        # Nettoyer les indications de rôle (parenthèses ET crochets)
        before_clean = re.sub(r'\s*\([^)]*\)\s*', ' ', before)
        before_clean = re.sub(r'\s*\[[^\]]*\]\s*', ' ', before_clean)
        before_clean = re.sub(r'\s+(?:dir|éd)\.?\s*', ' ', before_clean, flags=re.I)
        before_clean = re.sub(r'\s+\.\s*', ' ', before_clean)
        before_clean = re.sub(r'\s+', ' ', before_clean).strip()
        
        # Extraire le premier auteur (pour la comparaison standard)
        author = extract_author_from_ref(before_clean)
        
        if not author:
            author = extract_author_from_ref(before)
        
        if not author:
            match = re.search(
                r"([A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ'\-]+"
                r"(?:\s+[A-ZÀ-ÖØ-Þ][A-Za-zÀ-ÖØ-öø-ÿ'\-]+)*"
                r"(?:\s+[A-Z]\.?)?)",
                before_clean
            )
            if match:
                author = match.group(1).strip()
            else:
                continue

        author_clean = clean_author_name(author)
        author_surname = get_surname(author)
        
        # Extraire tous les auteurs
        all_authors = extract_all_authors_from_ref(before_clean)

        authors_for_sorting = extract_sort_author_names(
            before_clean,
            fallback_author=author_clean,
            fallback_authors=all_authors
        )
        
        entries.append({
            "author": author_clean,
            "surname": author_surname,
            "author_raw": author,
            "all_authors": all_authors,  # Liste de tous les auteurs
            "authors_for_sorting": authors_for_sorting,
            "year": year,
            "text": chunk,
        })

    return entries


# -------------------- appariement --------------------

def year_distance(year1, year2):
    y1 = re.match(r"\d{4}", year1)
    y2 = re.match(r"\d{4}", year2)
    
    if not y1 or not y2:
        return 999
    
    try:
        return abs(int(y1.group(0)) - int(y2.group(0)))
    except ValueError:
        return 999


def exact_or_variant_match(citation, entry):

    if citation["year"] != entry["year"]:
        return False

    # 1. Comparaison avec le premier auteur
    cv = surname_variants(citation["author"])
    ev = surname_variants(entry["author"])

    if cv & ev:
        return True

    c_surname = norm(
        citation.get(
            "surname",
            get_surname(citation["author"])
        )
    )

    e_surname = norm(
        entry.get(
            "surname",
            get_surname(entry["author"])
        )
    )

    if c_surname and e_surname and c_surname == e_surname:
        return True

    # 2. Comparaison avec les autres auteurs de la référence
    for other_author in entry.get("all_authors", []):

        if other_author == entry["author"]:
            continue

        other_variants = surname_variants(other_author)

        if cv & other_variants:
            return True

        other_surname = norm(get_surname(other_author))

        if c_surname and c_surname == other_surname:
            return True

    # 3. Comparaison complémentaire sans accents
    c_clean = norm(clean_author_name(citation["author"]))
    e_clean = norm(clean_author_name(entry["author"]))

    if c_clean == e_clean:
        return True

    c_noacc = strip_diacritics(c_surname) if c_surname else ""
    e_noacc = strip_diacritics(e_surname) if e_surname else ""

    if c_noacc and e_noacc and c_noacc == e_noacc:
        return True

    return False

def author_spelling_differs(citation, entry):
    """
    Détecte les différences de graphie entre le nom cité
    et le nom du premier auteur dans la bibliographie.
    """

    a = norm(clean_author_name(citation["author"]))
    b = norm(clean_author_name(entry["author"]))

    if not a or not b or a == b:
        return []

    differences = []

    # Normalisation des différents types de tirets
    def normalize_hyphens(s):
        s = re.sub(r"[-‐‑‒–—]", " ", s)
        return re.sub(r"\s+", " ", s).strip()

    ah = normalize_hyphens(a)
    bh = normalize_hyphens(b)

    # 1. Différences d'accents
    if (
        a != b
        and strip_diacritics(a) == strip_diacritics(b)
    ):
        differences.append("accents")

    # 2. Différences entre tirets et espaces
    if (
        ah != bh
        and strip_diacritics(ah) == strip_diacritics(bh)
    ):
        differences.append("tirets / espaces")

    # 3. Différences de particules
    particles = {
        "de", "du", "des", "le", "la", "les",
        "van", "von", "der", "den", "di",
        "da", "i", "y", "e", "und"
    }

    def without_particles(s):
        words = normalize_hyphens(s).split()
        return " ".join(
            word for word in words
            if word.lower() not in particles
        )

    ap = strip_diacritics(without_particles(a))
    bp = strip_diacritics(without_particles(b))

    # Comparer les particules effectivement présentes
    def get_particles(s):
        return [
            word for word in s.split()
            if word in particles
        ]

    particles_a = get_particles(a)
    particles_b = get_particles(b)

    if ap and ap == bp and particles_a != particles_b:
        differences.append("particules")

    return differences

def find_close_matches(citation, bibliography, max_year_diff=2):
    close_matches = []
    
    for entry in bibliography:
        cv = surname_variants(citation["author"])
        ev = surname_variants(entry["author"])
        
        if not (cv & ev):
            c_surname = norm(citation.get("surname", get_surname(citation["author"])))
            e_surname = norm(entry.get("surname", get_surname(entry["author"])))
            if c_surname != e_surname:
                continue
        
        dist = year_distance(citation["year"], entry["year"])
        
        if 0 < dist <= max_year_diff:
            close_matches.append({
                "entry": entry,
                "year_diff": dist,
                "type": "année_proche"
            })
    
    return close_matches



def compare(citations, bibliography):
    matches_by_entry = [[] for _ in bibliography]
    missing = []
    close_matches_list = []

    for c in citations:
        found_indices = [
            i for i, e in enumerate(bibliography)
            if exact_or_variant_match(c, e)
        ]

        if found_indices:
            for i in found_indices:
                matches_by_entry[i].append(c)
        else:
            close = find_close_matches(c, bibliography)
            if close:
                close_matches_list.append((c, close))
            missing.append(c)

    # Regrouper les citations par référence bibliographique
    matches = [
        (matched_citations, [bibliography[i]])
        for i, matched_citations in enumerate(matches_by_entry)
        if matched_citations
    ]

    uncited = []
    for e in bibliography:
        if not any(exact_or_variant_match(c, e) for c in citations):
            uncited.append(e)

    groups = defaultdict(list)
    for e in bibliography:
        key = (norm(e["author"]), e["year"])
        groups[key].append(e)
    duplicates = [v for v in groups.values() if len(v) > 1]

    same_year = defaultdict(list)
    for e in bibliography:
        base_year = re.match(r"\d{4}", e["year"])
        if base_year:
            base_year = base_year.group(0)
            same_year[(norm(e["author"]), base_year)].append(e)

    ambiguous_years = [
        v for v in same_year.values()
        if len(v) > 1 and len({x["year"] for x in v}) > 1
    ]

    return {
        "citations": citations,
        "bibliography": bibliography,
        "matches": matches,
        "missing": missing,
        "close_matches": close_matches_list,
        "uncited": uncited,
        "duplicates": duplicates,
        "ambiguous_years": ambiguous_years,
    }



# -------------------- rapports --------------------

def write_html(result, path, source_info="", lang="fr"):
    esc = html.escape

    def rows_missing():
        if not result["missing"]:
            return f"<tr><td colspan='3'>{tr(lang, 'none')}</td></tr>"
        return "".join(
            f"<tr class='danger'><td>{esc(c['raw'])}</td><td>{esc(c['author'])}</td>"
            f"<td>{esc(c['year'])}</td></tr>"
            for c in result["missing"]
        )

    def rows_close():
        if not result["close_matches"]:
            return f"<tr><td colspan='4'>{tr(lang, 'no_suggestion')}</td></tr>"
        out = ""
        year_label = tr(lang, "years")
        for c, close_list in result["close_matches"]:
            suggestions = "; ".join([
                f"{e['entry']['author']} ({e['entry']['year']}) [diff: {e['year_diff']} {year_label}]"
                for e in close_list
            ])
            out += f"<tr class='warning'><td>{esc(c['raw'])}</td><td>{esc(c['author'])}</td><td>{esc(c['year'])}</td><td>{esc(suggestions)}</td></tr>"
        return out

    def rows_uncited():
        if not result["uncited"]:
            return f"<tr><td colspan='3'>{tr(lang, 'none')}</td></tr>"
        # Version avec troncature : utiliser {esc(e['text'][:200])}... au lieu de {esc(e['text'])}
        return "".join(
            f"<tr class='danger'><td>{esc(e['author'])}</td><td>{esc(e['year'])}</td>"
            f"<td>{esc(e['text'])}</td></tr>"
            for e in result["uncited"]
        )

    def rows_dup():
        out = ""
        for group in result["duplicates"]:
            for e in group:
                out += (
                    f"<tr class='warning'><td>{esc(e['author'])}</td>"
                    f"<td>{esc(e['year'])}</td><td>{esc(e['text'])}</td></tr>"       # ou pour troncature à 200 caractères : f"<td>{esc(e['text'][:200])}...</td></tr>"

                )
        return out or f"<tr><td colspan='3'>{tr(lang, 'none')}</td></tr>"


    def rows_amb():
        out = ""

        for group in result["ambiguous_years"]:

            # Identifier les références portant un suffixe (1968a, 1968b...)
            suffixed = [
                e for e in group
                if re.fullmatch(r"\d{4}[a-z]", e["year"], re.I)
            ]

            # Rechercher les citations sans suffixe correspondant à ce groupe
            if len(suffixed) >= 2:
                base_year = re.match(r"\d{4}", suffixed[0]["year"]).group(0)
                citations_without_suffix = []

                for c in result["citations"]:
                    if c["year"] != base_year:
                        continue

                    # Tester la correspondance d'auteur en neutralisant
                    # temporairement le suffixe de l'année.
                    for e in suffixed:
                        c_test = dict(c)
                        c_test["year"] = e["year"]

                        if exact_or_variant_match(c_test, e):
                            display = c.get("display", c["raw"])
                            if display not in citations_without_suffix:
                                citations_without_suffix.append(display)
                            break

                if citations_without_suffix:
                    citation_text = " ; ".join(citations_without_suffix)
                    reference_text = ", ".join(
                        f"{e['author']} ({e['year']})" for e in suffixed
                    )

                    if lang == "fr":
                        message = (
                            f"Citation sans suffixe détectée : "
                            f"« {citation_text} ». Elle ne permet pas de "
                            f"distinguer les références {reference_text}."
                        )
                    else:
                        message = (
                            f"Citation without suffix detected: "
                            f"“{citation_text}”. It does not distinguish "
                            f"between references {reference_text}."
                        )

                    out += (
                        f"<tr class='warning'>"
                        f"<td colspan='3'>{esc(message)}</td></tr>"
                    )

            # Afficher les références du groupe comme auparavant
            for e in group:
                out += (
                    f"<tr class='warning'><td>{esc(e['author'])}</td>"
                    f"<td>{esc(e['year'])}</td>"
                    f"<td>{esc(e['text'])}</td></tr>"
                )

        return out or f"<tr><td colspan='3'>{tr(lang, 'none')}</td></tr>"



    def rows_matches():
        out = ""

        for citations_group, found in result["matches"]:
            e = found[0]

            # Regrouper les formes de citation
            citation_displays = []
            authors = []
            years = []
            spelling_diffs = []

            for c in citations_group:
                display = c.get("display", c["raw"])
                if display not in citation_displays:
                    citation_displays.append(display)

                if c["author"] not in authors:
                    authors.append(c["author"])

                if c["year"] not in years:
                    years.append(c["year"])

                diffs = author_spelling_differs(c, e)
                for diff in diffs:
                    if diff not in spelling_diffs:
                        spelling_diffs.append(diff)

            citation_text = " ; ".join(citation_displays)
            author_text = " ; ".join(authors)
            year_text = " ; ".join(years)

            refs = f"{e['author']} ({e['year']})"

            if spelling_diffs:
                if lang == "fr":
                    status = "Variante : " + ", ".join(spelling_diffs)
                else:
                    translations = {
                        "accents": "accents",
                        "tirets / espaces": "hyphens / spaces",
                        "particules": "name particles"
                    }
                    status = "Variant: " + ", ".join(
                        translations[d] for d in spelling_diffs
                    )

                css_class = "warning"
                refs += f" — {status}"
            else:
                css_class = "success"

            out += (
                f"<tr class='{css_class}'>"
                f"<td>{esc(citation_text)}</td>"
                f"<td>{esc(author_text)}</td>"
                f"<td>{esc(year_text)}</td>"
                f"<td>{esc(refs)}</td>"
                f"</tr>"
            )

        return out or f"<tr><td colspan='4'>{tr(lang, 'no_match')}</td></tr>"


    def rows_order():
        problems = result.get("order_problems", [])

        if not problems:
            return f"<tr><td colspan='4'>{tr(lang, 'order_ok')}</td></tr>"

        out = ""

        for problem in problems:
            entry = problem["entry"]

            out += (
                "<tr class='warning'>"
                f"<td>{problem['position']}</td>"
                f"<td>{problem['expected_position']}</td>"
                f"<td>{esc(entry['author'])} ({esc(entry['year'])})</td>"
                f"<td>{esc(entry['text'])}</td></tr>"
            )

        return out

    def rows_style():
        if not result.get("style_problems"):
            return f"<tr><td colspan='3'>{tr(lang, 'none')}</td></tr>"
        out = ""
        for p in result["style_problems"]:
            severity = tr(lang, "severity_error") if p["severity"] == "error" else tr(lang, "severity_warn")
            row_class = "danger" if p["severity"] == "error" else "warning"
            out += (
                f"<tr class='{row_class}'>"
                f"<td>{esc(p['entry']['text'])}</td>"
                f"<td>{esc(p['rule_name'])}</td>"
                f"<td>{esc(severity)}</td>"
                f"</tr>"
            )
        return out

    n1 = len(result["citations"])
    n2 = len(result["bibliography"])
    n3 = len(result["missing"])
    n4 = len(result["uncited"])
    n5 = len(result["close_matches"])

    # Libellés
    sort_hint = "Cliquer pour trier" if lang == "fr" else "Click to sort"
    copy_label = "Copier la liste" if lang == "fr" else "Copy list"
    copied_label = "Copié !" if lang == "fr" else "Copied!"

    # Ref mal placées
    order_card_html = ""
    order_section_html = ""

    if result.get("order_rule"):

        order_count = len(result.get("order_problems", []))
        order_card_class = "good" if order_count == 0 else "warn"

        order_card_html = (
            f'<a href="#section-order" class="card-link"><div class="card {order_card_class}">'
            f'<div class="num">{order_count}</div>{tr(lang, "html_cards_order")}</div></a>'
        )

        order_section_html = (
            f'<h2 id="section-order"><span>{tr(lang, "html_order_title")} ({order_count})</span>'
            f'<a href="#top" class="back-link">↑</a></h2>'
            f'<p class="note">{tr(lang, "html_order_note")} — {esc(result.get("order_label", ""))}</p>'
            f'<table class="sortable"><thead><tr><th>{tr(lang, "order_position")}</th>'
            f'<th>{tr(lang, "order_expected")}</th><th>{tr(lang, "col_author")} / {tr(lang, "col_year")}</th>'
            f'<th>{tr(lang, "order_reference")}</th></tr></thead><tbody>{rows_order()}</tbody></table>'
        )

    content = f"""<!doctype html>
<html lang="{lang}">
<head>
<meta charset="utf-8">
<title>{tr(lang, 'html_title')}</title>
<style>
body{{font-family:Arial,sans-serif;margin:32px;color:#222;line-height:1.4}}
h1{{margin-bottom:4px}}
h2{{margin-top:34px;border-bottom:1px solid #bbb;padding-bottom:5px;display:flex;justify-content:space-between;align-items:center;gap:10px}}
h2 span{{flex:1}}
.cards{{display:flex;gap:10px;flex-wrap:wrap;margin:20px 0}}
.card{{border:1px solid #ddd;border-radius:8px;padding:14px 18px;min-width:135px}}
.num{{font-size:28px;font-weight:bold}}
.good{{background:#eef8ee}} .bad{{background:#fdecec}} .warn{{background:#fff6df}}
table{{border-collapse:collapse;width:100%;margin-top:10px}}
th,td{{border:1px solid #ddd;padding:7px;vertical-align:top;text-align:left}}
th{{background:#f1f1f1;cursor:pointer;user-select:none;position:relative;padding-right:24px}}
th:hover{{background:#e0e0e0}}
th::after{{content:'⇅';position:absolute;right:8px;top:50%;transform:translateY(-50%);color:#888;font-size:0.9em;opacity:0.5}}
th.sort-asc::after{{content:'▲';color:#222;opacity:1}}
th.sort-desc::after{{content:'▼';color:#222;opacity:1}}
.note{{color:#666;font-size:.9em}}
.success{{background:#e8f5e9}}
.warning{{background:#fff3e0}}
.danger{{background:#ffebee}}
.card-link{{text-decoration:none;color:inherit}}
.card-link:hover .card{{border-color:#1976d2;box-shadow:0 2px 8px rgba(25,118,210,0.2)}}
.card{{transition:all 0.15s ease;cursor:pointer;position:relative}}
.back-link{{font-size:12px;color:#1976d2;text-decoration:none;margin-left:10px;font-weight:normal}}
.back-link:hover{{text-decoration:underline}}
.copy-btn{{font-size:12px;padding:4px 10px;border:1px solid #bbb;border-radius:4px;background:#f9f9f9;cursor:pointer;font-weight:normal;color:#444;white-space:nowrap}}
.copy-btn:hover{{background:#e8e8e8}}
.copy-btn.copied{{background:#d4edda;border-color:#4caf50;color:#2e7d32}}
.report-footer{{margin-top:60px;padding-top:20px;border-top:1px solid #ddd;color:#888;font-size:12px;text-align:center;line-height:1.6}}
.report-footer .app-name{{color:#555;font-weight:bold}}
</style>
</head>
<body>
<a id="top"></a>
<h1>{tr(lang, 'html_h1')}</h1>
<p class="note">{esc(source_info)} — {len(result['matches'])} {tr(lang, 'html_matches_found')}</p>

<div class="cards">
<a href="#section-matches" class="card-link">
  <div class="card">
    <div class="num">{n1}</div>{tr(lang, 'html_cards_citations')}
  </div>
</a>
<a href="#section-matches" class="card-link">
  <div class="card">
    <div class="num">{n2}</div>{tr(lang, 'html_cards_bib')}
  </div>
</a>
<a href="#section-missing" class="card-link">
  <div class="card {'good' if n3==0 else 'bad'}">
    <div class="num">{n3}</div>{tr(lang, 'html_cards_missing')}
  </div>
</a>
<a href="#section-uncited" class="card-link">
  <div class="card {'good' if n4==0 else 'warn'}">
    <div class="num">{n4}</div>{tr(lang, 'html_cards_uncited')}
  </div>
</a>
<a href="#section-close" class="card-link">
  <div class="card {'good' if n5==0 else 'warn'}">
    <div class="num">{n5}</div>{tr(lang, 'html_cards_suggestions')}
  </div>
</a>
<a href="#section-style" class="card-link">
  <div class="card {'good' if len(result.get('style_problems', []))==0 else 'warn'}">
    <div class="num">{len(result.get('style_problems', []))}</div>{tr(lang, 'html_cards_style')}
  </div>
</a>
{order_card_html}
</div>

<h2 id="section-matches">
  <span>{tr(lang, 'html_matches_title')} ({len(result['matches'])})</span>
  <a href="#top" class="back-link">↑</a>
</h2>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_citation')}</th><th>{tr(lang, 'col_author_extracted')}</th><th>{tr(lang, 'col_year')}</th><th>{tr(lang, 'col_match')}</th></tr></thead>
<tbody>
{rows_matches()}</tbody></table>

<h2 id="section-missing">
  <span>{tr(lang, 'html_missing_title')}</span>
  <span>
    <button class="copy-btn" onclick="copyColumn(this, 0)">📋 {copy_label}</button>
    <a href="#top" class="back-link">↑</a>
  </span>
</h2>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_citation')}</th><th>{tr(lang, 'col_author')}</th><th>{tr(lang, 'col_year')}</th></tr></thead>
<tbody>
{rows_missing()}</tbody></table>

<h2 id="section-close">
  <span>{tr(lang, 'html_close_title')}</span>
  <span>
    <button class="copy-btn" onclick="copyColumn(this, 0)">📋 {copy_label}</button>
    <a href="#top" class="back-link">↑</a>
  </span>
</h2>
<p class="note">{tr(lang, 'html_close_note')}</p>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_citation')}</th><th>{tr(lang, 'col_author')}</th><th>{tr(lang, 'col_year')}</th><th>{tr(lang, 'col_suggestions')}</th></tr></thead>
<tbody>
{rows_close()}</tbody></table>

<h2 id="section-uncited">
  <span>{tr(lang, 'html_uncited_title')}</span>
  <span>
    <button class="copy-btn" onclick="copyColumn(this, 2)">📋 {copy_label}</button>
    <a href="#top" class="back-link">↑</a>
  </span>
</h2>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_author')}</th><th>{tr(lang, 'col_year')}</th><th>{tr(lang, 'col_reference')}</th></tr></thead>
<tbody>
{rows_uncited()}</tbody></table>

<h2 id="section-dup">
  <span>{tr(lang, 'html_dup_title')}</span>
  <span>
    <button class="copy-btn" onclick="copyColumn(this, 2)">📋 {copy_label}</button>
    <a href="#top" class="back-link">↑</a>
  </span>
</h2>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_author')}</th><th>{tr(lang, 'col_year')}</th><th>{tr(lang, 'col_reference')}</th></tr></thead>
<tbody>
{rows_dup()}</tbody></table>

<h2 id="section-amb">
  <span>{tr(lang, 'html_amb_title')}</span>
  <span>
    <button class="copy-btn" onclick="copyColumn(this, 2)">📋 {copy_label}</button>
    <a href="#top" class="back-link">↑</a>
  </span>
</h2>
<p class="note">{tr(lang, 'html_amb_note')}</p>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_author')}</th><th>{tr(lang, 'col_year')}</th><th>{tr(lang, 'col_reference')}</th></tr></thead>
<tbody>
{rows_amb()}</tbody></table>

<h2 id="section-style">
  <span>{tr(lang, 'html_style_title')}</span>
  <span>
    <button class="copy-btn" onclick="copyColumn(this, 0)">📋 {copy_label}</button>
    <a href="#top" class="back-link">↑</a>
  </span>
</h2>
<p class="note">{tr(lang, 'html_style_note')}</p>
<table class="sortable"><thead><tr><th>{tr(lang, 'col_reference_short')}</th><th>{tr(lang, 'col_rule')}</th><th>{tr(lang, 'col_severity')}</th></tr></thead>
<tbody>
{rows_style()}</tbody></table>

{order_section_html}

<script>
// Tri de tableau par clic sur les en-têtes
document.addEventListener('DOMContentLoaded', function() {{
    var sortHint = "{sort_hint}";
    
    document.querySelectorAll('table.sortable th').forEach(function(th) {{
        th.title = sortHint;
        th.addEventListener('click', function() {{
            var table = th.closest('table');
            var tbody = table.querySelector('tbody');
            if (!tbody) return;
            
            var headerRow = th.parentElement;
            var allHeaders = Array.from(headerRow.children);
            var colIndex = allHeaders.indexOf(th);
            
            var currentDir = th.classList.contains('sort-asc') ? 'asc' :
                             th.classList.contains('sort-desc') ? 'desc' : null;
            var newDir = currentDir === 'asc' ? 'desc' : 'asc';
            
            allHeaders.forEach(function(h) {{
                h.classList.remove('sort-asc', 'sort-desc');
            }});
            
            th.classList.add(newDir === 'asc' ? 'sort-asc' : 'sort-desc');
            
            var rows = Array.from(tbody.querySelectorAll('tr'));
            
            function getCellValue(row) {{
                var cell = row.children[colIndex];
                if (!cell) return '';
                return cell.textContent.trim();
            }}
            
            function compareValues(a, b) {{
                var va = getCellValue(a);
                var vb = getCellValue(b);
                
                var yearA = va.match(/^\\d{{4}}[a-z]?$/i);
                var yearB = vb.match(/^\\d{{4}}[a-z]?$/i);
                if (yearA && yearB) {{
                    return va.localeCompare(vb, undefined, {{numeric: true}});
                }}
                
                return va.localeCompare(vb, undefined, {{sensitivity: 'base', numeric: true}});
            }}
            
            rows.sort(function(a, b) {{
                var cmp = compareValues(a, b);
                return newDir === 'asc' ? cmp : -cmp;
            }});
            
            rows.forEach(function(row) {{
                tbody.appendChild(row);
            }});
        }});
    }});
}});

// Copie d'UNE colonne du tableau (format liste pour email)
function copyColumn(btn, colIndex) {{
    var h2 = btn.closest('h2');
    var table = h2.nextElementSibling;
    while (table && table.tagName !== 'TABLE') {{
        table = table.nextElementSibling;
    }}
    if (!table) return;
    
    var values = [];
    table.querySelectorAll('tbody tr').forEach(function(tr) {{
        var cell = tr.children[colIndex];
        if (cell) {{
            var txt = cell.textContent.trim().replace(/\\s+/g, ' ');
            if (txt) values.push(txt);
        }}
    }});
    
    var text = values.join('\\r\\n');
    
    function showCopied() {{
        var oldText = btn.textContent;
        btn.textContent = '✓ {copied_label}';
        btn.classList.add('copied');
        setTimeout(function() {{
            btn.textContent = oldText;
            btn.classList.remove('copied');
        }}, 1500);
    }}
    
    if (navigator.clipboard && navigator.clipboard.writeText) {{
        navigator.clipboard.writeText(text).then(showCopied).catch(function(err) {{
            fallbackCopy(text, showCopied);
        }});
    }} else {{
        fallbackCopy(text, showCopied);
    }}
}}

function fallbackCopy(text, onSuccess) {{
    var textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    try {{
        document.execCommand('copy');
        onSuccess();
    }} catch (e) {{
        alert('Impossible de copier. Sélectionnez le texte manuellement.');
    }}
    document.body.removeChild(textarea);
}}
</script>

<div class="report-footer">
  <div class="app-name">{tr(lang, 'report_footer_line1').format(
    version=APP_VERSION,
    update=APP_UPDATE
)}</div>
  <div>{tr(lang, 'report_footer_line2')}</div>
</div>

</body></html>"""

    Path(path).write_text(content, encoding="utf-8")


def write_csv(result, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["type", "auteur", "annee", "texte", "suggestion"])
        
        for citations_group, found in result["matches"]:
            e = found[0]

            # Regrouper les différentes formes de citation
            authors = "; ".join(dict.fromkeys(c["author"] for c in citations_group))
            years = "; ".join(dict.fromkeys(c["year"] for c in citations_group))
            texts = " ; ".join(
                dict.fromkeys(c["raw"] for c in citations_group)
            )

            refs = f"{e['author']} ({e['year']})"

            w.writerow([
                "correspondance",
                authors,
                years,
                texts,
                refs
            ])        
        for c in result["missing"]:
            w.writerow(["citation_absente", c["author"], c["year"], c["raw"], ""])
        
        for c, close_list in result["close_matches"]:
            suggestions = "; ".join([f"{e['entry']['author']} ({e['entry']['year']})" for e in close_list])
            w.writerow(["suggestion", c["author"], c["year"], c["raw"], suggestions])
        
        for e in result["uncited"]:
            w.writerow(["reference_non_citee", e["author"], e["year"], e["text"], ""])
        
        for group in result["duplicates"]:
            for e in group:
                w.writerow(["doublon_auteur_annee", e["author"], e["year"], e["text"], ""])
        
        for group in result["ambiguous_years"]:
            for e in group:
                w.writerow(["ambigu_auteur_annee", e["author"], e["year"], e["text"], ""])

        for problem in result.get("order_problems", []):

            e = problem["entry"]

            detail = (
                f"{problem['rule']} — position actuelle {problem['position']}, "
                f"position attendue {problem['expected_position']}"
            )

            w.writerow([
                "ordre_bibliographique",
                e["author"],
                e["year"],
                e["text"],
                detail
            ])


# -------------------- interface --------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.ui_scale = 1.2 if platform.system() == "Darwin" else 1.0
        self.lang = tk.StringVar(value="fr")
        self.mode = tk.StringVar(value="two_files")
        self.manuscript = tk.StringVar()
        self.bibliography = tk.StringVar()
        self.single_file = tk.StringVar()
        self.bib_section = tk.StringVar(value="Bibliographie")
        self.status = tk.StringVar()
        self.max_year_diff = tk.IntVar(value=2)
        self.style_choice = tk.StringVar(value="(aucune vérification)")
        self.order_choice = tk.StringVar(value="none")
        self._update_check_running = False
        
        set_lang("fr")
        self.title(tr("fr", "title"))
        self.geometry("860x760")
        self.minsize(760, 580)
        self.configure(bg="#F5F3ED")
        self.configure_styles()
        self.create_menu()

        try:
            self.iconbitmap(resource_path("icon_ref_checker.ico"))
        except Exception:
            pass
        
        self.main_container = tk.Frame(self, bg="#F5F3ED")
        self.main_container.pack(fill="both", expand=True)
        
        self.make_ui()

        # Vérification automatique des mises à jour après l'ouverture
        self.after(1500, lambda: self.check_for_updates(manual=False))
        
    def create_menu(self):
        """Crée la barre de menus dans la langue sélectionnée."""

        menu_bar = tk.Menu(self)

        if platform.system() == "Darwin":
            app_menu = tk.Menu(menu_bar, name="apple")
            menu_bar.add_cascade(
                label=tr(self.lang.get(), "title"),
                menu=app_menu
            )
            app_menu.add_command(
                label=tr(self.lang.get(), "about_menu"),
                command=self.show_about
            )
        else:
            menu_bar.add_command(
                label=tr(self.lang.get(), "about_menu"),
                command=self.show_about
            )

        self.config(menu=menu_bar)
    
    def show_about(self):
        """Affiche les informations sur le logiciel."""
        lang = self.lang.get()

        window = tk.Toplevel(self)
        window.title(tr(lang, "about_title"))
        window.resizable(False, False)
        window.transient(self)
        window.configure(bg="#F5F3ED")
        window.grab_set()

        # Palette graphique
        ivory = "#F5F3ED"
        forest = "#344D43"
        terracotta = "#B46B43"
        ink = "#26352E"
        muted = "#66736B"

        # Bandeau supérieur
        header = tk.Frame(window, bg=forest, padx=24, pady=20)
        header.pack(fill="x")

        emblem = tk.Label(
            header,
            text="RC",
            font=("Arial", 16, "bold"),
            fg="white",
            bg=terracotta,
            width=4,
            height=2
        )
        emblem.pack(pady=(0, 10))

        tk.Label(
            header,
            text="References Checker",
            font=("Arial", 17, "bold"),
            fg="white",
            bg=forest
        ).pack()

        tk.Label(
            header,
            text=f"Version {APP_VERSION} ({APP_UPDATE})",
            font=("Arial", round(9 * self.ui_scale)),
            fg="#E2DED3",
            bg=forest
        ).pack(pady=(5, 0))

        # Contenu
        body = tk.Frame(window, bg=ivory, padx=28, pady=22)
        body.pack(fill="both", expand=True)

        tk.Label(
            body,
            text=tr(lang, "about_description"),
            font=("Arial", round(10 * self.ui_scale)),
            fg=ink,
            bg=ivory,
            wraplength=340,
            justify="center"
        ).pack(pady=(0, 18))

        tk.Label(
            body,
            text=tr(lang, "author_credit"),
            font=("Arial", round(9 * self.ui_scale)),
            fg=muted,
            bg=ivory,
            justify="center"
        ).pack(pady=(0, 12))

        link = tk.Label(
            body,
            text="github.com/tomax31/references-checker",
            font=("Arial", round(9 * self.ui_scale), "underline"),
            fg=forest,
            bg=ivory,
            cursor="hand2"
        )
        link.pack(pady=(0, 20))

        link.bind(
            "<Button-1>",
            lambda event: webbrowser.open(
                "https://github.com/tomax31/references-checker"
            )
        )

        # Bouton de fermeture
        close_button = tk.Label(
            body,
            text=tr(lang, "about_close"),
            font=("Arial", round(9 * self.ui_scale), "bold"),
            fg="white",
            bg=forest,
            padx=22,
            pady=8,
            cursor="hand2"
        )
        close_button.pack()

        close_button.bind(
            "<Button-1>",
            lambda event: window.destroy()
        )

        close_button.bind(
            "<Enter>",
            lambda event: close_button.configure(bg=terracotta)
        )

        close_button.bind(
            "<Leave>",
            lambda event: close_button.configure(bg=forest)
        )

        window.update_idletasks()

        x = self.winfo_rootx() + (
            self.winfo_width() - window.winfo_width()
        ) // 2
        y = self.winfo_rooty() + (
            self.winfo_height() - window.winfo_height()
        ) // 2

        window.geometry(f"+{x}+{y}")


    def open_html_report(self, html_path):
        """Ouvre le rapport HTML dans le navigateur par défaut."""
        try:
            report_uri = Path(html_path).resolve().as_uri()
            if not webbrowser.open(report_uri):
                raise RuntimeError("No browser could be opened.")
        except Exception as error:
            messagebox.showerror(
                tr(self.lang.get(), "error_title"),
                tr(self.lang.get(), "open_report_error", error=str(error)),
                parent=self
            )

    def show_results(self, html_path, message):
        """Affiche un résumé soigné et l'accès direct au rapport HTML."""
        lang = self.lang.get()
        window = tk.Toplevel(self)
        window.title(tr(lang, "done_title"))
        window.transient(self)
        window.resizable(False, False)
        window.configure(bg="#F5F3ED")
        window.grab_set()

        # Palette sobre : vert forêt, ivoire et touche terracotta.
        forest = "#344D43"
        ivory = "#F5F3ED"
        terracotta = "#B46B43"
        ink = "#26352E"
        muted = "#66736B"

        # Bandeau supérieur avec pictogramme de validation dessiné,
        # indépendant des polices et des jeux d'icônes du système.
        header = tk.Frame(window, bg=forest, padx=22, pady=17)
        header.pack(fill="x")

        emblem = tk.Canvas(
            header, width=42, height=42, bg=forest,
            highlightthickness=0, bd=0
        )
        emblem.pack(side="left", padx=(0, 13))
        emblem.create_oval(2, 2, 40, 40, fill=terracotta, outline=terracotta)
        emblem.create_line(
            12, 22, 19, 29, 31, 14,
            fill="white", width=3, capstyle="round", joinstyle="round"
        )

        tk.Label(
            header,
            text=tr(lang, "done_title"),
            bg=forest, fg="white",
            font=("TkDefaultFont", 13, "bold")
        ).pack(side="left", anchor="center")

        # Corps clair et lisible.
        body = tk.Frame(window, bg=ivory, padx=27, pady=21)
        body.pack(fill="both", expand=True)

        summary_card = tk.Frame(
            body, bg="white", padx=20, pady=17,
            highlightthickness=1, highlightbackground="#E2DED3"
        )
        summary_card.pack(fill="x", pady=(0, 19))

        tk.Label(
            summary_card,
            text=message,
            justify="left",
            anchor="w",
            bg="white", fg=ink,
            font=("TkDefaultFont", 10),
            padx=0, pady=0
        ).pack(fill="x")

        actions = tk.Frame(body, bg=ivory)
        actions.pack(fill="x")

        report_button = tk.Button(
            actions,
            text="↗  " + tr(lang, "show_report"),
            command=lambda: self.open_html_report(html_path),
            bg=forest, fg="white",
            activebackground="#456557", activeforeground="white",
            relief="flat", bd=0, padx=16, pady=9,
            cursor="hand2", font=("TkDefaultFont", 10, "bold")
        )
        report_button.pack(side="left")

        close_button = tk.Button(
            actions,
            text=tr(lang, "about_close"),
            command=window.destroy,
            bg="#E8E4DA", fg=ink,
            activebackground="#DCD6C9", activeforeground=ink,
            relief="flat", bd=0, padx=17, pady=9,
            cursor="hand2", font=("TkDefaultFont", 10)
        )
        close_button.pack(side="right")

        window.bind("<Return>", lambda event: self.open_html_report(html_path))
        window.bind("<Escape>", lambda event: window.destroy())
        window.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - window.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - window.winfo_height()) // 2
        window.geometry(f"+{x}+{y}")

    def change_language(self):
        """Change la langue et reconstruit l'interface."""
        lang = self.lang.get()
        set_lang(lang)
        self.title(tr(lang, "title"))
        self.create_menu()
        
        # Adapter le titre par défaut de la section bibliographie
        current_section = self.bib_section.get().strip()
        if lang == "en" and current_section in ("Bibliographie", "Références"):
            self.bib_section.set("Bibliography")
        elif lang == "fr" and current_section in ("Bibliography", "References"):
            self.bib_section.set("Bibliographie")
        
        # Reconstruire l'interface
        for widget in self.main_container.winfo_children():
            widget.destroy()
        self.make_ui()
    
    def configure_styles(self):
        """Harmonise les widgets ttk avec la palette de l'application."""
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        ivory = "#F5F3ED"
        forest = "#344D43"
        ink = "#26352E"
        muted = "#66736B"
        border = "#E2DED3"
        
        import platform
        scale = self.ui_scale

        style.configure("App.TFrame", background=ivory)
        style.configure("Card.TFrame", background="white")
        style.configure(
            "App.TLabel", background=ivory, foreground=ink,
            font=("TkDefaultFont", round(9 * self.ui_scale))
        )
        style.configure(
            "Card.TLabel", background="white", foreground=ink,
            font=("TkDefaultFont", round(9 * self.ui_scale))
        )
        style.configure(
            "CardTitle.TLabel", background="white", foreground=forest,
            font=("TkDefaultFont", round(10 * self.ui_scale), "bold")
        )
        style.configure(
            "Muted.TLabel", background=ivory, foreground=muted,
            font=("TkDefaultFont", round(9 * self.ui_scale))
        )
        style.configure(
            "CardMuted.TLabel", background="white", foreground=muted,
            font=("TkDefaultFont", round(9 * self.ui_scale))
        )
        style.configure(
            "App.TRadiobutton", background="white", foreground=ink,
            font=("TkDefaultFont", round(9 * self.ui_scale)), padding=(3, 4)
        )
        style.map(
            "App.TRadiobutton",
            background=[("active", "white")],
            foreground=[("disabled", muted)]
        )
        style.configure(
            "App.TEntry", fieldbackground="white", foreground=ink,
            padding=4, bordercolor=border
        )
        style.configure(
            "App.TSpinbox", fieldbackground="white", foreground=ink,
            padding=3
        )
        style.configure(
            "App.TCombobox", fieldbackground="white", background="white",
            foreground=ink, padding=3, arrowcolor=forest
        )
        style.map(
            "App.TCombobox",
            fieldbackground=[("readonly", "white")],
            foreground=[("readonly", ink)]
        )
        style.configure(
            "Accent.TButton", background=forest, foreground="white",
            padding=(14, 6), font=("TkDefaultFont", round(9 * self.ui_scale), "bold"),
            borderwidth=0
        )
        style.map(
            "Accent.TButton",
            background=[("active", "#456557"), ("pressed", "#263B32")],
            foreground=[("disabled", "#D8DED9")]
        )
        style.configure(
            "Secondary.TButton", background="#E8E4DA", foreground=ink,
            padding=(8, 4), borderwidth=0
        )
        style.map(
            "Secondary.TButton",
            background=[("active", "#DCD6C9")]
        )

    def make_ui(self):
        lang = self.lang.get()
        ivory = "#F5F3ED"
        forest = "#344D43"
        terracotta = "#B46B43"
        ink = "#26352E"
        muted = "#66736B"
        border = "#E2DED3"

        # Bandeau d'identité, dans la continuité de la fenêtre de résultats.
        header = tk.Frame(self.main_container, bg=forest, padx=18, pady=10)
        header.pack(fill="x")

        emblem = tk.Canvas(
            header, width=36, height=36, bg=forest,
            highlightthickness=0, bd=0
        )
        emblem.pack(side="left", padx=(0, 10))
        emblem.create_oval(2, 2, 34, 34, fill=terracotta, outline=terracotta)
        emblem.create_text(
            18, 18, text="RC", fill="white",
            font=("TkDefaultFont", 10, "bold")
        )

        title_block = tk.Frame(header, bg=forest)
        title_block.pack(side="left", fill="x", expand=True)
        tk.Label(
            title_block, text=tr(lang, "app_title"),
            bg=forest, fg="white", anchor="w",
            font=("TkDefaultFont", 14, "bold")
        ).pack(anchor="w")
        tk.Label(
            title_block,
            text=tr(lang, "subtitle").format(version=APP_VERSION, update=APP_UPDATE),
            bg=forest, fg="#E2E9E4", anchor="w",
            font=("TkDefaultFont", round(9 * self.ui_scale))
        ).pack(anchor="w", pady=(3, 0))
        tk.Label(
            title_block, text=tr(lang, "formats_supported"),
            bg=forest, fg="#D1DCD4", anchor="w",
            font=("TkDefaultFont", 8, "italic")
        ).pack(anchor="w", pady=(1, 0))

        
        # Zone défilante sous le bandeau d'identité.
        scroll_area = tk.Frame(self.main_container, bg=ivory)
        scroll_area.pack(fill="both", expand=True)

        canvas = tk.Canvas(
            scroll_area, bg=ivory, highlightthickness=0, bd=0
        )

        scrollbar = ttk.Scrollbar(
            scroll_area, orient="vertical", command=canvas.yview
        )

        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)

        content = tk.Frame(canvas, bg=ivory, padx=16, pady=8)

        content_window = canvas.create_window(
            (0, 0), window=content, anchor="nw"
        )

        def update_scroll_region(event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

            content_height = content.winfo_reqheight()
            canvas_height = canvas.winfo_height()

            if content_height > canvas_height:
                scrollbar.pack(side="right", fill="y")
            else:
                scrollbar.pack_forget()
                canvas.yview_moveto(0)

        def resize_content(event):
            canvas.itemconfigure(content_window, width=event.width)

        content.bind("<Configure>", update_scroll_region)
        canvas.bind("<Configure>", resize_content)

        # Défilement à la molette.
        def scroll_with_mouse(event):
            if event.num == 4:
                canvas.yview_scroll(-1, "units")
            elif event.num == 5:
                canvas.yview_scroll(1, "units")
            elif event.delta:
                canvas.yview_scroll(int(-event.delta / 120), "units")

        canvas.bind_all("<MouseWheel>", scroll_with_mouse)
        canvas.bind_all("<Button-4>", scroll_with_mouse)
        canvas.bind_all("<Button-5>", scroll_with_mouse)


        def make_card(parent, heading, pady=(0, 10)):
            card = tk.Frame(
                parent, bg="white", padx=12, pady=4,
                highlightthickness=1, highlightbackground=border
            )
            card.pack(fill="x", pady=pady)
            tk.Label(
                card, text=heading, bg="white", fg=forest,
                font=("TkDefaultFont", 10, "bold"), anchor="w"
            ).pack(fill="x", pady=(0, 4))
            return card

        # Barre d'outils : langue et mise à jour.
        toolbar = tk.Frame(content, bg=ivory)
        toolbar.pack(fill="x", pady=(0, 3))
        ttk.Label(toolbar, text=tr(lang, "language"), style="App.TLabel").pack(
            side="left", padx=(2, 7)
        )
        ttk.Radiobutton(
            toolbar, text="Français", variable=self.lang, value="fr",
            command=self.change_language, style="App.TRadiobutton"
        ).pack(side="left", padx=3)
        ttk.Radiobutton(
            toolbar, text="English", variable=self.lang, value="en",
            command=self.change_language, style="App.TRadiobutton"
        ).pack(side="left", padx=3)
        ttk.Button(
            toolbar, text="↻ " + tr(lang, "check_updates"),
            command=lambda: self.check_for_updates(manual=True),
            style="Secondary.TButton"
        ).pack(side="right", padx=2)

        # Mode d'analyse.
        mode_card = make_card(content, tr(lang, "mode_frame"))
        ttk.Radiobutton(
            mode_card, text=tr(lang, "mode_two_files"),
            variable=self.mode, value="two_files",
            command=self.update_mode, style="App.TRadiobutton"
        ).pack(anchor="w", padx=4)
        ttk.Radiobutton(
            mode_card, text=tr(lang, "mode_one_file"),
            variable=self.mode, value="one_file",
            command=self.update_mode, style="App.TRadiobutton"
        ).pack(anchor="w", padx=4)

        # Fichiers à analyser.
        files_card = make_card(content, tr(lang, "manuscript")[:-1] + " / " + tr(lang, "bibliography").lower())
        self.files_frame = tk.Frame(files_card, bg="white")
        self.files_frame.pack(fill="x")
        self.two_files_frame = tk.Frame(self.files_frame, bg="white")
        self.one_file_frame = tk.Frame(self.files_frame, bg="white")

        self.file_row(self.two_files_frame, 0, tr(lang, "manuscript"), self.manuscript)
        self.file_row(self.two_files_frame, 1, tr(lang, "bibliography"), self.bibliography)

        # En mode un fichier, le document complet doit aussi être sélectionnable.
        self.file_row(self.one_file_frame, 0, tr(lang, "document"), self.single_file)
        ttk.Label(
            self.one_file_frame, text=tr(lang, "bib_section"),
            width=22, style="Card.TLabel"
        ).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(
            self.one_file_frame, textvariable=self.bib_section,
            width=30, style="App.TEntry"
        ).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Label(
            self.one_file_frame, text=tr(lang, "bib_section_hint"),
            style="CardMuted.TLabel", wraplength=650
        ).grid(row=2, column=1, sticky="w", pady=(0, 3))
        self.one_file_frame.columnconfigure(1, weight=1)

        # Paramètres complémentaires.
        options_card = make_card(content, tr(lang, "options_frame"))
        threshold_row = tk.Frame(options_card, bg="white")
        threshold_row.pack(fill="x", pady=(0, 4))
        ttk.Label(
            threshold_row, text=tr(lang, "year_threshold"),
            style="Card.TLabel"
        ).pack(side="left", padx=(0, 8))
        ttk.Spinbox(
            threshold_row, from_=1, to=5,
            textvariable=self.max_year_diff, width=5,
            style="App.TSpinbox"
        ).pack(side="left")
        ttk.Label(
            threshold_row, text=tr(lang, "years"), style="Card.TLabel"
        ).pack(side="left", padx=(6, 0))

        style_row = tk.Frame(options_card, bg="white")
        style_row.pack(fill="x", pady=(1, 3))
        ttk.Label(
            style_row, text=tr(lang, "style_frame"),
            style="Card.TLabel", width=27
        ).pack(side="left", padx=(0, 7))
        style_choices = [tr(lang, "style_none")] + [
            STYLE_RULES[k]["label"] for k in STYLE_RULES
        ]
        self.style_combo = ttk.Combobox(
            style_row, values=style_choices, state="readonly",
            width=39, style="App.TCombobox"
        )
        current = self.style_choice.get()
        if current in style_choices:
            self.style_combo.set(current)
        else:
            self.style_combo.current(0)
        self.style_combo.pack(side="left", fill="x", expand=True)
        self.style_combo.bind(
            "<<ComboboxSelected>>",
            lambda e: self.style_choice.set(self.style_combo.get())
        )

        order_row = tk.Frame(options_card, bg="white")
        order_row.pack(fill="x", pady=(3, 0))
        ttk.Label(
            order_row, text=tr(lang, "order_frame"),
            style="Card.TLabel", width=27
        ).pack(side="left", padx=(0, 7))
        order_values = [
            tr(lang, "order_none"), tr(lang, "order_rule1"),
            tr(lang, "order_rule2"), tr(lang, "order_rule3")
        ]
        self.order_combo = ttk.Combobox(
            order_row, values=order_values, state="readonly",
            width=52, style="App.TCombobox"
        )
        order_index = {"none": 0, "rule1": 1, "rule2": 2, "rule3": 3}.get(
            self.order_choice.get(), 0
        )
        self.order_combo.current(order_index)
        self.order_combo.pack(side="left", fill="x", expand=True)
        self.order_combo.bind(
            "<<ComboboxSelected>>",
            lambda e: self.order_choice.set({
                order_values[0]: "none", order_values[1]: "rule1",
                order_values[2]: "rule2", order_values[3]: "rule3"
            }.get(self.order_combo.get(), "none"))
        )

        # Liste des contrôles, présentée en deux colonnes pour alléger la fenêtre.
        checks_card = make_card(content, tr(lang, "checks_frame"), pady=(0, 3))
        checks_grid = tk.Frame(checks_card, bg="white")
        checks_grid.pack(fill="x")
        items = [
            "check_missing", "check_uncited", "check_duplicates",
            "check_ambiguous", "check_variants", "check_etal",
            "check_coauthors", "check_suggestions",
            "check_style", "check_order",
        ]
        for index, item_key in enumerate(items):
            row, col = divmod(index, 2)
            tk.Label(
                checks_grid, text="✓  " + tr(lang, item_key),
                bg="white", fg=ink, anchor="w", justify="left",
                font=("TkDefaultFont", round(9 * self.ui_scale)), wraplength=390
            ).grid(row=row, column=col, sticky="w", padx=(3, 9), pady=1)
        checks_grid.columnconfigure(0, weight=1)
        checks_grid.columnconfigure(1, weight=1)

        # Action principale et état de l'analyse.
        action_area = tk.Frame(content, bg=ivory)
        action_area.pack(fill="x", pady=(1, 3))
        ttk.Button(
            action_area, text=tr(lang, "verify"),
            command=self.run, style="Accent.TButton"
        ).pack()

        if not self.status.get():
            self.status.set(tr(lang, "status_initial"))
        tk.Label(
            action_area, textvariable=self.status,
            bg=ivory, fg=muted, font=("TkDefaultFont", round(9 * self.ui_scale)),
            wraplength=780, justify="center"
        ).pack(pady=(4, 0))

        footer = tk.Frame(content, bg=ivory)
        footer.pack(side="bottom", fill="x", pady=(3, 0))
        ttk.Label(
            footer, text=tr(lang, "report_created"),
            style="Muted.TLabel"
        ).pack()
        ttk.Label(
            footer, text=tr(lang, "author_credit"),
            style="Muted.TLabel"
        ).pack(pady=(1, 0))

        self.update_mode()

    def update_mode(self):
        if self.mode.get() == "two_files":
            self.one_file_frame.pack_forget()
            self.two_files_frame.pack(fill="x")
        else:
            self.two_files_frame.pack_forget()
            self.one_file_frame.pack(fill="x")

    
    def check_for_updates(self, manual=True):
        """Vérifie si une version plus récente est disponible sur GitHub."""

        if self._update_check_running:
            return

        self._update_check_running = True

        def worker():
            try:
                url = (
                    "https://api.github.com/repos/"
                    "tomax31/references-checker/releases/latest"
                )

                request = urllib.request.Request(
                    url,
                    headers={
                        "User-Agent": "References-Checker",
                        "Accept": "application/vnd.github+json"
                    }
                )

                with urllib.request.urlopen(request, timeout=8) as response:
                    release = json.loads(response.read().decode("utf-8"))

                tag = release.get("tag_name", "")
                download_url = release.get("html_url", "")

                if not tag or not download_url:
                    raise ValueError("Informations de version absentes.")

                latest = tag.lstrip("vV")

                def version_tuple(version):
                    match = re.match(r"^(\d+(?:\.\d+)*)", version)
                    if not match:
                        raise ValueError("Format de version non reconnu.")
                    return tuple(
                        int(part) for part in match.group(1).split(".")
                    )

                current_parts = version_tuple(APP_VERSION)
                latest_parts = version_tuple(latest)

                # Compléter les versions pour comparer 1.1 et 1.1.0
                length = max(len(current_parts), len(latest_parts))
                current_parts += (0,) * (length - len(current_parts))
                latest_parts += (0,) * (length - len(latest_parts))

                update_available = latest_parts > current_parts

                self.after(
                    0,
                    lambda: self.finish_update_check(
                        manual, update_available, latest, download_url, None
                    )
                )

            except Exception as e:
                error = str(e)
                self.after(
                    0,
                    lambda: self.finish_update_check(
                        manual, False, None, None, error
                    )
                )

        threading.Thread(target=worker, daemon=True).start()


    def finish_update_check(
        self, manual, update_available, latest, download_url, error
    ):
        """Affiche le résultat de la vérification."""

        self._update_check_running = False
        lang = self.lang.get()

        if error:
            if manual:
                messagebox.showerror(
                    tr(lang, "update_error_title"),
                    tr(lang, "update_error_msg")
                )
            return

        if update_available:
            answer = messagebox.askyesno(
                tr(lang, "update_available_title"),
                tr(lang, "update_available_msg").format(
                    current=APP_VERSION,
                    latest=latest
                )
            )

            if answer:
                webbrowser.open(download_url)

        elif manual:
            messagebox.showinfo(
                tr(lang, "up_to_date_title"),
                tr(lang, "up_to_date_msg").format(
                    version=APP_VERSION
                )
            )


    def file_row(self, parent, row, label, variable):
        lang = self.lang.get()
        ttk.Label(parent, text=label, width=18, style="Card.TLabel").grid(
            row=row, column=0, sticky="w", pady=4
        )
        ttk.Entry(parent, textvariable=variable, style="App.TEntry").grid(
            row=row, column=1, sticky="ew", pady=4
        )
        ttk.Button(
            parent, text=tr(lang, "choose"),
            command=lambda: self.choose(variable), style="Secondary.TButton"
        ).grid(row=row, column=2, padx=8)
        parent.columnconfigure(1, weight=1)

    def choose(self, variable):
        path = filedialog.askopenfilename(
            title="Choisir un fichier / Choose a file",
            filetypes=[
                ("Documents pris en charge / Supported files",
                 "*.docx *.odt *.txt *.pdf *.md"),
                ("Word", "*.docx"),
                ("OpenDocument", "*.odt"),
                ("PDF", "*.pdf"),
                ("Texte / Text", "*.txt"),
                ("Markdown", "*.md"),
                ("Tous les fichiers / All files", "*.*"),
            ],
        )
        if path:
            variable.set(path)

    def run(self):
        lang = self.lang.get()
        mode = self.mode.get()
        
        if mode == "two_files":
            m = self.manuscript.get().strip()
            b = self.bibliography.get().strip()
            
            if not m or not b:
                messagebox.showwarning(
                    tr(lang, "warning_files_missing_title"),
                    tr(lang, "warning_files_missing_msg")
                )
                return
            
            if not install_dependencies(lang):
                return
            
            try:
                mt, mt_notes = read_file(m)
                bt, bt_notes = read_file(b)
                base = Path(m).with_name(Path(m).stem + "_rapport_references")
                source_info = f"{tr(lang, 'html_source')} : {Path(m).name} / {Path(b).name}"
            except Exception as e:
                messagebox.showerror(
                    tr(lang, "error_read_title"),
                    tr(lang, "error_read_msg", error=str(e))
                )
                return
        else:  # one_file
            f = self.single_file.get().strip()
            section_title = self.bib_section.get().strip()
            
            if not f:
                messagebox.showwarning(
                    tr(lang, "warning_file_missing_title"),
                    tr(lang, "warning_file_missing_msg")
                )
                return
            
            if not install_dependencies(lang):
                return
            
            try:
                full_text, full_notes = read_file(f)
                
                section_titles = None
                if section_title:
                    section_titles = [section_title]
                    if section_title.lower() in ("bibliographie", "bibliography"):
                        section_titles.extend(["Bibliography", "Références", "References"])
                    elif section_title.lower() in ("références", "references"):
                        section_titles.extend(["Bibliographie", "Bibliography"])
                
                mt, bt = extract_bibliography_from_single_file(
                    full_text, section_titles, lang
                )
                # Les notes restent séparées (elles ne sont pas dans la section biblio)
                mt_notes = full_notes
                bt_notes = ""

                base = Path(f).with_name(Path(f).stem + "_rapport_references")
                source_info = f"{tr(lang, 'html_source')} : {Path(f).name} ({section_title})"
            except ValueError as e:
                messagebox.showerror(
                    tr(lang, "error_bib_section_title"),
                    str(e)
                )
                return
            except Exception as e:
                messagebox.showerror(
                    tr(lang, "error_read_title"),
                    tr(lang, "error_read_msg", error=str(e))
                )
                return
        
        try:
            # Extraction des citations du texte + notes
            citations_main = extract_citations(mt)
            citations_notes = extract_citations(mt_notes, is_notes=True) if mt_notes else []
            
            # Fusion
            seen = set()
            citations = []
            for c in citations_main + citations_notes:
                key = (norm(c["author"]), c["year"])
                if key not in seen:
                    seen.add(key)
                    citations.append(c)
            
            # Comparaison
            bibliography = bibliography_entries(bt)
            result = compare(citations, bibliography)
            
            # Vérification du style
            style_problems = []
            style_label = ""
            selected_style = self.style_choice.get()
            none_label = tr(lang, "style_none")
            
            if selected_style and selected_style != none_label:
                style_key = next(
                    (k for k, v in STYLE_RULES.items() if v["label"] == selected_style),
                    None
                )
                if style_key:
                    style_problems = check_style_conformity(bibliography, style_key)
                    style_label = STYLE_RULES[style_key]["label"]
            
            result["style_problems"] = style_problems
            result["style_label"] = style_label

            #Ordonnencement des références
            order_rule = self.order_choice.get()

            order_rule = (
                order_rule
                if order_rule in ("rule1", "rule2", "rule3")
                else None
            )

            order_problems = (
                check_bibliography_order(bibliography, order_rule)
                if order_rule else []
            )

            result["order_rule"] = order_rule
            result["order_problems"] = order_problems

            result["order_label"] = (
                tr(lang, "order_rule1") if order_rule == "rule1" else
                tr(lang, "order_rule2") if order_rule == "rule2" else
                tr(lang, "order_rule3") if order_rule == "rule3" else ""
            )
            
            # Écriture des rapports
            html_path = str(base) + ".html"
            csv_path = str(base) + ".csv"
            write_html(result, html_path, source_info, lang)
            write_csv(result, csv_path)

            # Statut et message de fin            
            self.status.set(tr(
                lang, "status_done",
                missing=len(result['missing']),
                suggestions=len(result['close_matches']),
                matches=len(result['matches'])
            ))
            
            self.show_results(
                html_path,
                tr(lang, "done_msg",
                    citations=len(citations),
                    bibliography=len(bibliography),
                    matches=len(result['matches']),
                    missing=len(result['missing']),
                    suggestions=len(result['close_matches']),
                    uncited=len(result['uncited']),
                    duplicates=len(result['duplicates']),
                    style_problems=len(style_problems),
                    order_problems=len(order_problems),
                    order_label=result.get("order_label") or tr(lang, "order_none"),
                )
            )
        
        except Exception as e:
            messagebox.showerror(
                tr(lang, "error_title"),
                tr(lang, "error_msg", error=str(e))
            )
            import traceback
            traceback.print_exc()


if __name__ == "__main__":
    root = App()
    root.mainloop()