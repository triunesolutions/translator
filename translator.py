"""
HVAC PDF Translator - Core translation engine.
Translates French HVAC PDFs to English while preserving all drawings and markings.
Uses a two-pass approach: redact original text, then write translated text at exact positions.
"""

import fitz  # PyMuPDF
import os
import re
from collections import defaultdict
from pathlib import Path
from docx import Document
from docx.shared import Cm
from docx.enum.section import WD_ORIENT
from deep_translator import GoogleTranslator


# ─────────────────────────────────────────────────────────────
# HVAC Terminology Dictionary (French → English)
# ─────────────────────────────────────────────────────────────
HVAC_DICT = {
    # ── Room names ──
    "CLASSE": "CLASSROOM", "BUREAU": "OFFICE", "BUREAUX": "OFFICES",
    "DÉPÔT": "STORAGE", "DEPOT": "STORAGE",
    "CORR.": "CORR.", "CORRIDOR": "CORRIDOR",
    "TOIL.": "WASHROOM", "TOILETTES": "WASHROOMS", "TOILETTE": "WASHROOM",
    "SECRÉTARIAT": "SECRETARIAT", "SECRETARIAT": "SECRETARIAT",
    "SALLE DU PERSONNEL": "STAFF ROOM", "SALLE": "ROOM",
    "ESC.": "STAIRWAY", "ESCALIER": "STAIRWAY",
    "MÉC.": "MECH.", "MÉCANIQUE": "MECHANICAL", "MECANIQUE": "MECHANICAL",
    "ASC.": "ELEV.", "ASCENSEUR": "ELEVATOR",
    "COPIE": "COPY ROOM", "ENTRÉE": "ENTRANCE", "ENTREE": "ENTRANCE",
    "VESTIBULE": "VESTIBULE", "GYMNASE": "GYMNASIUM",
    "BIBLIOTHÈQUE": "LIBRARY", "CUISINE": "KITCHEN",
    "CONCIERGERIE": "CUSTODIAN", "RANGEMENT": "STORAGE",
    "VESTIAIRE": "LOCKER ROOM", "GARDE-ROBE": "CLOSET",
    "SALLE DE BAIN": "BATHROOM", "SALLE DE RÉUNION": "MEETING ROOM",
    "RÉCEPTION": "RECEPTION", "HALL": "HALL", "ATELIER": "WORKSHOP",
    "SALLE MÉCANIQUE": "MECHANICAL ROOM", "SALLE ÉLECTRIQUE": "ELECTRICAL ROOM",
    "LOCAL TECHNIQUE": "MECHANICAL ROOM", "LOCAL": "ROOM",
    "DOUCHE": "SHOWER", "DOUCHES": "SHOWERS",
    "ENTREPOSAGE": "STORAGE", "BUANDERIE": "LAUNDRY",
    "SALLE DE JEUX": "PLAYROOM", "DORTOIR": "DORMITORY",
    "POUPONNIÈRE": "NURSERY",
    "SALLE À MANGER": "DINING ROOM",
    "CHAMBRE": "ROOM", "CHAMBRE ÉLECTRIQUE": "ELECTRICAL ROOM",
    "CHAMBRE MÉCANIQUE": "MECHANICAL ROOM",
    "CAGE D'ESCALIER": "STAIRWELL", "CAGE D'ASC.": "ELEVATOR SHAFT",
    "CAGE D'ASCENSEUR": "ELEVATOR SHAFT",
    "SALLE DE CONTRÔLE": "CONTROL ROOM",
    "SALLE DES SERVEURS": "SERVER ROOM",
    "SALLE D'ENTREPOSAGE": "STORAGE ROOM",
    "SALLE DE REPOS": "BREAK ROOM",
    "SALLE D'EAU": "WASHROOM",
    "LOCAL ÉLECTRIQUE": "ELECTRICAL ROOM",
    "LOCAL MÉCANIQUE": "MECHANICAL ROOM",
    "LOCAL CONCIERGERIE": "CUSTODIAN ROOM",
    "VIDE SANITAIRE": "CRAWL SPACE",
    "VIDE TECHNIQUE": "MECHANICAL CHASE",
    "STATIONNEMENT": "PARKING",
    "GARAGE": "GARAGE",
    "TERRASSE": "TERRACE",
    "BALCON": "BALCONY",
    "SAS": "AIRLOCK",
    "GÉNÉRATRICE": "GENERATOR", "GENERATRICE": "GENERATOR",
    # ── Building levels ──
    "SOUS-SOL": "BASEMENT", "SOUS-SOL 1": "BASEMENT 1", "SOUS-SOL 2": "BASEMENT 2",
    "REZ-DE-CHAUSSÉE": "GROUND FLOOR", "REZ-DE-CHAUSSEE": "GROUND FLOOR",
    "ÉTAGE": "FLOOR", "1ER ÉTAGE": "1ST FLOOR", "2E ÉTAGE": "2ND FLOOR",
    "3E ÉTAGE": "3RD FLOOR", "4E ÉTAGE": "4TH FLOOR",
    "5E ÉTAGE": "5TH FLOOR", "6E ÉTAGE": "6TH FLOOR",
    "7E ÉTAGE": "7TH FLOOR", "8E ÉTAGE": "8TH FLOOR",
    "TOITURE": "ROOF", "TOIT": "ROOF",
    "MEZZANINE": "MEZZANINE", "NIVEAU": "LEVEL",
    "APPENTIS": "LEAN-TO", "TOIT APPENTIS": "LEAN-TO ROOF",
    "APPENTIS MÉCANIQUE": "MECHANICAL LEAN-TO",
    "APPENTIS MÉCANIQUE/ÉLECTRIQUE": "MECHANICAL/ELECTRICAL LEAN-TO",
    # ── HVAC systems & equipment ──
    "GICLEURS": "SPRINKLERS", "GICLEUR": "SPRINKLER",
    "VENTILATION": "VENTILATION", "PLAFOND": "CEILING",
    "ÉCLAIRAGE": "LIGHTING", "ECLAIRAGE": "LIGHTING",
    "REMPLACEMENT": "REPLACEMENT", "AJOUT": "ADDITION",
    "CONDUIT": "DUCT", "CONDUITS": "DUCTS",
    "CONDUIT FLEXIBLE": "FLEXIBLE DUCT",
    "CONDUIT RIGIDE": "RIGID DUCT",
    "TUYAU": "PIPE", "TUYAUTERIE": "PIPING",
    "CHAUFFAGE": "HEATING", "REFROIDISSEMENT": "COOLING",
    "CHAUFFAGE ET REFROIDISSEMENT": "HEATING AND COOLING",
    "CLIMATISATION": "AIR CONDITIONING",
    "PLOMBERIE": "PLUMBING", "RÉFRIGÉRATION": "REFRIGERATION",
    "UNITÉ DE TOITURE": "ROOFTOP UNIT",
    "VENTILATEUR": "FAN", "VENTILATEURS": "FANS",
    "VENTILATEUR D'EXTRACTION": "EXHAUST FAN",
    "VENTILATEUR DE TRANSFERT": "TRANSFER FAN",
    "FILTRE": "FILTER", "FILTRES": "FILTERS",
    "SERPENTIN": "COIL", "SERPENTINS": "COILS",
    "SERPENTIN DE CHAUFFAGE": "HEATING COIL",
    "SERPENTIN DE REFROIDISSEMENT": "COOLING COIL",
    "THERMOSTAT": "THERMOSTAT", "THERMOSTATS": "THERMOSTATS",
    "HUMIDIFICATEUR": "HUMIDIFIER",
    "DÉSHUMIDIFICATEUR": "DEHUMIDIFIER",
    "REGISTRE": "DAMPER", "REGISTRES": "DAMPERS",
    "REGISTRE DE DÉRIVATION": "BYPASS DAMPER",
    "REGISTRE COUPE-FEU": "FIRE DAMPER",
    "REGISTRE MOTORISÉ": "MOTORIZED DAMPER",
    "DIFFUSEUR": "DIFFUSER", "DIFFUSEURS": "DIFFUSERS",
    "GRILLE": "GRILLE", "GRILLES": "GRILLES",
    "GRILLE DE RETOUR": "RETURN GRILLE",
    "GRILLE DE TRANSFERT": "TRANSFER GRILLE",
    "EXTRACTEUR": "EXHAUST FAN",
    "ÉCHANGEUR": "HEAT EXCHANGER",
    "ÉCHANGEUR DE CHALEUR": "HEAT EXCHANGER",
    "ÉCHANGEUR D'AIR": "AIR EXCHANGER",
    "RÉCUPÉRATEUR DE CHALEUR": "HEAT RECOVERY UNIT",
    "CHAUDIÈRE": "BOILER", "CHAUDIÈRES": "BOILERS",
    "POMPE": "PUMP", "POMPES": "PUMPS",
    "POMPE DE CIRCULATION": "CIRCULATION PUMP",
    "POMPE DE PUISARD": "SUMP PUMP",
    "COMPRESSEUR": "COMPRESSOR",
    "ROBINET": "VALVE", "SOUPAPE": "VALVE",
    "ROBINET D'ARRÊT": "SHUT-OFF VALVE",
    "ROBINET D'ÉQUILIBRAGE": "BALANCING VALVE",
    "SOUPAPE DE SÛRETÉ": "SAFETY VALVE",
    "RACCORD": "FITTING", "MANCHON": "SLEEVE",
    "ISOLANT": "INSULATION", "ISOLATION": "INSULATION",
    "CALORIFUGE": "INSULATION",
    "SILENCIEUX": "SILENCER", "CLAPET": "DAMPER",
    "CLAPET COUPE-FEU": "FIRE DAMPER",
    "CLAPET DE RETENUE": "CHECK VALVE",
    "GAINE": "DUCT", "PLÉNUM": "PLENUM", "PLENUM": "PLENUM",
    "UNITÉ DE CLIMATISATION": "AIR CONDITIONING UNIT",
    "UNITÉ MURALE": "WALL UNIT",
    "THERMOPOMPE": "HEAT PUMP", "THERMOPOMPES": "HEAT PUMPS",
    "THERMOPOMPE BI-BLOC": "SPLIT HEAT PUMP",
    "AÉROTHERME": "UNIT HEATER", "AEROTHERME": "UNIT HEATER",
    "PLINTHE": "BASEBOARD HEATER", "PLINTHES": "BASEBOARD HEATERS",
    "PLINTHE CHAUFFANTE": "BASEBOARD HEATER",
    "CONVECTEUR": "CONVECTOR",
    "RADIATEUR": "RADIATOR",
    "RÉSERVOIR": "TANK", "RESERVOIR": "TANK",
    "RÉSERVOIR DIESEL": "DIESEL TANK",
    "RÉSERVOIR D'EXPANSION": "EXPANSION TANK",
    "CHAUFFE-EAU": "WATER HEATER",
    "REFROIDISSEUR": "CHILLER",
    "TOUR DE REFROIDISSEMENT": "COOLING TOWER",
    "GROUPE ÉLECTROGÈNE": "GENERATOR SET",
    "VARIATEUR DE FRÉQUENCE": "VARIABLE FREQUENCY DRIVE",
    "SECTIONNEUR": "DISCONNECT SWITCH",
    "INTERRUPTEUR": "SWITCH",
    "INTERRUPTEUR DE DÉBIT D'AIR": "AIR FLOW SWITCH",
    "DÉTECTEUR": "DETECTOR",
    "CAPTEUR": "SENSOR",
    "CAPTEUR DE TEMPÉRATURE": "TEMPERATURE SENSOR",
    "CAPTEUR D'HUMIDITÉ": "HUMIDITY SENSOR",
    "CAPTEUR DE CO2": "CO2 SENSOR",
    "SONDE": "PROBE", "SONDES": "PROBES",
    "SONDE DE TEMPÉRATURE": "TEMPERATURE PROBE",
    # ── Airflow & distribution ──
    "ALIMENTATION": "SUPPLY", "RETOUR": "RETURN",
    "ÉVACUATION": "EXHAUST", "REPRISE": "RETURN",
    "APPORT": "SUPPLY", "FRAIS": "FRESH",
    "AIR FRAIS": "FRESH AIR", "AIR VICIÉ": "EXHAUST AIR",
    "AIR NEUF": "FRESH AIR", "AIR REPRIS": "RETURN AIR",
    "AIR EXTÉRIEUR": "OUTDOOR AIR",
    "PRISE D'AIR": "AIR INTAKE",
    "PRISE D'AIR EXTÉRIEUR": "OUTDOOR AIR INTAKE",
    "REJET D'AIR": "AIR EXHAUST",
    "DÉBIT": "FLOW RATE", "DÉBIT D'AIR": "AIRFLOW",
    "PRESSION": "PRESSURE",
    # ── Plumbing ──
    "DRAIN": "DRAIN", "DRAINS": "DRAINS",
    "DRAIN DE TOIT": "ROOF DRAIN",
    "DRAIN DE PLANCHER": "FLOOR DRAIN",
    "DRAINAGE": "DRAINAGE",
    "REGARD DE NETTOYAGE": "CLEANOUT",
    "RENVOI": "WASTE",
    "ÉVENT": "VENT", "EVENT": "VENT",
    "COLONNE DE VENTILATION": "VENT STACK",
    "COLONNE": "STACK",
    "EAU CHAUDE": "HOT WATER", "EAU FROIDE": "COLD WATER",
    "EAU CHAUDE DOMESTIQUE": "DOMESTIC HOT WATER",
    "ALIMENTATION EN EAU": "WATER SUPPLY",
    "ÉGOUT": "SEWER", "ÉGOUT SANITAIRE": "SANITARY SEWER",
    "ÉGOUT PLUVIAL": "STORM SEWER",
    "PUISARD": "SUMP",
    "AVALOIR": "FLOOR DRAIN",
    "AVALOIR DE TOIT": "ROOF DRAIN",
    "SIPHON": "TRAP",
    "TROP-PLEIN": "OVERFLOW",
    "MITIGEUR": "MIXING VALVE",
    # ── Fire protection ──
    "PROTECTION INCENDIE": "FIRE PROTECTION",
    "EXTINCTEUR": "FIRE EXTINGUISHER",
    "GICLEUR AUTOMATIQUE": "AUTOMATIC SPRINKLER",
    "RÉSEAU DE GICLEURS": "SPRINKLER SYSTEM",
    "COLONNE MONTANTE": "RISER",
    "RACCORD POMPIER": "FIRE DEPARTMENT CONNECTION",
    "PARE-FEU": "FIRESTOP", "COUPE-FEU": "FIRE-RATED",
    "SCELLEMENT PARE-FEU ET FUMÉE": "FIRESTOP AND SMOKE SEAL",
    # ── Controls & automation ──
    "CONTRÔLE": "CONTROL", "CONTRÔLES": "CONTROLS",
    "CONTROLE": "CONTROL",
    "RÉGULATION": "REGULATION",
    "RÉGULATION AUTOMATIQUE": "AUTOMATIC CONTROL",
    "AUTOMATISATION": "AUTOMATION",
    "DIAGRAMME DE CONTRÔLE": "CONTROL DIAGRAM",
    "DIAGRAMMES DE CONTRÔLE": "CONTROL DIAGRAMS",
    "SÉQUENCE": "SEQUENCE",
    "SÉQUENCE DE CONTRÔLE": "CONTROL SEQUENCE",
    "SIGNAL DE CONTRÔLE": "CONTROL SIGNAL",
    "MISE EN MARCHE": "START-UP",
    "ARRÊT": "STOP",
    "MARCHE": "RUN",
    "AUTO": "AUTO",
    "MANUEL": "MANUAL",
    "OUVERT": "OPEN", "FERMÉ": "CLOSED",
    "RÉARMEMENT": "RESET",
    "RÉARMEMENT MANUEL": "MANUAL RESET",
    # ── Drawing/construction terms ──
    "NOUVEAU": "NEW", "EXISTANT": "EXISTING",
    "EXISTANT ET DÉMOLITION": "EXISTING AND DEMOLITION",
    "NOTES GÉNÉRALES": "GENERAL NOTES", "GÉNÉRALITÉS": "GENERAL",
    "GENERALITES": "GENERAL",
    "PLAN D'ÉTAGE": "FLOOR PLAN", "COUPE": "SECTION",
    "ÉLÉVATION": "ELEVATION", "SCHÉMA": "SCHEMATIC",
    "DIAGRAMME": "DIAGRAM", "DÉTAILS TYPIQUES": "TYPICAL DETAILS",
    "DÉTAIL": "DETAIL", "DÉTAILS": "DETAILS",
    "ÉQUIPEMENTS": "EQUIPMENT", "ÉQUIPEMENT": "EQUIPMENT",
    "LÉGENDE": "LEGEND", "LÉGENDES": "LEGENDS",
    "TABLEAU": "TABLE", "TABLEAUX": "TABLES",
    "PORTÉE DES TRAVAUX": "SCOPE OF WORK",
    "CONDITIONS GÉNÉRALES": "GENERAL CONDITIONS",
    "ÉLECTRIQUE": "ELECTRICAL",
    "BASSIN": "BASIN", "POIDS": "WEIGHT",
    "SUITE": "CONTINUED", "FROID": "COLD", "CHAUD": "HOT",
    "VERS": "TO", "DEPUIS": "FROM",
    "RÉFECTION": "REPAIR", "REFECTION": "REPAIR",
    "RÉAMÉNAGEMENT": "RENOVATION", "REAMENAGEMENT": "RENOVATION",
    "AGRANDISSEMENT": "EXPANSION",
    "MISE AUX NORMES": "CODE COMPLIANCE UPGRADE",
    "LISTE DE PLANS": "DRAWING LIST",
    "LISTE DES PLANS": "DRAWING LIST",
    "LISTE DES PLANS DE MÉCANIQUE": "MECHANICAL DRAWING LIST",
    "LISTE DES PLANS DE MÉCANIQUE SUITE": "MECHANICAL DRAWING LIST CONTINUED",
    "PAGE COUVERTURE": "COVER PAGE",
    "PAGE DE PRÉSENTATION": "COVER PAGE",
    "IMPLANTATION": "SITE PLAN",
    "IMPLANTATION ET LÉGENDES": "SITE PLAN AND LEGENDS",
    "HORS CONTRAT": "NOT IN CONTRACT",
    "PAR AUTRES": "BY OTHERS",
    "FOURNIR ET INSTALLER": "FURNISH AND INSTALL",
    "À FOURNIR": "TO BE FURNISHED",
    "À INSTALLER": "TO BE INSTALLED",
    "VOIR DEVIS": "SEE SPECIFICATION",
    "VOIR DÉTAIL": "SEE DETAIL",
    "VOIR PLANS": "SEE DRAWINGS",
    "VOIR TABLEAU": "SEE TABLE",
    "NOTE": "NOTE", "NOTES": "NOTES",
    "REMARQUE": "REMARK", "REMARQUES": "REMARKS",
    "TYPIQUE": "TYPICAL", "TYP.": "TYP.",
    "SIMILAIRE": "SIMILAR", "SIM.": "SIM.",
    "MINIMUM": "MINIMUM", "MIN.": "MIN.",
    "MAXIMUM": "MAXIMUM", "MAX.": "MAX.",
    "ENVIRON": "APPROXIMATELY", "APPROX.": "APPROX.",
    "RÉFÉRENCE": "REFERENCE", "RÉF.": "REF.",
    "QUANTITÉ": "QUANTITY", "QTÉ": "QTY",
    "DIAMÈTRE": "DIAMETER", "DIAM.": "DIA.",
    "LONGUEUR": "LENGTH", "LARGEUR": "WIDTH", "HAUTEUR": "HEIGHT",
    "ÉPAISSEUR": "THICKNESS",
    "DESSINS D'ATELIER": "SHOP DRAWINGS",
    "MATÉRIAUX": "MATERIALS", "MATÉRIAUX NEUFS": "NEW MATERIALS",
    "HOMOLOGATION": "CERTIFICATION",
    "INSTALLATION": "INSTALLATION",
    "NETTOYAGE": "CLEANING",
    "ÉTANCHÉITÉ": "AIRTIGHTNESS",
    "ÉTANCHÉITÉ ACOUSTIQUE": "ACOUSTIC SEALING",
    "PORTE D'ACCÈS": "ACCESS DOOR",
    "IDENTIFICATION": "IDENTIFICATION",
    "ÉPREUVES ET MISE EN MARCHE": "TESTING AND COMMISSIONING",
    "INSTRUCTIONS AU PROPRIÉTAIRE": "OWNER INSTRUCTIONS",
    "OBLIGATION CONTRACTUELLE": "CONTRACTUAL OBLIGATION",
    "DÉGAGEMENTS": "CLEARANCES",
    "MODÈLE": "MODEL",
    "ÉQUIVALENT APPROUVÉ": "APPROVED EQUIVALENT",
    # ── Title block terms ──
    "Dessiné(e) par:": "Drawn by:", "Dessinée par:": "Drawn by:",
    "Concu par:": "Designed by:", "Conçu par:": "Designed by:",
    "Approuvé(e) par:": "Approved by:", "Approuvée par:": "Approved by:",
    "Échelle:": "Scale:", "Echelle:": "Scale:",
    "Plan clé:": "Key Plan:", "Plan cle:": "Key Plan:",
    "Titre du dessin:": "Drawing Title:",
    "Adresse du site:": "Site Address:",
    "Dossier No:": "File No:", "Sceau": "Seal",
    "Client:": "Client:", "Projet:": "Project:",
    "No Projet Client:": "Client Project No:",
    "REVISIONS": "REVISIONS", "EMIS": "ISSUED", "ÉMIS": "ISSUED",
    "PAR": "BY", "DATE": "DATE",
    "Notes:": "Notes:", "Page:": "Page:",
    "Rév:": "Rev:", "Rev:": "Rev:",
    "DEVIS": "SPECIFICATION", "SOUMISSION": "SUBMISSION",
    "ÉMIS POUR SOUMISSION": "ISSUED FOR TENDER",
    "EMIS POUR SOUMISSION": "ISSUED FOR TENDER",
    "ÉMIS POUR CONSTRUCTION": "ISSUED FOR CONSTRUCTION",
    "EMIS POUR CONSTRUCTION": "ISSUED FOR CONSTRUCTION",
    "ÉMIS POUR APPEL D'OFFRES": "ISSUED FOR TENDER",
    "EMIS POUR APPEL D'OFFRES": "ISSUED FOR TENDER",
    "ÉMIS POUR COORDINATION": "ISSUED FOR COORDINATION",
    "ÉMIS POUR APPROBATION": "ISSUED FOR APPROVAL",
    "PRÉLIMINAIRE": "PRELIMINARY",
    "POUR SOUMISSION": "FOR TENDER",
    "POUR CONSTRUCTION": "FOR CONSTRUCTION",
    "POUR APPEL D'OFFRES": "FOR TENDER",
    "POUR COORDINATION": "FOR COORDINATION",
    "POUR APPROBATION": "FOR APPROVAL",
    "INGÉNIEUR": "ENGINEER", "INGENIEUR": "ENGINEER",
    "INGÉNIEURS": "ENGINEERS",
    "ARCHITECTE": "ARCHITECT",
    "PROPRIÉTAIRE": "OWNER",
    "ENTREPRENEUR": "CONTRACTOR",
    "SOUS-TRAITANT": "SUBCONTRACTOR",
    "CIENT": "CLIENT", "CLIENT": "CLIENT",
    "NUMÉRO": "NUMBER", "NO": "NO.",
    "APPEL D'OFFRES": "TENDER",
    "NUMÉRO D'APPEL D'OFFRES": "TENDER NUMBER",
    # ── Schedules & diagrams ──
    "TABLEAU DES CONDUITS": "DUCT SCHEDULE",
    "TABLEAU DES IDENTIFICATIONS": "IDENTIFICATION SCHEDULE",
    "TABLEAU DES ÉQUIPEMENTS": "EQUIPMENT SCHEDULE",
    "TABLEAU DES VENTILATEURS": "FAN SCHEDULE",
    "TABLEAU DES GRILLES": "GRILLE SCHEDULE",
    "TABLEAU DES DIFFUSEURS": "DIFFUSER SCHEDULE",
    "TABLEAU DES REGISTRES": "DAMPER SCHEDULE",
    "TABLEAU DES POMPES": "PUMP SCHEDULE",
    "TABLEAU MÉCANIQUE": "MECHANICAL SCHEDULE",
    "DIAGRAMME DE CONTRÔLE": "CONTROL DIAGRAM",
    "DIAGRAMME DE TUYAUTERIE": "PIPING DIAGRAM",
    "DIAGRAMME DE VENTILATION": "VENTILATION DIAGRAM",
    "DIAGRAMME": "DIAGRAM", "DIAGRAMMES": "DIAGRAMS",
    # ── Common phrases on Quebec HVAC drawings ──
    "DÉMOLITION": "DEMOLITION", "DEMOLITION": "DEMOLITION",
    "CONSTRUCTION NEUVE": "NEW CONSTRUCTION",
    "TRAVAUX DE RÉFECTION": "REPAIR WORK",
    "VIEUX MONTRÉAL": "OLD MONTREAL",
    "VILLE DE MONTRÉAL": "CITY OF MONTREAL",
    "PROVINCE DE QUÉBEC": "PROVINCE OF QUEBEC",
    "PLACE ROYALE": "PLACE ROYALE",
    "À DÉMOLIR": "TO BE DEMOLISHED",
    "À CONSERVER": "TO BE RETAINED",
    "À RELOCALISER": "TO BE RELOCATED",
    "NOUVEAU TRAVAIL": "NEW WORK",
    "CONDUIT EXISTANT": "EXISTING DUCT",
    "CONDUIT NEUF": "NEW DUCT",
    "TUYAUTERIE EXISTANTE": "EXISTING PIPING",
    "TUYAUTERIE NEUVE": "NEW PIPING",
    "COORDONNER AVEC": "COORDINATE WITH",
    "INFORMATIONS COMPLÉMENTAIRES": "ADDITIONAL INFORMATION",
    "PRESCRIPTION AU DEVIS": "SPECIFICATION REQUIREMENT",
    # ── Units & measures ──
    "PIED": "FOOT", "PIEDS": "FEET",
    "POUCE": "INCH", "POUCES": "INCHES",
    "MÈTRE": "METER", "MÈTRES": "METERS",
    "MILLIMÈTRE": "MILLIMETER",
    "TEMPÉRATURE": "TEMPERATURE",
    "PUISSANCE": "POWER",
    "CAPACITÉ": "CAPACITY",
    "VITESSE": "SPEED",
    "RÉSISTANCE": "RESISTANCE",
}


def apply_hvac_dict(text: str) -> str | None:
    """Try translation via HVAC dictionary. Supports exact match and compound phrases."""
    stripped = text.strip()
    if not stripped:
        return None

    # Try exact match (case-insensitive)
    for fr, en in HVAC_DICT.items():
        if stripped.upper() == fr.upper():
            if stripped.isupper():
                return en.upper()
            elif stripped[0].isupper():
                return en.capitalize() if en[0].islower() else en
            return en.lower()

    # Try compound match: split on " - ", " / ", " ET ", " AND " and translate parts
    separators = [" - ", " / ", " ET "]
    for sep in separators:
        if sep in stripped.upper():
            # Find the actual separator in original text (preserve case)
            idx = stripped.upper().index(sep)
            actual_sep = stripped[idx:idx + len(sep)]
            parts = stripped.split(actual_sep)
            translated_parts = []
            all_matched = True
            for part in parts:
                part_result = apply_hvac_dict(part.strip())
                if part_result:
                    translated_parts.append(part_result)
                else:
                    all_matched = False
                    break
            if all_matched and translated_parts:
                # Use English separator
                en_sep = actual_sep.replace(" ET ", " AND ")
                return en_sep.join(translated_parts)

    return None


# ─────────────────────────────────────────────────────────────
# Text filtering
# ─────────────────────────────────────────────────────────────
def is_translatable(text: str) -> bool:
    """Check if a text segment should be sent for translation.
    Extremely permissive - only skips strings with ZERO alphabetic characters."""
    text = text.strip()
    if not text:
        return False
    # Only skip if there are NO letters at all (pure numbers, symbols, punctuation)
    if not any(c.isalpha() for c in text):
        return False
    return True


# ─────────────────────────────────────────────────────────────
# Background color sampling
# ─────────────────────────────────────────────────────────────
def sample_background_color(pixmap, page_rect, bbox):
    """Sample the background color behind a text span from a pre-rendered pixmap.
    Samples at the edges of the bbox to avoid hitting the text itself."""
    scale_x = pixmap.width / page_rect.width
    scale_y = pixmap.height / page_rect.height

    # Sample at multiple points around the bbox edges (not center, to avoid text pixels)
    sample_points = [
        (bbox[0] - 2, (bbox[1] + bbox[3]) / 2),   # left edge
        (bbox[2] + 2, (bbox[1] + bbox[3]) / 2),    # right edge
        ((bbox[0] + bbox[2]) / 2, bbox[1] - 2),    # top edge
        ((bbox[0] + bbox[2]) / 2, bbox[3] + 2),    # bottom edge
    ]

    colors = []
    for px, py in sample_points:
        sx = int(px * scale_x)
        sy = int(py * scale_y)
        sx = max(0, min(sx, pixmap.width - 1))
        sy = max(0, min(sy, pixmap.height - 1))
        pixel = pixmap.pixel(sx, sy)
        colors.append((pixel[0], pixel[1], pixel[2]))

    # Return the lightest color (most likely to be the background, not a drawing line)
    best = max(colors, key=lambda c: c[0] + c[1] + c[2])
    return (best[0] / 255.0, best[1] / 255.0, best[2] / 255.0)


# ─────────────────────────────────────────────────────────────
# Font mapping
# ─────────────────────────────────────────────────────────────
FONT_MAP = {
    "arialmt": "helv",
    "arial": "helv",
    "arial-boldmt": "hebo",
    "arial-black": "hebo",
    "arialnarrow": "helv",
    "helvetica": "helv",
    "helvetica-bold": "hebo",
    "calibri": "helv",
    "tahoma": "helv",
    "verdana": "helv",
    "timesnewromanpsmt": "tiro",
    "timesnewroman": "tiro",
    "courierNew": "cour",
    "swiss721bt-roman": "helv",
    "romans": "helv",
    "sourcesanspro-bold": "hebo",
}


def get_font_name(original_font: str) -> str:
    """Map original PDF font to best available Base14 font."""
    key = original_font.lower().replace(" ", "").replace("-", "")
    # Try progressively shorter prefixes
    for fname, mapped in FONT_MAP.items():
        if key.startswith(fname.replace("-", "").lower()):
            return mapped
    # Check for bold
    if "bold" in key or "black" in key:
        return "hebo"
    # Default
    return "helv"


# ─────────────────────────────────────────────────────────────
# Translation engines
# ─────────────────────────────────────────────────────────────

# Common Google Translate errors for HVAC terms
GOOGLE_FIXUPS = {
    # Sprinkler mistranslations
    "SPRINKLES": "SPRINKLERS", "Sprinkles": "Sprinklers", "sprinkles": "sprinklers",
    "WATERING": "SPRINKLERS", "Watering": "Sprinklers",
    # Room name errors
    "DUDE": "STAIRWAY",
    "DEPOSIT": "STORAGE", "Deposit": "Storage", "deposit": "storage",
    "SHOT LIST": "DRAWING LIST", "Shot list": "Drawing list",
    "SHOT": "DRAWING",
    # Construction term errors
    "DEMOLIES": "DEMOLISHED",
    "LEAN-TOS": "LEAN-TO",
    "LEANTY": "LEAN-TO", "Leanty": "Lean-to",
    "LEAN": "LEAN-TO",
    # Common Google errors for Quebec terms
    "REDEVELOPMENT": "RENOVATION", "Redevelopment": "Renovation",
    "CALORIFUGE": "INSULATION",
    "CALFEUTRAGE": "CAULKING",
    "FIRE STAMPING": "FIRESTOP",
}


def batch_translate_google(texts: list[str]) -> dict[str, str]:
    """Translate texts using Google Translate with HVAC dictionary priority."""
    translator = GoogleTranslator(source='fr', target='en')
    translations = {}

    # Separate: skip / HVAC dict / send to Google
    to_translate = []
    for text in texts:
        if not is_translatable(text):
            translations[text] = text
        else:
            hvac_result = apply_hvac_dict(text)
            if hvac_result:
                translations[text] = hvac_result
            else:
                to_translate.append(text)

    # Batch translate via newline-joined chunks
    chunk = []
    chunk_len = 0
    MAX_CHUNK = 4500

    def flush_chunk(items):
        if not items:
            return
        joined = "\n".join(items)
        try:
            result = translator.translate(joined)
            if result:
                parts = result.split("\n")
                for i, item in enumerate(items):
                    translations[item] = parts[i].strip() if i < len(parts) else item
            else:
                for item in items:
                    translations[item] = item
        except Exception:
            for item in items:
                try:
                    r = translator.translate(item)
                    translations[item] = r if r else item
                except Exception:
                    translations[item] = item

    for text in to_translate:
        if chunk_len + len(text) + 1 > MAX_CHUNK:
            flush_chunk(chunk)
            chunk = []
            chunk_len = 0
        chunk.append(text)
        chunk_len += len(text) + 1

    flush_chunk(chunk)

    # Post-process fixups
    for key in translations:
        val = translations[key]
        for wrong, right in GOOGLE_FIXUPS.items():
            if wrong in val:
                val = val.replace(wrong, right)
        translations[key] = val

    return translations


def batch_translate_claude(texts: list[str], api_key: str) -> dict[str, str]:
    """Translate texts using Claude API with HVAC expertise."""
    import anthropic

    client = anthropic.Anthropic(api_key=api_key)
    translations = {}

    # Separate: skip / HVAC dict / send to Claude
    to_translate = []
    for text in texts:
        if not is_translatable(text):
            translations[text] = text
        else:
            hvac_result = apply_hvac_dict(text)
            if hvac_result:
                translations[text] = hvac_result
            else:
                to_translate.append(text)

    if not to_translate:
        return translations

    chunk_size = 150
    for i in range(0, len(to_translate), chunk_size):
        chunk = to_translate[i:i + chunk_size]
        numbered = "\n".join(f"{j+1}. {t}" for j, t in enumerate(chunk))

        prompt = f"""Translate each line from French to English for HVAC mechanical engineering drawings. Use standard North American HVAC terminology.

Rules:
- Keep room/equipment codes, numbers, measurements as-is
- DÉPÔT→STORAGE, CLASSE→CLASSROOM, BUREAU→OFFICE, ESC.→STAIRWAY, TOIL.→WASHROOM, MÉC.→MECH., ASC.→ELEV.
- GICLEURS→SPRINKLERS, PLAFOND→CEILING, ÉCLAIRAGE→LIGHTING, CONDUIT→DUCT, PLOMBERIE→PLUMBING
- Dessiné(e) par→Drawn by, Conçu par→Designed by, Approuvé(e) par→Approved by, Échelle→Scale
- Keep proper nouns (company names, addresses)
- If already English or just a code/number, return as-is

{numbered}

Return ONLY numbered translations, nothing else."""

        try:
            response = client.messages.create(
                model="claude-sonnet-4-20250514",
                max_tokens=4096,
                messages=[{"role": "user", "content": prompt}]
            )
            for line in response.content[0].text.strip().split("\n"):
                match = re.match(r'^(\d+)\.\s*(.+)$', line.strip())
                if match:
                    idx = int(match.group(1)) - 1
                    if 0 <= idx < len(chunk):
                        translations[chunk[idx]] = match.group(2)
        except Exception as e:
            print(f"Claude API error: {e}, falling back to Google")
            gt = GoogleTranslator(source='fr', target='en')
            for t in chunk:
                if t not in translations:
                    try:
                        translations[t] = gt.translate(t) or t
                    except Exception:
                        translations[t] = t

    # Fill any missing
    for t in texts:
        if t not in translations:
            translations[t] = t

    return translations


# ─────────────────────────────────────────────────────────────
# Main translation function
# ─────────────────────────────────────────────────────────────
def translate_pdf(input_path: str, output_dir: str, use_claude: bool = False,
                  use_vision: bool = False, api_key: str = None,
                  progress_callback=None) -> dict:
    """
    Translate a French HVAC PDF to English.

    Modes:
    - Google Translate: text layer only, free
    - Claude Text: text layer only, better HVAC terms
    - Claude Vision: reads entire page as image, catches ALL text including
      text baked into images, vector-drawn text, annotations, etc.
    """
    doc = fitz.open(input_path)
    total_pages = doc.page_count
    base_name = Path(input_path).stem

    os.makedirs(output_dir, exist_ok=True)
    pdf_output_path = os.path.join(output_dir, f"{base_name}_EN.pdf")
    docx_output_path = os.path.join(output_dir, f"{base_name}_EN.docx")

    # ── Phase 1: Extract all text spans from PDF text layer ──
    if progress_callback:
        progress_callback(0, total_pages, "Extracting text from all pages...")

    all_page_spans = []
    unique_texts = set()

    for page_num in range(total_pages):
        page = doc[page_num]
        page_dict = page.get_text("dict")
        page_spans = []

        for block in page_dict["blocks"]:
            if block["type"] != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    text = span["text"].strip()
                    if text:
                        unique_texts.add(text)
                        page_spans.append({
                            "text": text,
                            "bbox": span["bbox"],
                            "font": span["font"],
                            "size": span["size"],
                            "color": span["color"],
                            "origin": span.get("origin", (span["bbox"][0], span["bbox"][3])),
                        })
        all_page_spans.append(page_spans)

    # ── Phase 2: Vision analysis (if enabled) ──
    all_page_unmatched = [[] for _ in range(total_pages)]
    vision_texts_found = 0
    image_only_texts = 0

    if use_vision and api_key:
        from vision_engine import (
            render_page_image, analyze_page_with_vision,
            match_vision_to_text_layer, apply_hvac_overrides,
        )

        for page_num in range(total_pages):
            if progress_callback:
                progress_callback(page_num + 1, total_pages,
                                  f"Vision analyzing page {page_num + 1}/{total_pages}...")

            page = doc[page_num]

            try:
                img_bytes, actual_dpi = render_page_image(page)
                vision_blocks = analyze_page_with_vision(
                    img_bytes, api_key, page.rect.width, page.rect.height
                )
                vision_blocks = apply_hvac_overrides(vision_blocks, HVAC_DICT)
                vision_texts_found += len(vision_blocks)

                # Match vision results to text layer spans
                matched, unmatched = match_vision_to_text_layer(
                    vision_blocks, all_page_spans[page_num]
                )

                # Override text-layer translations with vision translations
                for vblock, span_info in matched:
                    span_info["translated"] = vblock.english

                all_page_unmatched[page_num] = unmatched
                image_only_texts += len(unmatched)

            except Exception as e:
                print(f"Vision failed on page {page_num + 1}: {e}, using text-layer only")

    # ── Phase 3: Translate remaining text-layer spans ──
    # For vision mode, only translate spans that weren't matched by vision
    spans_needing_translation = set()
    for page_spans in all_page_spans:
        for span_info in page_spans:
            if "translated" not in span_info:
                spans_needing_translation.add(span_info["text"])

    if spans_needing_translation:
        if progress_callback:
            progress_callback(0, total_pages,
                              f"Translating {len(spans_needing_translation)} remaining text segments...")

        translate_list = list(spans_needing_translation)
        if use_claude and api_key and not use_vision:
            translations = batch_translate_claude(translate_list, api_key)
        else:
            translations = batch_translate_google(translate_list)
    else:
        translations = {}

    # ── Phase 4: Two-pass PDF modification per page ──
    if progress_callback:
        progress_callback(0, total_pages, "Building translated PDF...")

    for page_num in range(total_pages):
        if progress_callback:
            progress_callback(page_num + 1, total_pages,
                              f"Writing page {page_num + 1}/{total_pages}...")

        page = doc[page_num]
        spans = all_page_spans[page_num]

        # Fill in translations for spans not handled by vision
        for span_info in spans:
            if "translated" not in span_info:
                original = span_info["text"]
                span_info["translated"] = translations.get(original, original)

        if not spans and not all_page_unmatched[page_num]:
            continue

        # ── Sample background colors (before any modification) ──
        bg_pixmap = page.get_pixmap(dpi=72)

        for span_info in spans:
            span_info["bg_color"] = sample_background_color(
                bg_pixmap, page.rect, span_info["bbox"]
            )

        # Also sample bg for vision-only text blocks
        unmatched_bg = {}
        for i, vblock in enumerate(all_page_unmatched[page_num]):
            unmatched_bg[i] = sample_background_color(
                bg_pixmap, page.rect, vblock.bbox_pts
            )

        bg_pixmap = None  # free memory

        # ── Pass 1: Remove original text ──
        # For pages with many spans, redaction is extremely slow (O(n²)).
        # Use a pixmap overlay approach for heavy pages instead.
        REDACT_THRESHOLD = 2000

        if len(spans) + len(all_page_unmatched[page_num]) > REDACT_THRESHOLD:
            # Heavy page: render to image, replace page content, write text on top.
            # This is O(1) regardless of span count.
            hires_pix = page.get_pixmap(dpi=300)
            page.clean_contents()
            page.insert_image(page.rect, pixmap=hires_pix)
            hires_pix = None
        else:
            # Normal page: precise per-span redaction preserves vector graphics
            for span_info in spans:
                rect = fitz.Rect(span_info["bbox"])
                expanded = fitz.Rect(
                    rect.x0 - 0.3,
                    rect.y0 - 0.3,
                    rect.x1 + 0.3,
                    rect.y1 + 0.3,
                )
                page.add_redact_annot(
                    expanded,
                    text="",
                    fill=span_info["bg_color"],
                )

            # Also redact vision-only text (text found in images)
            for i, vblock in enumerate(all_page_unmatched[page_num]):
                rect = fitz.Rect(vblock.bbox_pts)
                expanded = fitz.Rect(
                    rect.x0 - 1,
                    rect.y0 - 1,
                    rect.x1 + 1,
                    rect.y1 + 1,
                )
                page.add_redact_annot(
                    expanded,
                    text="",
                    fill=unmatched_bg.get(i, (1, 1, 1)),
                )

            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)

        # ── Pass 2: Write translated text at exact positions ──
        is_rotated = page.rotation in (90, 270)
        text_rotate = page.rotation

        if not is_rotated:
            # ── Fast path: TextWriter for non-rotated pages ──
            color_groups = defaultdict(list)
            for span_info in spans:
                color_int = span_info["color"]
                r = ((color_int >> 16) & 0xFF) / 255.0
                g = ((color_int >> 8) & 0xFF) / 255.0
                b = (color_int & 0xFF) / 255.0
                color_key = (round(r, 3), round(g, 3), round(b, 3))
                span_info["rgb"] = color_key
                color_groups[color_key].append(span_info)

            for color, group_spans in color_groups.items():
                tw = fitz.TextWriter(page.rect, color=color)
                for span_info in group_spans:
                    translated = span_info["translated"]
                    font_name = get_font_name(span_info["font"])
                    font_size = span_info["size"]

                    original_width = span_info["bbox"][2] - span_info["bbox"][0]
                    try:
                        translated_width = fitz.get_text_length(
                            translated, fontname=font_name, fontsize=font_size
                        )
                    except Exception:
                        translated_width = len(translated) * font_size * 0.5

                    if translated_width > original_width * 1.1 and original_width > 0:
                        ratio = original_width / translated_width
                        font_size = max(font_size * ratio, font_size * 0.55)

                    origin = fitz.Point(span_info["origin"][0], span_info["origin"][1])
                    try:
                        tw.append(origin, translated, fontsize=font_size,
                                  font=fitz.Font(font_name))
                    except Exception:
                        try:
                            tw.append(origin, translated, fontsize=font_size,
                                      font=fitz.Font("helv"))
                        except Exception:
                            pass
                tw.write_text(page)
        else:
            # ── Rotated pages: use insert_text with rotation ──
            for span_info in spans:
                translated = span_info["translated"]
                font_name = get_font_name(span_info["font"])
                font_size = span_info["size"]

                color_int = span_info["color"]
                r = ((color_int >> 16) & 0xFF) / 255.0
                g = ((color_int >> 8) & 0xFF) / 255.0
                b = (color_int & 0xFF) / 255.0

                # For rotated pages, text flows along the bbox height dimension
                original_extent = span_info["bbox"][3] - span_info["bbox"][1]
                try:
                    translated_extent = fitz.get_text_length(
                        translated, fontname=font_name, fontsize=font_size
                    )
                except Exception:
                    translated_extent = len(translated) * font_size * 0.5

                if translated_extent > original_extent * 1.1 and original_extent > 0:
                    ratio = original_extent / translated_extent
                    font_size = max(font_size * ratio, font_size * 0.55)

                origin = fitz.Point(span_info["origin"][0], span_info["origin"][1])
                try:
                    page.insert_text(
                        origin, translated,
                        fontsize=font_size, fontname=font_name,
                        color=(r, g, b), rotate=text_rotate,
                    )
                except Exception:
                    try:
                        page.insert_text(
                            origin, translated,
                            fontsize=font_size, fontname="helv",
                            color=(r, g, b), rotate=text_rotate,
                        )
                    except Exception:
                        pass

        # ── Pass 3: Write vision-only translated text (from images) ──
        for vblock in all_page_unmatched[page_num]:
            rect = fitz.Rect(vblock.bbox_pts)

            if is_rotated:
                font_size = max((rect.x1 - rect.x0) * 0.75, 4)
                original_extent = rect.y1 - rect.y0
            else:
                font_size = max((rect.y1 - rect.y0) * 0.75, 4)
                original_extent = rect.x1 - rect.x0

            font_size = min(font_size, 24)

            try:
                est_width = fitz.get_text_length(
                    vblock.english, fontname="helv", fontsize=font_size
                )
            except Exception:
                est_width = len(vblock.english) * font_size * 0.5

            if est_width > original_extent * 1.1 and original_extent > 0:
                ratio = original_extent / est_width
                font_size = max(font_size * ratio, font_size * 0.5)

            origin = fitz.Point(rect.x0, rect.y1 - (rect.height * 0.2))
            if not is_rotated:
                try:
                    tw_v = fitz.TextWriter(page.rect, color=(0, 0, 0))
                    tw_v.append(origin, vblock.english,
                                fontsize=font_size, font=fitz.Font("helv"))
                    tw_v.write_text(page)
                except Exception:
                    pass
            else:
                try:
                    page.insert_text(
                        origin, vblock.english,
                        fontsize=font_size, fontname="helv",
                        color=(0, 0, 0), rotate=text_rotate,
                    )
                except Exception:
                    pass

    # Save translated PDF
    doc.save(pdf_output_path, garbage=4, deflate=True)

    # ── Phase 4: Create DOCX ──
    if progress_callback:
        progress_callback(total_pages, total_pages, "Creating Word document...")

    translated_doc = fitz.open(pdf_output_path)
    create_docx(translated_doc, docx_output_path)
    translated_doc.close()
    doc.close()

    # Count all translations (text layer + vision)
    all_translations = dict(translations)
    for page_spans in all_page_spans:
        for span_info in page_spans:
            if "translated" in span_info:
                all_translations[span_info["text"]] = span_info["translated"]

    return {
        "pdf_path": pdf_output_path,
        "docx_path": docx_output_path,
        "pages": total_pages,
        "texts_translated": sum(1 for k, v in all_translations.items() if k != v),
        "total_texts": len(all_translations) + image_only_texts,
        "vision_texts_found": vision_texts_found,
        "image_only_texts": image_only_texts,
    }


# ─────────────────────────────────────────────────────────────
# DOCX generation
# ─────────────────────────────────────────────────────────────
def create_docx(translated_doc, output_path):
    """Create a Word document from the translated PDF pages."""
    word_doc = Document()

    for page_num in range(translated_doc.page_count):
        page = translated_doc[page_num]

        section = word_doc.sections[-1] if page_num == 0 else word_doc.add_section()
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Cm(42)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(1)
        section.right_margin = Cm(1)
        section.top_margin = Cm(1)
        section.bottom_margin = Cm(1)

        # Render at 4x for crisp output (288 DPI)
        mat = fitz.Matrix(4, 4)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_path = output_path.replace('.docx', f'_page_{page_num + 1}.png')
        pix.save(img_path)

        paragraph = word_doc.add_paragraph()
        run = paragraph.add_run()
        run.add_picture(img_path, width=Cm(40))

        try:
            os.remove(img_path)
        except Exception:
            pass

    word_doc.save(output_path)
