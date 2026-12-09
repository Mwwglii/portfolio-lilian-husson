#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Mise à jour Excel + Word E5 + export données portfolio (source = Drive)."""

from __future__ import annotations

import csv
import json
import shutil
from copy import copy
from datetime import datetime
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from openpyxl.styles import Alignment, Border, Font, Side

E5 = Path(r"G:\Mon Drive\E5_HUSSON_Lilian")
XLSX = E5 / "E5_LILIAN_HUSSON_tableau de synthese.xlsx"
DOCX = E5 / "HL_justification des compétences.docx"
PORTFOLIO = Path(r"G:\Mon Drive\Portfolio\portfolio-lilian-husson-editing")
DATA = PORTFOLIO / "data"
BACKUP = E5 / f"_BACKUP_avant_maj_{datetime.now():%Y%m%d_%H%M%S}"

# Liens Drive (dossiers officiels sous E5_HUSSON_Lilian)
DRIVE = {
    "e5": "https://drive.google.com/drive/folders/1WbTIWlBLVvBh6a9S-PhfwwDZctsPsFMW",
    "cr": "https://drive.google.com/drive/folders/1vlMNON5qce0yYpDgDN6TgsBciISey3gt",
    "p1": "https://drive.google.com/drive/folders/12_ZSN6XQwWasWJ7Nr2e0rX4VaOrcuO_v",
    "p2": "https://drive.google.com/drive/folders/1ccDhVzXbb8VjA8V8vPhkC9x53WO1rGGB",
    "p3_comm": "https://drive.google.com/drive/folders/15xwjHHwSfgW5Cpsl9vER_9T_I9OiqQ63",
    "p4_w2016_folder": "https://drive.google.com/drive/folders/1lRV3hb5JsFANmjmut5uYwKc48uOBpJxw",
    "w2016": "https://drive.google.com/drive/folders/1G4PNpZdykZWX7An-HXqtFD00fyJLsiSt",
    "p5": "https://drive.google.com/drive/folders/1Muhmh6afyHdC90zJ7c-cgHoQuS_WXmF4",
    "p6": "https://drive.google.com/drive/folders/1TFdaTZoNAexDpA8kgrnMXki3aVyheBU_",
    "p7": "https://drive.google.com/drive/folders/17WAex4Qvo7R8Od-zvvIGAXOtIdilCukl",
    "silvia": "https://drive.google.com/drive/folders/1mTsPb6ZSSJSSdJ7LQbi045KO5JrFsqyu",
    "p21": "https://drive.google.com/drive/folders/1mB3Fj-F-RCj3Zf1oM5P_elVBQ6dsjs5c",
    "p22": "https://drive.google.com/drive/folders/1eLHkrJiPylMnnd3xViCMsJaZo_oYvGrL",
    "p23": "https://drive.google.com/drive/folders/1c1ION88Ez2j2e3sHFbYZx5IWsAwH-AjE",
    "p24": "https://drive.google.com/drive/folders/1zx0rKgqyY2S_Sie9FzVfinolNYTd1gBM",
    "hsrp": "https://drive.google.com/drive/folders/1HuoMUarA13Actv0wAdWQ0_Pe-Lddngex",
    "dhcp": "https://drive.google.com/drive/folders/1e6Zq4RBXeoAdZXtdPMoSGU5vW8xxQEZn",
    "acl": "https://drive.google.com/drive/folders/1tBH9_1utlbUd1KoR5KpNIW0Khw4oupjP",
    "semaine9": "https://drive.google.com/drive/folders/1dHAU9aHQbM8lGhk4g7iB5BJZgE4Q_0Se",
    "xlsx": "https://drive.google.com/file/d/1tb91QzqJWElj8__tYLRm6tg841m2AMBy/view",
    "justif": "https://drive.google.com/file/d/1gkrcbSNAAK-e2l70yymBbyKlur6SqUep/view",
}

# Compétences E5 (Bloc 1) — colonnes 3..8
# 3 patrimoine | 4 incidents | 5 présence ligne | 6 projet | 7 service | 8 dev pro
COMP_KEYS = [
    "patrimoine",
    "incidents",
    "presence_ligne",
    "projet",
    "service",
    "dev_pro",
]

# Lignes Excel existantes à conserver + nouvelles (ordre formation)
# Présence en ligne : volontairement vide (non justifiée par les CR SISR)
REALISATIONS = [
    {
        "titre": "Projet 1 : installation et configuration du poste de travail",
        "periode": "03/09/2025 au 03/09/2025",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p1"],
        "tech": ["Windows 10", "Proxy", "msinfo32", "Hyper-V (présence)"],
        "resume": "Installation/configuration d'un poste (proxy, comptes, session, inventaire matériel).",
        "folder": "Projet1 - poste de travail",
    },
    {
        "titre": "Projet 2 : Installation de VM et de systèmes d'exploitation",
        "periode": "15/09/2025 au 17/09/2025",
        "marks": ("X", "X", "", "", "X", "X"),
        "drive": DRIVE["p2"],
        "tech": ["Hyper-V", "Windows 10", "Commutateur virtuel"],
        "resume": "Activation Hyper-V, commutateur interne, installation d'une VM Windows 10.",
        "folder": "Projet2 - VM et systemes",
    },
    {
        "titre": "Projet 3 : Mise en place et administration W2016",
        "periode": "03/12/2025 au 03/12/2025",
        "marks": ("X", "X", "", "", "X", "X"),
        "drive": DRIVE["p4_w2016_folder"],
        "tech": ["Hyper-V", "Windows Server 2016", "AD DS", "DNS", "DHCP", "Partages"],
        "resume": "Installation serveur W2016, rôles AD/DNS/DHCP/partages et gestion des droits.",
        "folder": "Projet4 - commutation (CR W2016) / Projet W2016",
        "note": "Le dossier Drive 'Projet4 - commutation' contient le CR W2016 ; dossier PDF dédié aussi disponible.",
    },
    {
        "titre": "Projet 4 : Concepts et configuration de base de la commutation",
        "periode": "05/03/2026 au 05/03/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p3_comm"],
        "tech": ["Cisco Catalyst 2960 / SG300", "PuTTY", "TFTP", "CLI Cisco"],
        "resume": "Initialisation, sécurisation et documentation de commutateurs Cisco (console PuTTY).",
        "folder": "Projet3 - commutation",
    },
    {
        "titre": "Projet 5 : VLAN inter-commutateur",
        "periode": "26/03/2026 au 26/03/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p5"],
        "tech": ["VLAN", "802.1Q", "Trunk", "Cisco IOS"],
        "resume": "Création de VLAN, trunks 802.1Q et vérification de la segmentation logique.",
        "folder": "Projet5 - VLAN inter-commutateurs",
    },
    {
        "titre": "Projet 6 : Routage InterVlan",
        "periode": "02/04/2026 au 02/04/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p6"],
        "tech": ["Router-on-a-stick", "Sous-interfaces", "802.1Q", "Cisco"],
        "resume": "Routage inter-VLAN (router-on-a-stick) et tests de connectivité entre VLAN.",
        "folder": "Projet6 - routage InterVLAN",
    },
    {
        "titre": "Projet 7 : OCS_GLPI",
        "periode": "semaines 20-21 (2026)",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p7"],
        "tech": ["OCS Inventory", "GLPI", "Agents Windows", "ITSM"],
        "resume": "Inventaire parc avec OCS, découverte GLPI et logique de gestion d'incidents.",
        "folder": "Projet 7 OCS GLPI",
    },
    {
        "titre": "Projet Silvia : maquettage d'infrastructure réseau (Packet Tracer)",
        "periode": "16/09/2026 au 05/10/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["silvia"],
        "tech": ["Cisco Packet Tracer", "VLAN", "Routage", "Adressage IPv4"],
        "resume": "Maquette complète Packet Tracer (îlots, adressage, commutation/routage) et compte rendu.",
        "folder": "SEMAINE3 et 4 Routage / Projet Silvia",
    },
    {
        "titre": "Projet 21 : redondance STP et agrégation LACP",
        "periode": "02/09/2026 au 11/09/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p21"],
        "tech": ["RSTP/STP", "LACP", "Cisco SG300", "HP", "Baie Hyper-V"],
        "resume": "Mise en place STP/RSTP et LACP sur commutateurs physiques pour éviter les boucles et agréger les liens.",
        "folder": "HL_Projet21",
    },
    {
        "titre": "Suite Projet 21 : haute disponibilité HSRP et routage RIP v2",
        "periode": "30/09/2026 au 30/09/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["hsrp"],
        "tech": ["HSRP", "RIPv2", "Cisco 1700", "VLAN", "ip helper-address"],
        "resume": "Passerelle redondante HSRP (.254) sur plusieurs VLAN et routage RIP v2 entre deux routeurs.",
        "folder": "SEMAINE5 et 6 hsrp rip wlan",
    },
    {
        "titre": "Projet 22 : Active Directory, OU, utilisateurs PowerShell et GPO",
        "periode": "11/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p22"],
        "tech": ["Windows Server 2016", "AD DS", "PowerShell", "GPO", "NTFS", "DNS"],
        "resume": "2e DC ecole.ni, OU Marseille, import utilisateurs CSV/PowerShell, partages NTFS et GPO redirection Documents.",
        "folder": "HL_Projet 22",
    },
    {
        "titre": "Projet 23 : serveur web sécurisé (Linux / DNS / Apache / HTTPS)",
        "periode": "11/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p23"],
        "tech": ["Debian", "Hyper-V", "DNS", "Apache", "MySQL/MariaDB", "HTTPS", "PHP"],
        "resume": "Déploiement d'un serveur Linux (serwebsecu) : DNS, vhosts web, SGBD et HTTPS d'après documentation.",
        "folder": "HL_Projet23 / SEMAINE9 Serveur web securise",
    },
    {
        "titre": "Projet 24 : supervision réseau SNMP / PRTG / iReasoning",
        "periode": "02/12/2026 au 08/12/2026",
        "marks": ("X", "X", "", "X", "X", "X"),
        "drive": DRIVE["p24"],
        "tech": ["PRTG", "iReasoning MIB Browser", "SNMP", "Hyper-V", "Cisco SF300/SF350"],
        "resume": "Supervision Ping/SNMP (serveur + switch S12), diagnostic VLAN 99 ; périmètre multi-équipements partiellement limité.",
        "folder": "HL_Projet24",
    },
]

STAGE = {
    "titre": "Stage 1 : Help Desk / support - Républicain Lorrain (Woippy)",
    "periode": "11/05/2026 au 12/06/2026",
    "marks": ("X", "X", "", "", "X", "X"),
    "drive": "https://drive.google.com/drive/folders/1WbTIWlBLVvBh6a9S-PhfwwDZctsPsFMW",
    "tech": ["Help Desk", "Support utilisateurs", "Parc informatique"],
    "resume": "Stage support / help desk : cycle incident, procédures, découverte du parc réel.",
    "folder": "E5_HUSSON_LILIAN_Stages",
}

# Non inscrits au tableau (pas de CR personnel suffisant) — signalés dans le bilan
NON_RETENUS = [
    {
        "nom": "SEMAINE DHCP - relais",
        "raison": "Dossier de cours/labs Packet Tracer et TP complétés, mais pas de compte-rendu personnel structuré type E5 comparable aux autres projets.",
        "drive": DRIVE["dhcp"],
    },
    {
        "nom": "SEMAINE6 et 7 acl DS1",
        "raison": "Nombreux labs/Packet Tracer ACL réalisés ; pas de CR personnel dédié pour justifier une ligne de réalisation E5 autonome.",
        "drive": DRIVE["acl"],
    },
]


def backup() -> None:
    BACKUP.mkdir(parents=True, exist_ok=True)
    shutil.copy2(XLSX, BACKUP / XLSX.name)
    shutil.copy2(DOCX, BACKUP / DOCX.name)
    print("BACKUP", BACKUP)


def copy_row_style(ws, src_row: int, dst_row: int) -> None:
    for col in range(1, 9):
        s = ws.cell(src_row, col)
        d = ws.cell(dst_row, col)
        if s.has_style:
            d.font = copy(s.font)
            d.border = copy(s.border)
            d.fill = copy(s.fill)
            d.number_format = s.number_format
            d.protection = copy(s.protection)
            d.alignment = copy(s.alignment)
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height or 39.75


def update_excel() -> None:
    wb = openpyxl.load_workbook(XLSX)
    ws = wb.active

    # URL portfolio déjà présente en A5
    ws["A5"] = "Adresse URL du portfolio : https://mwwglii.github.io/portfolio-lilian-husson/"

    # Défusionner zones à reconstruire
    to_unmerge = []
    for m in ws.merged_cells.ranges:
        s = str(m)
        if s in {"A8:H8", "A18:H18", "A22:H22"}:
            to_unmerge.append(s)
    for s in to_unmerge:
        ws.unmerge_cells(s)

    # Effacer anciennes lignes projets / stage (9..25)
    for r in range(9, 30):
        for c in range(1, 9):
            ws.cell(r, c).value = None

    # En-tête formation
    ws.merge_cells("A8:H8")
    ws["A8"] = "Réalisation en cours de formation\n\n"
    copy_row_style(ws, 9, 8) if False else None

    thin = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    align = Alignment(wrap_text=True, vertical="center")

    row = 9
    for proj in REALISATIONS:
        ws.cell(row, 1).value = proj["titre"]
        ws.cell(row, 2).value = proj["periode"]
        for i, mark in enumerate(proj["marks"]):
            ws.cell(row, 3 + i).value = mark
        for c in range(1, 9):
            cell = ws.cell(row, c)
            cell.alignment = align
            cell.border = thin
            cell.font = Font(name="Calibri", size=11)
        ws.row_dimensions[row].height = 39.75
        row += 1

    # Section stage 1re année
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.cell(row, 1).value = "Réalisations en milieu professionnel en cours de première année"
    ws.cell(row, 1).font = Font(name="Calibri", size=11, bold=True)
    ws.cell(row, 1).alignment = align
    row += 1

    ws.cell(row, 1).value = STAGE["titre"]
    ws.cell(row, 2).value = STAGE["periode"]
    for i, mark in enumerate(STAGE["marks"]):
        ws.cell(row, 3 + i).value = mark
    for c in range(1, 9):
        cell = ws.cell(row, c)
        cell.alignment = align
        cell.border = thin
        cell.font = Font(name="Calibri", size=11)
    ws.row_dimensions[row].height = 39.75
    row += 2

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.cell(row, 1).value = "Réalisations en milieu professionnel en cours de seconde année"
    ws.cell(row, 1).font = Font(name="Calibri", size=11, bold=True)
    ws.cell(row, 1).alignment = align

    wb.save(XLSX)
    print("Excel OK ->", XLSX, "lignes projets:", len(REALISATIONS))


def update_word() -> None:
    doc = Document()

    doc.add_heading("Justification des compétences – Épreuve E5 (Bloc 1)", level=1)
    p = doc.add_paragraph(
        "Nom : Husson Lilian | Option : SISR | Lycée Robert-Schuman, Metz | Session 2027"
    )
    doc.add_paragraph(
        "Justifications basées sur mes comptes rendus et dossiers de projets présents dans le Drive E5 "
        "(E5_HUSSON_LILIAN_CR_Projet). Les dossiers de cours/labs sans compte rendu personnel structuré "
        "(notamment DHCP-relais et ACL) sont signalés mais non utilisés comme réalisations autonomes."
    )
    doc.add_paragraph(
        "Compétence non acquise / non cochée : « Développer la présence en ligne de l’organisation » — "
        "aucune réalisation SISR de mes CR ne justifie suffisamment cette compétence transversale "
        "(pas de valorisation média / référencement / site organisationnel public)."
    )

    # 1 Patrimoine
    doc.add_heading("1. Gérer le patrimoine informatique", level=2)
    doc.add_paragraph(
        "Sous-compétences : recenser les ressources ; normes/standards ; habilitations ; "
        "continuité de service ; sauvegardes ; règles d’usage."
    )

    blocks_patrimoine = [
        (
            "Projet 1 – Poste de travail",
            "J’ai inventorié la configuration matérielle du poste (msinfo32 : RAM, CPU), configuré le proxy, "
            "sécurisé le compte administrateur et créé une session utilisateur conforme aux règles du lycée. "
            "Ces manipulations m’ont permis de recenser une ressource numérique et de la mettre en conformité.",
        ),
        (
            "Projet 2 – VM et systèmes",
            "J’ai vérifié les prérequis Hyper-V, activé la virtualisation, créé un commutateur virtuel interne "
            "et installé une VM Windows 10 de référence. J’ai ainsi géré un patrimoine virtualisé (hôte + VM + réseau virtuel).",
        ),
        (
            "Projet 3 – Windows Server 2016",
            "J’ai installé Windows Server 2016 sous Hyper-V et mis en place des rôles (AD, DNS, DHCP, partages) "
            "ainsi que des comptes avec droits. Cela constitue un patrimoine serveur et un socle d’habilitations.",
        ),
        (
            "Projet 4 – Commutation",
            "J’ai documenté les commutateurs Cisco (Catalyst/SG), établi la console PuTTY, initialisé et sécurisé "
            "les équipements, puis travaillé la sauvegarde de configuration. J’ai appliqué le cycle de vie du patrimoine réseau.",
        ),
        (
            "Projets 5 et 6 – VLAN / InterVLAN",
            "J’ai organisé le réseau en VLAN, configuré des trunks 802.1Q et le routage inter-VLAN (router-on-a-stick). "
            "J’ai vérifié la continuité de service entre segments logiques.",
        ),
        (
            "Projet 7 – OCS / GLPI",
            "J’ai déployé/exploité OCS Inventory (agents) pour un inventaire centralisé du parc et découvert GLPI "
            "dans une logique ITSM. Le recensement matériel/logiciel du patrimoine a été le cœur de ce projet.",
        ),
        (
            "Projet Silvia – Packet Tracer",
            "J’ai maquetté une infrastructure complète (adressage, commutation, routage) sous Packet Tracer "
            "et documenté les ressources réseau du contexte Silvia.",
        ),
        (
            "Projet 21 / suite HSRP-RIP",
            "J’ai mis en œuvre STP/RSTP, LACP puis HSRP et RIP v2 pour assurer redondance et disponibilité. "
            "La continuité du service réseau fait partie de la gestion du patrimoine d’infrastructure.",
        ),
        (
            "Projet 22 – AD / GPO",
            "J’ai promu un second contrôleur de domaine ecole.ni, structuré les OU (Marseille), automatisé "
            "la création d’utilisateurs (PowerShell/CSV), configuré partages NTFS et GPO de redirection Documents.",
        ),
        (
            "Projet 23 – Serveur web sécurisé",
            "J’ai déployé une VM Debian (DNS, Apache, SGBD, HTTPS) : nouveaux éléments de patrimoine applicatif "
            "et services associés, d’après la documentation fournie.",
        ),
        (
            "Projet 24 – Supervision",
            "J’ai mis en place une supervision (iReasoning, PRTG, SNMP) pour surveiller disponibilité et trafic "
            "d’équipements du labo, ce qui contribue au suivi du patrimoine réseau.",
        ),
        (
            "Stage 1 – Républicain Lorrain",
            "J’ai découvert un parc réel et les procédures d’accès/sauvegarde du service informatique en contexte professionnel.",
        ),
    ]
    for title, text in blocks_patrimoine:
        doc.add_heading(title, level=3)
        doc.add_paragraph(text)

    # 2 Incidents
    doc.add_heading("2. Répondre aux incidents et aux demandes d’assistance et d’évolution", level=2)
    doc.add_paragraph(
        "Sous-compétences : collecter/suivre/orienter ; traiter des demandes réseau/système/applicatives."
    )
    incidents = [
        (
            "Projets 1 à 7",
            "J’ai traité des incidents de formation : proxy, comptes, Hyper-V, console PuTTY, VLAN/trunks, "
            "connectivité InterVLAN, inventaire OCS/GLPI et logique de tickets/incidents.",
        ),
        (
            "Silvia / Projet 21 / HSRP-RIP",
            "J’ai diagnostiqué des problèmes de connectivité Packet Tracer, des boucles/états STP, "
            "des bascules HSRP et vérifié les tables RIP pour rétablir le service.",
        ),
        (
            "Projet 22",
            "J’ai résolu des problèmes DNS/AD, de jonction de domaine, de droits NTFS et validé l’accès "
            "depuis un client Windows 10.",
        ),
        (
            "Projet 24",
            "J’ai diagnostiqué un incident de joignabilité sur le VLAN 99 (management) lié à la config Hyper-V / dual-NIC, "
            "en m’appuyant sur ping et SNMP.",
        ),
        (
            "Stage 1",
            "En help desk, j’ai observé et participé au cycle incident : collecte, diagnostic, résolution, vérification.",
        ),
    ]
    for title, text in incidents:
        doc.add_heading(title, level=3)
        doc.add_paragraph(text)

    # 3 Présence ligne
    doc.add_heading("3. Développer la présence en ligne de l’organisation", level=2)
    doc.add_paragraph(
        "Non travaillée de façon significative dans mes comptes rendus SISR. Non cochée dans le tableau de synthèse. "
        "Le Projet 23 (serveur web) reste un déploiement technique de service, sans valorisation média ni "
        "référencement de services en ligne de l’organisation."
    )

    # 4 Projet
    doc.add_heading("4. Travailler en mode projet", level=2)
    doc.add_paragraph(
        "Sous-compétences : analyser objectifs ; planifier ; suivre et analyser les écarts."
    )
    doc.add_paragraph(
        "J’ai travaillé en mode projet dès que les comptes rendus documentent objectifs, répartition des tâches "
        "et validation : Projet 1 (binôme), projets commutation/VLAN/InterVLAN/OCS, Projet Silvia, Projet 21 "
        "(équipe STP/LACP), Projet 22 (étapes AD/GPO/scripts), Projet 23 et Projet 24 (répartition avec Timéo, "
        "suivi d’avancement et limites de périmètre)."
    )

    # 5 Service
    doc.add_heading("5. Mettre à disposition des utilisateurs un service informatique", level=2)
    doc.add_paragraph(
        "Sous-compétences : tests d’intégration/acceptation ; déployer ; accompagner."
    )
    doc.add_paragraph(
        "J’ai mis à disposition des services testés : poste prêt à l’emploi (P1), VM de formation (P2), "
        "services AD/DNS/DHCP (W2016 / P22), commutation/VLAN/InterVLAN (P3–P6), inventaire OCS (P7), "
        "redondance/disponibilité (P21 / HSRP), serveur web (P23) et supervision (P24). "
        "Chaque CR comporte des tests (ping, bascule, login domaine, HTTPS, capteurs PRTG, etc.)."
    )
    doc.add_paragraph(
        "En stage, j’ai accompagné des utilisateurs via le support et la mise à disposition de services."
    )

    # 6 Dev pro
    doc.add_heading("6. Organiser son développement professionnel", level=2)
    doc.add_paragraph(
        "J’ai organisé mon autoformation et ma veille via la documentation Cisco/CCNA, Hyper-V, OCS/GLPI, "
        "PowerShell/AD, Linux/Apache et SNMP/PRTG. Le stage Help Desk a confirmé mon orientation SISR "
        "et enrichi mon identité professionnelle."
    )

    doc.add_heading("Annexe – Comptes rendus retenus (Drive E5)", level=2)
    doc.add_paragraph(
        "Projet1 Compte-rendu ; Projet2 Compte-rendu ; Projet3 Compte-rendu (commutation) ; "
        "Compte-rendu Projet4 (W2016) ; Projet5 VLAN FINI ; Projet6 InterVLAN ; Projet7 OCS_GLPI ; "
        "Compte rendu Packet Tracer Silvia ; Projet 21.docx ; Compte rendu HSRP RIP v2 ; "
        "Compte_rendu_Projet22 ; HL_Projet23 ; HL_Projet24."
    )
    doc.add_paragraph(f"Dossier projets : {DRIVE['cr']}")
    doc.add_paragraph(f"Tableau de synthèse : {DRIVE['xlsx']}")

    doc.add_heading("Éléments non retenus comme réalisations E5 autonomes", level=2)
    for item in NON_RETENUS:
        doc.add_paragraph(f"{item['nom']} — {item['raison']} Lien : {item['drive']}")

    doc.save(DOCX)
    print("Word OK ->", DOCX)


def export_portfolio_data() -> None:
    DATA.mkdir(parents=True, exist_ok=True)

    # CSV synchronisé depuis Excel (source de vérité pour le tableau portfolio)
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb.active
    csv_path = DATA / "tableau_synthese.csv"
    with csv_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(
            [
                "realisation",
                "periode",
                "gerer_patrimoine",
                "repondre_incidents",
                "presence_ligne",
                "mode_projet",
                "mettre_service",
                "dev_professionnel",
            ]
        )
        for r in range(1, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if not a:
                continue
            text = str(a).strip()
            if text.startswith("Projet") or text.startswith("Stage") or text.startswith("Suite"):
                w.writerow(
                    [
                        text,
                        ws.cell(r, 2).value or "",
                        ws.cell(r, 3).value or "",
                        ws.cell(r, 4).value or "",
                        ws.cell(r, 5).value or "",
                        ws.cell(r, 6).value or "",
                        ws.cell(r, 7).value or "",
                        ws.cell(r, 8).value or "",
                    ]
                )

    projects = []
    for i, proj in enumerate(REALISATIONS + [STAGE], start=1):
        comps = [COMP_KEYS[j] for j, m in enumerate(proj["marks"]) if m == "X"]
        projects.append(
            {
                "id": f"p{i}",
                "titre": proj["titre"],
                "periode": proj["periode"],
                "resume": proj["resume"],
                "technologies": proj["tech"],
                "competences": comps,
                "drive": proj["drive"],
                "folder": proj.get("folder", ""),
            }
        )

    payload = {
        "updated": datetime.now().isoformat(timespec="seconds"),
        "source_excel": str(XLSX),
        "source_excel_drive": DRIVE["xlsx"],
        "portfolio_url": "https://mwwglii.github.io/portfolio-lilian-husson/",
        "competences_labels": {
            "patrimoine": "Gérer le patrimoine informatique",
            "incidents": "Répondre aux incidents et aux demandes d’assistance et d’évolution",
            "presence_ligne": "Développer la présence en ligne de l’organisation",
            "projet": "Travailler en mode projet",
            "service": "Mettre à disposition des utilisateurs un service informatique",
            "dev_pro": "Organiser son développement professionnel",
        },
        "projects": projects,
        "non_retenus": NON_RETENUS,
    }
    (DATA / "projets.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    # meta sync
    (DATA / "SYNC.md").write_text(
        """# Synchronisation tableau de compétences

## Source de vérité
Fichier Excel Drive :
`E5_HUSSON_Lilian/E5_LILIAN_HUSSON_tableau de synthese.xlsx`

## Publication portfolio
Le fichier `data/tableau_synthese.csv` est **généré depuis l’Excel**.
Le portfolio le charge dynamiquement (`js/competences.js`).

## Mettre à jour après une modification Excel
Sur le PC (Drive monté), exécuter :

```bash
python _outils/export_csv_depuis_excel.py
```

Puis commit/push GitHub Pages si le site en ligne doit suivre.

## Limite franche
Un fichier **.xlsx local/Drive** ne peut pas être lu directement par GitHub Pages dans le navigateur
(pas d’API Excel publique sans conversion). La synchro fiable est :

Excel (source) → export CSV/JSON dans le portfolio → site.

Pour une synchro 100 % cloud sans script, il faudrait convertir le tableau en **Google Sheet**
publié (CSV publié) : le portfolio pourrait alors fetcher l’URL Google automatiquement.
""",
        encoding="utf-8",
    )
    print("Export portfolio data OK", csv_path)


def main() -> None:
    backup()
    update_excel()
    update_word()
    export_portfolio_data()
    print("DONE")


if __name__ == "__main__":
    main()
