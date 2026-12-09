# Bilan mission E5 / portfolio — 9 décembre 2026

## Projets identifiés et analysés

**Source principale :** `G:\Mon Drive\E5_HUSSON_Lilian\E5_HUSSON_LILIAN_CR_Projet`

| # | Réalisation retenue | Dossier Drive | CR / preuves |
|---|---|---|---|
| 1 | Poste de travail | Projet1 - poste de travail | Compte-rendu Projet1.docx |
| 2 | VM et systèmes | Projet2 - VM et systemes | Compte-rendu Projet2.docx |
| 3 | W2016 AD/DNS/DHCP | Projet4 (CR W2016) + Projet W2016 | Compte-rendu Projet4.docx / PDF |
| 4 | Commutation | Projet3 - commutation | Compte-rendu Projet3.docx |
| 5 | VLAN inter-commutateurs | Projet5 - VLAN… | Compte-rendu Projet5 VLAN FINI.docx |
| 6 | Routage InterVLAN | Projet6 - routage InterVLAN | Compte-rendu Projet6.docx |
| 7 | OCS / GLPI | Projet 7 OCS GLPI | Projet 7 OCS_GLPI.docx |
| 8 | Projet Silvia | SEMAINE3…/Projet Silvia | Compte rendu packet tracer jeudi.docx |
| 9 | Projet 21 STP/LACP | HL_Projet21 | Projet 21.docx |
| 10 | Suite 21 HSRP/RIP | SEMAINE5 et 6 hsrp rip wlan | Compte rendu HSRP RIP v2.docx |
| 11 | Projet 22 AD/GPO | HL_Projet 22 | Compte_rendu_Projet22.docx |
| 12 | Projet 23 serveur web | HL_Projet23 (+ SEMAINE9) | HL_Projet23.docx |
| 13 | Projet 24 supervision | HL_Projet24 | HL_Projet24.docx |
| 14 | Stage 1 Help Desk | E5 Stages | (référencé dans synthèse) |

**Nombre de réalisations retenues dans Excel / portfolio :** 14 (13 formation + 1 stage).

### Non retenus comme réalisations E5 autonomes
- **SEMAINE DHCP - relais** : cours/labs/TP complétés, pas de CR personnel structuré type E5.
- **SEMAINE6 et 7 acl DS1** : nombreux labs Packet Tracer, pas de CR personnel dédié.
- **WLAN** (dans SEMAINE5) : documentation de cours uniquement.

## Compétences E5 (Bloc 1) associées
Référentiel officiel épreuve E5 — *Support et mise à disposition de services informatiques* :

1. Gérer le patrimoine informatique — **cochée** (tous les projets retenus + stage)
2. Répondre aux incidents et aux demandes d’assistance et d’évolution — **cochée**
3. Développer la présence en ligne de l’organisation — **non cochée** (non justifiée par les CR SISR)
4. Travailler en mode projet — **cochée** selon CR (sauf P2/P3 W2016 / stage : sans croix projet si non documenté comme tel dans la version précédente pour P2/P3 ; stage sans mode projet)
5. Mettre à disposition des utilisateurs un service informatique — **cochée**
6. Organiser son développement professionnel — **cochée**

## Documents modifiés
- Excel : `E5_HUSSON_Lilian\E5_LILIAN_HUSSON_tableau de synthese.xlsx`
- Word : `E5_HUSSON_Lilian\HL_justification des compétences.docx`
- Sauvegardes : `E5_HUSSON_Lilian\_BACKUP_avant_maj_*`

## Portfolio
- Dossier travail : `Portfolio\portfolio-lilian-husson-editing`
- Secours : `Portfolio\portfolio-lilian-husson-ORIGINAL`
- URL visée : https://mwwglii.github.io/portfolio-lilian-husson/
- Contenu ajouté : projets dynamiques (`data/projets.json`), tableau E5 (`data/tableau_synthese.csv`), compétences tech SISR, stage, liens Drive.

## Synchronisation Excel ↔ portfolio
**Méthode retenue (réelle, testée en local) :**
1. L’Excel Drive reste la **source de vérité**.
2. Script `_outils/export_csv_depuis_excel.py` (ou `maj_dossier_e5.py`) exporte `data/tableau_synthese.csv`.
3. `js/competences.js` charge ce CSV dans le portfolio.

**Limite franche :** un `.xlsx` Google Drive ne peut pas être lu directement par GitHub Pages. Sans conversion en Google Sheet publié, la synchro « instantanée » cloud→site n’existe pas. Après chaque modif Excel : relancer l’export puis republier le site.

**Test local :** serveur `http://127.0.0.1:8765` → `index.html`, `projets.json` et `tableau_synthese.csv` en **HTTP 200** ; 14 projets chargés.

## Publication GitHub Pages
Git n’était pas installé au début de la session ; installation winget lancée (peut demander validation admin).  
Si le push n’est pas fait automatiquement : copier le contenu de `portfolio-lilian-husson-editing` vers le dépôt `Mwwglii/portfolio-lilian-husson` et pousser sur `main`.

## Point d’attention liens Drive
Les URL `drive.google.com/drive/folders/...` pointent vers les vrais dossiers E5.  
Pour le jury / visiteurs hors compte : partager les dossiers (ou le parent `E5_HUSSON_LILIAN_CR_Projet`) en **lecteur — tout utilisateur disposant du lien**.

## Difficultés
- Confusion initiale faux dossier `Bureau\Mon Drive` vs vrai `G:\Mon Drive`.
- Homonymie Projet3/Projet4 (noms de dossiers vs contenus CR W2016 / commutation) — mapping fait sur le **contenu des CR**.
- Doublons Drive (PERSO / archives) : IDs choisis sous le chemin officiel `E5_HUSSON_Lilian`.
