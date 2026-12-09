# Portfolio — VERSION DE TRAVAIL (editing)

Dossier partagé Google Drive (PC école + Mac).

- Site : https://mwwglii.github.io/portfolio-lilian-husson/
- GitHub : https://github.com/Mwwglii/portfolio-lilian-husson
- Secours : `../portfolio-lilian-husson-ORIGINAL`

## Contenu clé
- `index.html` / `css/` / `js/` — site
- `data/projets.json` — fiches projets + liens Drive
- `data/tableau_synthese.csv` — export du tableau Excel E5
- `_outils/maj_dossier_e5.py` — maj Excel/Word + export
- `_outils/export_csv_depuis_excel.py` — export CSV seul après modif Excel
- `BILAN_MISSION_E5.md` — compte rendu de la mission

## Après modification de l’Excel E5
```bash
python _outils/export_csv_depuis_excel.py
```
Puis republier sur GitHub Pages.
