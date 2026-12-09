# Synchronisation tableau de compétences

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
