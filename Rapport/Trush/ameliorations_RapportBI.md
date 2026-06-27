# Ameliorations RapportBI

Fichier genere : `RapportBI.improved.pbix`

Le fichier original `RapportBI.pbix` etait verrouille par Windows au moment de l'ecriture. Une sauvegarde existe dans `RapportBI.backup.pbix`.

## Modifications appliquees au layout

- Remplacement du visuel `funnel` meteo par un graphique en barres.
- Ajout de titres metier sur les visuels principaux.
- Renommage des libelles visibles : `Somme de cnt`, `Moyenne de cnt`, `registered`, `casual`, `hr`, `weakdayname`, `realTemp`.
- Suppression de bordures sur les visuels principaux pour rendre la page plus propre.
- Activation des tooltips sur les graphiques analytiques.
- Renommage du titre de navigation : `Location Velo - Vue generale`.

## Mesures DAX recommandees dans Power BI Desktop

```DAX
Total Locations = SUM(hour[cnt])

Locations Moyennes = AVERAGE(hour[cnt])

Total Abonnes = SUM(hour[registered])

Total Occasionnels = SUM(hour[casual])

% Abonnes = DIVIDE([Total Abonnes], [Total Locations])

% Occasionnels = DIVIDE([Total Occasionnels], [Total Locations])

Locations 2011 = CALCULATE([Total Locations], hour[yr] = 0)

Locations 2012 = CALCULATE([Total Locations], hour[yr] = 1)

Croissance 2012 vs 2011 =
DIVIDE([Locations 2012] - [Locations 2011], [Locations 2011])
```

## Table calendrier recommandee

```DAX
Date =
ADDCOLUMNS(
    CALENDAR(MIN(hour[dteday]), MAX(hour[dteday])),
    "Annee", YEAR([Date]),
    "Mois No", MONTH([Date]),
    "Mois", FORMAT([Date], "MMMM"),
    "Trimestre", "T" & FORMAT([Date], "Q"),
    "Jour Semaine No", WEEKDAY([Date], 2),
    "Jour Semaine", FORMAT([Date], "dddd"),
    "Weekend", IF(WEEKDAY([Date], 2) >= 6, "Weekend", "Semaine")
)
```

Relier ensuite `Date[Date]` a `hour[dteday]` et trier `Date[Mois]` par `Date[Mois No]`.
