# Visualiseur Rhéomètre

Cette application permet d'afficher des courbes à partir de résultats rhéométriques contenus dans un fichier Excel.

## Prérequis

- Windows
- Python 3

## Lancement

1. Télécharger ou cloner le projet.
2. Double-cliquer sur `Lancer_Rheometre.bat`.
3. Attendre l'ouverture de l'application dans le navigateur.

Adresse locale :

```text
http://127.0.0.1:8050
```

Au premier lancement, le script crée automatiquement un environnement Python et installe les dépendances nécessaires. Une connexion Internet peut donc être nécessaire.

## Importation des résultats

Dans la zone **Excel data source**, importer un fichier :

- `.xlsx`
- `.xlsm`

Chaque feuille de données représente un essai. Son nom devient le nom de l'essai dans l'application.

La feuille doit contenir une ligne d'en-têtes, suivie des valeurs de mesure.

Exemple :

| Time | Temperature | Shear rate | Shear viscosity | Torque | Action Name |
|---:|---:|---:|---:|---:|---|
| 0 | 25 | 1 | 120 | 0.2 | Start |
| 10 | 25 | 10 | 95 | 1.8 | Hold |

Les feuilles nommées `Feuil1` ou `Sheet1` sont ignorées.

Une macro excel est disponible pour générer ce fichier.

## Test log facultatif

Dans la zone **Descriptions**, il est possible d'importer un second fichier `.xlsx` ou `.xlsm`.

Ce fichier doit contenir une table Excel nommée exactement `log`, avec les colonnes :

- `Test Code`
- `Temperature`
- `Info` ou `Load`
- `Date`
- `Time`

Les valeurs de `Test Code` doivent correspondre aux noms des feuilles d'essais.

## Arrêt

Fermer la fenêtre du terminal ou appuyer sur `Ctrl+C`.
