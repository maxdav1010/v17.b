# Cubons V17.1b — Version finale verrouillée

## Objectif
Application de cubage forestier terrain robuste, versionnée et évolutive.

## Version
V17.1b (base stable GitHub)

## Principes métier

### Feuillus
- Adrian II
- Chêne supérieur : Adrian I partiel
- Export séparé (feuillus)

### Résineux
- Méthode Schaeffer rapide
- Calcul basé sur V45 :
V45 = 0,4 × 0,45² × H

- Cubage :
V = (V45 / 1400) × (D - 5) × (D - 10)

- Paramétrage par essence (session)

## Export
- Feuillus → modele-cubage-feuillus.xlsx
- Résineux → modele-cubage-resineux.xlsx
- Groupes essence + qualité → feuilles "Saisie ligne"

## Architecture

UI → STATE → ENGINE → EXPORT

## Sécurité
- validation saisie
- blocage export incohérent
- séparation feuillus/résineux
- aucun prix

## Versioning
- appVersion : V17.1b
- schemaVersion

## Utilisation
1. Créer session
2. Paramétrer
3. Saisir arbres
4. Contrôler
5. Exporter

## Notes
- Base V16.1b conservée pour rollback
- Compatible évolutions futures (tarifs feuillus)
