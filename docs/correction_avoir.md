# Correction d'un avoir existant

La correction de signe d'un avoir déjà enregistré n'est pas automatique.
Elle reste une proposition visible dans `RAPPORT_MIGRATION.txt`.

## Contrôle sans écriture

```bash
python corriger_avoir.py --dry-run
```

C'est le mode par défaut. Il lit la base, affiche les montants actuels et les
montants proposés. Il ne modifie ni la base, ni les tableaux, ni le dossier
comptable.

## Application volontaire

L'application exige trois choses :

1. votre accord explicite ;
2. une sauvegarde vérifiée, prise avant la correction ;
3. le texte exact `JE_CONFIRME`.

```bash
python corriger_avoir.py --appliquer \
  --confirmation JE_CONFIRME \
  --sauvegarde sauvegardes/BOULANGER_ALES_PRE_CORRECTION_DRY_RUN/2026-12-14
```

Le script vérifie le manifeste de la sauvegarde et la ligne d'origine. Il
refuse une sauvegarde absente, incomplète ou prise après la correction.
Après l'écriture, il régénère les tableaux, le FEC, le CSV et le rapport.

La correction n'est jamais lancée par un tri, un import ou l'interface.
