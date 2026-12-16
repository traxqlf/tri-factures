# Procédure de reprise après incident

Cette procédure remet les données comptables dans un dossier de contrôle. Elle
ne remplace jamais les fichiers de l'application directement.

## Ce que contient une sauvegarde

La sauvegarde hebdomadaire contient, sous forme chiffrée AES-256-GCM :

- `factures.db.enc` : la base des factures ;
- `suivi_factures.xlsx.enc` et `calcul_tva.xlsx.enc` : les deux tableaux ;
- `ecritures_fec.txt.enc` et `ecritures.csv.enc` : les écritures comptables ;
- `config/` : les fournisseurs et le dernier tri automatique ;
- `archives_fournisseurs/` : les PDF actifs, classés par fournisseur ;
- `A_VERIFIER/` : les PDF en attente de validation humaine ;
- `factures_annulees/` : les PDF des factures annulées ;
- `MANIFESTE.json` : la liste, la taille et l'empreinte SHA-256 de chaque
  fichier ;
- `LISEZ-MOI.txt` : le rappel des opérations.

Les PDF actifs de `archives_fournisseurs/` et les PDF en attente de
`A_VERIFIER/` sont inclus dans la sauvegarde. Un PDF dont l'empreinte n'a pas
changé n'est pas rechiffré : il est relié ou copié depuis la sauvegarde
précédente. Le manifeste conserve l'empreinte du PDF d'origine et la vérifie
après déchiffrement.

Les copies de `pour_mon_comptable/factures/` ne sont pas incluses : elles se
régénèrent depuis `archives_fournisseurs/` lors de l'export comptable.

Les réglages secrets (`config/app_settings.json`, jeton Outlook, clé Gemini)
ne sont pas dans la sauvegarde. Il faut les ressaisir après une reprise.

## La clé de sauvegarde

La clé se trouve dans `config/cle_sauvegarde.bin` (droits 600). Elle est créée au
premier chiffrement. Une variable d'environnement peut la remplacer :

```bash
export FACTURE_AUTO_BACKUP_KEY="<32 octets en base64>"
```

Conservez la clé dans un endroit différent de la sauvegarde : coffre-fort,
gestionnaire de mots de passe ou clé USB séparée. Sans elle, les fichiers
`.enc` ne peuvent pas être lus. Une clé perdue rend la sauvegarde inutilisable.

Dans l'interface, le bouton « Enregistrer une copie de la clé » écrit un fichier
`cle_sauvegarde-AAAA-MM-JJ.bin` dans le dossier choisi. Gardez ce fichier secret
et séparé des sauvegardes. Pour restaurer, remettez-le sous le nom
`config/cle_sauvegarde.bin` avant de lancer la restauration.

## Depuis l'interface

Dans le bloc « Sauvegardes de vos données », le bouton « Restaurer une
sauvegarde » ouvre un écran de contrôle :

1. choisissez une sauvegarde datée, ou un autre dossier ;
2. l'application vérifie le manifeste, les empreintes et la clé ;
3. cochez la confirmation ;
4. lancez la restauration dans un nouveau dossier temporaire.

Le résultat affiche le nombre de fichiers restaurés et un bouton pour ouvrir
le dossier. Les données actuelles de l'application ne sont jamais remplacées
par cet écran. Pour remettre les fichiers en production, suivez la procédure
« Reprise complète » ci-dessous.

## Tester la restauration

Le test se fait dans un dossier vide. Il ne touche pas aux données réelles :

```bash
./.venv/bin/python restaurer_sauvegarde.py \
  --sauvegarde sauvegardes/2026-12-14 \
  --destination /tmp/reprise-factures \
  --confirmation RESTAURER
```

Le programme :

1. vérifie le manifeste et l'empreinte de chaque fichier ;
2. vérifie que la clé correspond à celle du manifeste ;
3. déchiffre les fichiers dans un dossier temporaire ;
4. ouvre la base avec SQLite et exécute `PRAGMA quick_check` ;
5. ne copie les fichiers dans la destination qu'après ces contrôles.

Résultat attendu :

```text
Restauration terminée : N fichier(s), base vérifiée dans /tmp/reprise-factures/data/factures.db.
```

Le nombre dépend du contenu de la sauvegarde. Il augmente avec les PDF
actifs et les factures annulées.

Le dossier produit contient :

- `data/factures.db` et les deux classeurs ;
- `pour_mon_comptable/` avec les écritures ;
- `config/` avec les fournisseurs ;
- `archives_fournisseurs/` avec les PDF actifs et les factures annulées ;
- `A_VERIFIER/` avec les PDF en attente de validation.

Pour refaire le test chaque mois, utilisez un nouveau dossier vide. Ne lancez
pas la restauration dans le dossier de l'application en production.

## Reprise complète

1. **Arrêter l'application** et le tri automatique. Attendez la fin du tri en
   cours.
2. **Copier l'état actuel** de `data/`, `config/`, `archives_fournisseurs/` et
   `A_VERIFIER/` dans un dossier de côté. Ne supprimez rien avant la fin du
   contrôle.
3. **Restaurer dans un dossier vide** avec la commande ci-dessus.
4. **Contrôler la base** : ouvrez-la avec l'application ou vérifiez le nombre de
   factures. Le programme a déjà exécuté `PRAGMA quick_check`.
5. **Contrôler les classeurs** : ouvrez-les avec Excel ou LibreOffice. Vérifiez
   quelques lignes et le total de TVA du dernier mois.
6. **Ressaisir les secrets** : clé Gemini, adresse et mot de passe
   d'application Gmail, puis reconnexion Outlook. Ces valeurs ne sont pas
   sauvegardées.
7. **Remettre les fichiers** : fermez l'application, remplacez `data/factures.db`,
   les deux classeurs, `pour_mon_comptable/` et `config/fournisseurs.json` par
   les fichiers restaurés.
8. **Remettre les PDF** : copiez `archives_fournisseurs/` et `A_VERIFIER/`
   depuis la restauration, y compris `factures_annulees/`.
9. **Démarrer l'application** et lancer un tri à blanc. Vérifiez qu'aucune
   facture n'est perdue et qu'aucun doublon n'apparaît.
10. **Archiver l'incident** : gardez la sauvegarde, la clé, la date et le
    résultat du test. Ne supprimez l'ancien état qu'après validation.

## Si la restauration échoue

| Message | Cause probable | Action |
| --- | --- | --- |
| « La clé de sauvegarde n'est pas celle… » | Mauvaise clé ou clé remplacée | Retrouver la clé d'origine ; ne pas modifier les fichiers |
| « Fichier altéré » ou « Empreinte différente » | Copie abîmée | Utiliser une autre sauvegarde ou une copie sur un autre support |
| « Manifeste illisible » | Copie incomplète | Vérifier la copie USB, recommencer la copie |
| « La base restaurée est absente ou illisible » | Base absente ou corrompue | Essayer la sauvegarde précédente |
| « des fichiers existent déjà » | Destination non vide | Utiliser un dossier vide, ou `--ecraser` après sauvegarde |

Ne lancez jamais `--ecraser` sur le dossier de l'application sans avoir copié
l'état actuel.

## Analyse des secrets dans les journaux

Le journal masque les clés Google et Anthropic, les clés `sk-...`, les mots de
passe, les jetons, les en-têtes `Authorization` et les paramètres `?key=...`.
Pour contrôler les anciens fichiers, y compris `gui_stdout.txt` :

```bash
./.venv/bin/python -m src.securite_logs
```

Le rapport donne le fichier et le type de secret, jamais la valeur. Si une
fuite est signalée, supprimez les anciens journaux après avoir changé le secret
concerné chez le fournisseur.

## Bonnes pratiques

- Testez la restauration au moins une fois par trimestre.
- Gardez trois copies : disque local, disque externe, coffre hors site.
- Gardez la clé séparée de la sauvegarde, mais dans deux endroits sûrs.
- Chiffrez le disque avec FileVault (macOS) ou BitLocker (Windows).
- Ne mettez jamais une sauvegarde, une clé ou un journal dans Git.
