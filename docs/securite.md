# Protection des secrets et des donnees

Le logiciel enregistre une cle d'API, des identifiants de boite mail, un jeton
Outlook et des donnees comptables. Il applique quatre protections :

1. **Cles API dans le trousseau du systeme** : Gemini et Claude sont ranges
   dans le trousseau macOS ou le Gestionnaire d'identifiants Windows. Le
   fichier `config/app_settings.json` reste la solution de secours si ce
   stockage est indisponible.
2. **Journal sans secrets** : les cles, mots de passe, jetons et en-tetes
   `Authorization` sont masques avant l'ecriture.
3. **Sauvegardes chiffrees** : les fichiers de sauvegarde sont chiffres en
   AES-256-GCM avec une cle locale.
4. **Droits limites** : les fichiers sensibles passent en 600 et les dossiers
   en 700 sur macOS et Linux.

## Analyse des journaux

Le formateur de journal remplace toute valeur sensible par
`[secret masqué]` : clés Google et Anthropic, clés `sk-...`, mots de passe,
jetons, en-têtes `Authorization` et paramètres `?key=...`. Il traite aussi les
traces d'exception. Les trois points d'entrée (`pipeline.py`, `app_gui.py` et
`tri_planifie.py`) utilisent le même formateur.

Pour analyser les anciens journaux, y compris `logs/gui_stdout.txt` :

```bash
./.venv/bin/python -m src.securite_logs
```

Le rapport indique le fichier, la ligne et le type de secret, mais jamais la
valeur. Un code retour different de zero signifie qu'une fuite existe.

Si une fuite est trouvee :

1. changez le secret chez le fournisseur (Google, Microsoft ou messagerie) ;
2. supprimez les anciens journaux concernes ;
3. relancez l'analyse ;
4. verifiez que le secret n'apparait plus dans `logs/`.

Ne masquez pas un secret en le remplacant par un extrait : un extrait suffit
souvent a identifier une cle.

## Sauvegardes chiffrees

Chaque fichier de la sauvegarde hebdomadaire recue dans
`sauvegardes/AAAA-MM-JJ/` est chiffre separement :

- algorithme AES-256-GCM ;
- nonce aleatoire de 12 octets ;
- marqueur de format et controle d'integrite ;
- empreinte de la cle dans `MANIFESTE.json`.

Le fichier en clair n'est jamais conserve dans le dossier de sauvegarde. La
base SQLite est chiffree apres sa copie coherente. Les PDF actifs de
`archives_fournisseurs/` sont inclus. Un PDF dont l'empreinte n'a pas change
n'est pas rechiffre : il est relie au chiffre precedent. Le manifeste conserve
l'empreinte du PDF d'origine et la verifie apres dechiffrement.

La cle est dans `config/cle_sauvegarde.bin`, avec les droits 600. Elle est
creee au premier usage. Pour utiliser une cle fournie par l'exploitant :

```bash
export FACTURE_AUTO_BACKUP_KEY="<32 octets en base64>"
```

Ne mettez pas cette variable dans un fichier versionne. Le bouton
« Enregistrer une copie de la clé » écrit une copie de la clé active, avec les
droits 600, dans un dossier choisi. Gardez cette copie dans un endroit
different du dossier `sauvegardes/` et du dossier des copies externes : sans
elle, une sauvegarde est illisible.

Les copies de la remise a zero (`sauvegardes/AVANT_RESET_*`) ne sont pas
chiffrees : elles servent uniquement a annuler une remise a zero locale. Pour
qu'elles ne contiennent aucun secret, elles excluent `config/app_settings.json`,
`data/outlook_token.json` et tout le dossier `logs/`. Elles sont protegees par
les droits 700/600 et ne doivent pas quitter l'ordinateur.

Une sauvegarde chiffree ne remplace pas la procedure de reprise :
voir [reprise.md](reprise.md).

## Droits des fichiers

- `.env` : 600 ;
- `config/app_settings.json` : 600 ;
- `config/cle_sauvegarde.bin` : 600 ;
- `data/*.db`, `data/*.xlsx` : 600 ;
- `logs/*.log*` : 600 ;
- dossiers `config/`, `data/`, `logs/`, `sauvegardes/` : 700 ;
- fichiers de sauvegarde : 600, dossiers de sauvegarde : 700.

L'application applique ces droits au demarrage et a la fin d'un tri. Sur macOS
et Linux, verifiez-les avec `ls -l`.

## macOS : trousseau d'acces (Keychain)

L'application range automatiquement les cles Gemini et Claude dans le
trousseau d'acces, avec le compte `tri-factures` :

- Gemini : service `tri-factures-gemini` ;
- Claude : service `tri-factures-claude`.

La valeur n'est jamais passee dans les arguments de la commande `security` :
elle est transmise en hexadecimal sur l'entree standard. Au premier demarrage
apres la mise a jour, une cle encore presente dans `config/app_settings.json`
est migree dans le trousseau, puis effacee du fichier. Si le trousseau refuse
l'acces, la cle reste dans le fichier ou y est enregistree : c'est la solution
de secours. La cle Gemini du `.env` reste lue si aucune cle n'est enregistree.

Pour verifier la presence d'une entree sans afficher sa valeur :

```bash
security find-generic-password -a tri-factures -s tri-factures-gemini
```

Pour supprimer une entree :

```bash
security delete-generic-password -a tri-factures -s tri-factures-gemini
```

Ne mettez pas une cle dans un fichier versionne. Si vous utilisez encore
`.env` comme secours, gardez ses droits a 600 avec `chmod 600 .env`.

Les anciennes copies `sauvegardes/AVANT_RESET_*/config/app_settings.json`
crees avant cette migration peuvent encore contenir une ancienne copie des
cles. Supprimez ces copies si vous n'en avez plus besoin, ou verifiez leurs
droits d'acces (600).

## Windows : Gestionnaire d'identifiants

L'application range automatiquement les cles Gemini et Claude dans le
Gestionnaire d'identifiants Windows, sous les cibles `tri-factures-gemini` et
`tri-factures-claude` (compte `tri-factures`). Elles sont visibles dans
Panneau de configuration > Comptes d'utilisateurs > Gestionnaire
d'identifiants > Informations d'identification Windows.

Si le Gestionnaire d'identifiants refuse l'acces, la cle reste dans
`config/app_settings.json` ou y est enregistree en secours. Windows ne donne
pas de droits POSIX : `os.chmod` ne bloque que l'ecriture. Les sauvegardes
restent protegees par le chiffrement AES-256-GCM. Utilisez BitLocker pour le
disque et le Gestionnaire d'identifiants pour les autres secrets.

## Bonnes pratiques

- Gardez `sauvegardes/` sur un disque chiffre (FileVault, BitLocker).
- Gardez la cle de sauvegarde hors du dossier `sauvegardes/`.
- Ne mettez jamais `.env`, `app_settings.json`, une cle ou une base dans Git.
- En cas de fuite d'une cle, revoquez-la chez le fournisseur, puis remplacez-la.
- Les PDF et les tableaux sont des donnees personnelles : ne les envoyez pas
  par messagerie non chiffree.
