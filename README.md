# Tri Automatique des Factures

Application macOS/Windows de tri de factures PDF pour une petite entreprise.
Elle lit les factures, contrôle les montants, range les PDF, remplit les
tableaux Excel et prépare le dossier du comptable.

## Fonctions principales

- Lecture des PDF avec Factur-X, Gemini ou Claude.
- Contrôle du fournisseur, du numéro, des dates et des montants.
- Détection des doublons.
- Validation humaine avant comptabilisation : une facture douteuse, d'un type
  inhabituel ou d'un montant supérieur à 2 000 € TTC attend votre décision
  (valider, corriger ou refuser) dans l'interface.
- Classement des PDF par fournisseur et par date.
- Suivi Excel et calcul de TVA par mois.
- Suivi des paiements : date d'échéance, statut « à payer / payée », date de
  paiement et rappel des factures échues non payées dans le tableau de bord.
- Liste des mails avec un PDF non retenu par la recherche automatique, avec
  récupération manuelle du PDF sans marquer le mail comme lu.
- Export FEC, CSV et copie des justificatifs pour le comptable, avec un
  `MANIFESTE.json` qui donne la date, les totaux et l'empreinte SHA-256 de
  chaque fichier.
- Interface graphique PyWebView.
- Correction volontaire d'un avoir, avec sauvegarde préalable.
- Journaux sans clé, mot de passe ni jeton.
- Rapport JSON par tri dans `data/rapports/` pour garder une trace de chaque
  passage.
- Sauvegardes chiffrées AES-256-GCM, PDF archivés et en attente inclus,
  restauration vérifiée.

## Lire chaque PDF

Pour chaque PDF, l'application lit d'abord le XML Factur-X présent dans le
fichier. Si ce XML est absent ou inutilisable, elle envoie le PDF à une IA :
Gemini par défaut, ou Claude selon le réglage.

Elle extrait le fournisseur, le destinataire, le SIREN, le numéro de TVA et
l'IBAN, le numéro de la facture, sa date, sa date d'échéance, les montants HT,
TVA et TTC, le détail par taux de TVA, le type de document, la devise,
l'autoliquidation et, pour un avoir, le numéro de la facture d'origine.

## Contrôler les factures

Elle vérifie les montants, la cohérence HT + TVA = TTC, le détail de TVA par
taux et les comptes de TVA associés (20 %, 10 %, 5,5 %, 2,1 %). Elle refuse
de comptabiliser les factures en devise étrangère et en autoliquidation. Elle
écarte les devis, bons de livraison et factures proforma, ainsi que les
conditions générales, conditions de vente, politique de confidentialité ou
mentions légales reconnues par leur nom de fichier. Elle contrôle aussi les
avoirs par rapport à leur facture d'origine.

## Factures à valider

Une facture lisible avec une anomalie, un type « autre », une ancienne facture
ambiguë ou un montant de plus de 2 000 € TTC attend dans `A_VERIFIER/` avec une
fiche dans la table `factures_a_valider`. L'utilisateur peut ouvrir le PDF,
valider, corriger puis valider, ou refuser. Un refus déplace le PDF encore
présent dans `A_VERIFIER/` vers `documents_ecartes/`, jamais à la poubelle.
Les PDF illisibles et les avoirs sans facture d'origine ou incohérents avec
elle restent dans `A_VERIFIER/` sans fiche de validation.

## Doublons et presque doublons

Deux verrous empêchent un doublon : l'empreinte SHA-256 du fichier et
l'ensemble fournisseur + numéro + type. Les entités `ACME SAS` et `ACME SARL`
restent distinctes. L'application signale aussi les « presque doublons » chez
le même fournisseur et pour le même type de document : un numéro dont l'un est
le début de l'autre (au moins 6 caractères) dans les 60 jours, ou le même
montant à deux centimes près dans les 20 jours. Elle ne supprime rien seule :
elle montre la paire à l'utilisateur.

## Classer et exporter

Les factures acceptées sont classées dans `archives_fournisseurs/`, dans un
dossier par fournisseur, avec la date en tête du nom du fichier. L'application
met à jour deux classeurs Excel : le suivi général (`suivi_factures.xlsx`) et le
calcul de TVA par mois (`calcul_tva.xlsx`).

Elle prépare aussi `pour_mon_comptable/` avec le journal d'achats au format FEC
(`ecritures_fec.txt`), un CSV (`ecritures.csv`), les copies des deux Excel, les
PDF classés par mois, un manifeste `MANIFESTE.json` avec les empreintes et un
fichier `LISEZ-MOI.txt`. Le dossier est construit à part, contrôlé, puis
remplacé d'un seul coup : une panne laisse l'ancien dossier intact.

## Aider au suivi

L'interface montre les totaux, la TVA mois par mois, les factures échues non
payées, les factures peut-être manquantes chez les fournisseurs réguliers et
les paires de factures qui se ressemblent. Une facture porte le statut « à
payer » ou « payée », avec sa date d'échéance et sa date de paiement. « Mes
factures » permet de chercher une facture (y compris par statut : « payée »,
« à payer », « en retard »), de la filtrer par fournisseur, période, type,
montant TTC et présence du PDF, puis d'exporter toute la sélection dans un
classeur Excel `.xlsx` (avec le récapitulatif des montants). On peut aussi y
marquer une facture payée ou à payer, la corriger ou l'annuler. Pendant le tri,
un journal affiche chaque événement traité : facture rangée, doublon, document
écarté, anomalie ou erreur.

Le bouton « Mails avec un PDF non retenu » de l'étape 2 montre les mails
porteurs d'un PDF que la recherche automatique a laissés de côté : mails déjà
lus chez Gmail ou Orange, ou mails Outlook dont l'objet et le début du texte ne
contiennent pas de mot-clé facture. Chaque ligne donne la boîte, la date,
l'expéditeur, l'objet, le nom des PDF et la raison. Le bouton « Récupérer le
PDF » (ou « Récupérer les PDF ») enregistre le fichier dans le dossier d'arrivée,
sans marquer le mail comme lu, sans le déplacer ni le modifier ; la ligne
disparaît ensuite de la liste. « Retirer de la liste » efface seulement la
ligne, sans supprimer le mail dans la boîte ni le PDF. Les boîtes restent lues
en lecture seule.

## Automatiser et sauvegarder

Un tri quotidien à heure fixe peut tourner sans ouvrir la fenêtre, grâce au
planificateur de macOS ou de Windows. Les sauvegardes hebdomadaires sont
chiffrées en AES-256-GCM. Elles contiennent la base, les Excel, les écritures,
les PDF archivés, les PDF en attente et les PDF annulés, ainsi que la liste des
fournisseurs et le dernier tri automatique. Dans l'interface, la restauration
vérifie le manifeste, les empreintes et la clé, puis restaure dans un nouveau
dossier temporaire. Une copie externe des sauvegardes est possible, avec les
huit dernières conservées.

## Prérequis

- Python 3.12.
- macOS ou Windows pour l'interface graphique.
- Une clé API Gemini ou Claude, selon le service d'IA choisi.
- Si utilisés, un compte Gmail ou Outlook.

## Installation

Depuis la racine du projet :

```bash
python3 -m venv .venv
./.venv/bin/python -m pip install --upgrade pip
./.venv/bin/pip install -r requirements.txt
```

Sous Windows, remplacer `./.venv/bin/` par `.venv\Scripts\`.

Les versions sont figées dans `uv.lock`. Les fichiers `requirements.txt` et
`requirements-dev.txt` sont générés depuis ce verrou avec toutes les
dépendances transitives ; ne les modifiez pas à la main. Les outils de
développement sont dans `requirements-dev.txt` :

```bash
./.venv/bin/pip install -r requirements-dev.txt
```

## Configuration

Les secrets ne doivent jamais être ajoutés au dépôt.

- `.env` contient les valeurs facultatives lues au démarrage : clé Gemini
  de secours, identifiants Gmail et identifiant Outlook.
- Les clés API Gemini et Claude saisies dans l'interface sont rangées dans le
  trousseau du système : trousseau macOS ou Gestionnaire d'identifiants Windows.
  Si ce stockage est indisponible, `config/app_settings.json` les garde en
  solution de secours. Ce fichier contient aussi les réglages de l'interface et
  les identifiants Gmail et Outlook (le jeton Outlook est dans
  `data/outlook_token.json`).
- `config/cle_sauvegarde.bin` contient la clé qui chiffre les sauvegardes.
- Par défaut, les fichiers de données et les sauvegardes restent dans le dossier
  du projet. Les copies externes (sauvegardes ou clé) peuvent être placées dans
  un autre dossier.

Les droits d'accès de ces fichiers doivent rester limités à l'utilisateur.
Gardez une copie de `config/cle_sauvegarde.bin` hors du dossier `sauvegardes/`.
Sans elle, une sauvegarde chiffrée ne peut pas être restaurée.

## Lancer l'application

```bash
./.venv/bin/python app_gui.py
```

Sans interface graphique :

```bash
./.venv/bin/python main.py
```

Pendant un tri, le bouton « Arrêter le tri » demande l'arrêt. La facture en
cours va au bout, puis le tri s'arrête avant la suivante. Les factures déjà
rangées restent enregistrées.

Les dossiers de travail sont créés automatiquement :

- `entree_factures/` : PDF à traiter ;
- `archives_fournisseurs/` : PDF classés ;
- `A_VERIFIER/` : documents à contrôler ;
- `doublons_ignores/` : doublons écartés ;
- `documents_ecartes/` : documents qui ne sont pas des factures ;
- `pour_mon_comptable/` : dossier prêt pour le comptable ;
- `data/rapports/` : un rapport JSON par tri réel (`execution_0001.json`,
  `execution_0002.json`, ...) avec le numéro d'exécution, la date, les fichiers
  lus, acceptés, doublons, à vérifier, à valider, les totaux et les
  avertissements. Le détail des fichiers lus est donné par catégorie. Un tri
  interrompu par une
  erreur écrit aussi son rapport ; une simulation n'écrit aucun rapport ;
- `sauvegardes/` : copies de sécurité chiffrées.

## Sécurité et reprise

Les journaux masquent les secrets. Pour analyser les anciens journaux :

```bash
./.venv/bin/python -m src.securite_logs
```

Les sauvegardes sont chiffrées en AES-256-GCM. Elles contiennent la base, les
tableaux, les écritures, les PDF archivés, les PDF en attente et les PDF
annulés, ainsi que la liste des fournisseurs et le dernier tri automatique. Un
PDF inchangé n'est pas rechiffré à chaque sauvegarde.

Dans l'interface, le bouton « Restaurer une sauvegarde » vérifie le manifeste,
les empreintes et la clé, puis restaure dans un nouveau dossier temporaire. Il
ne remplace jamais les données actuelles. Pour tester une restauration
complète dans un dossier vide :

```bash
./.venv/bin/python restaurer_sauvegarde.py \
  --sauvegarde sauvegardes/2026-12-14 \
  --destination /tmp/reprise-factures \
  --confirmation RESTAURER
```

La procédure détaillée, les cas d'échec et la conduite à tenir sont dans
[`docs/reprise.md`](docs/reprise.md). La protection des secrets est décrite
dans [`docs/securite.md`](docs/securite.md).

## Contrôles avant comptabilisation

Une facture avec de la TVA n'est acceptée que si le détail par taux est
cohérent : la somme des bases doit égaler le HT, chaque ligne doit respecter
base × taux, et chaque taux doit avoir un compte comptable. Sinon, le PDF va
dans `A_VERIFIER/` et n'est pas comptabilisé. Un taux sans compte, comme 8,5 %,
est refusé au lieu d'être envoyé au compte le plus proche. Le pipeline et
l'export comptable utilisent le même validateur : les montants HT + TVA = TTC
et la ventilation TVA sont contrôlés de la même façon. Une ventilation acceptée
au tri ne peut pas être exportée avec une somme de bases ou un calcul base ×
taux différent. L'import d'un tableau Excel refuse aussi une ligne dont le taux
n'a pas de compte comptable : elle n'est pas ajoutée à la base. Au démarrage et
à chaque rafraîchissement, l'interface signale les factures déjà enregistrées
dont un taux n'a pas de compte comptable, sans les modifier automatiquement.
L'utilisateur garde le choix de les vérifier, de corriger leur taux de TVA avec
un taux disposant d'un compte comptable, ou de les annuler dans « Mes
factures ». La correction du taux garde le montant TTC et recalcule le HT et la
TVA des seules lignes dont le taux n'a pas de compte comptable ; les lignes
valides restent intactes et l'export comptable est débloqué sans annuler la
facture.

Chaque PDF copié dans le dossier comptable est rouvert après copie : son
empreinte SHA-256 doit être identique à celle enregistrée dans la base et, pour
une facture lue depuis Factur-X, son XML Factur-X doit toujours être présent.
Un PDF tronqué ou modifié n'est pas copié et l'ancien dossier comptable reste
en place. Le dossier d'archives est aussi contrôlé automatiquement environ une
fois par semaine, à l'ouverture de l'application, par le minuteur et après
chaque tri (PDF lisible en entier, empreinte, XML Factur-X) ; toute anomalie
reste affichée dans le bandeau d'avertissement tant qu'elle n'est pas
réparée. Un PDF tronqué ne doit jamais servir de justificatif.

Si le disque est plein, si un classeur ouvert dans Excel ne peut pas être copié,
si un PDF manquant empêche la copie ou si une coupure survient pendant
l'export, l'ancien dossier comptable reste intact et un avertissement clair
s'affiche dans l'interface. Une facture enregistrée sans PDF archivé (par
exemple importée d'un tableau Excel) est signalée dans les avertissements de
l'export : elle est comptabilisée sans justificatif PDF.

Un avoir est toujours rattaché à sa facture d'origine. Le numéro de cette
facture est lu dans le PDF (Factur-X ou IA). La facture est retrouvée par
fournisseur et numéro. L'avoir est accepté seulement s'il ne dépasse pas les
montants de la facture, en cumulant les avoirs déjà liés, et si ses taux et
montants de TVA restent cohérents avec ceux de la facture. Sans facture
d'origine, ou en cas d'écart, l'avoir va dans `A_VERIFIER/` et n'est pas
comptabilisé.

Une facture proforma est toujours lue comme un devis et écartée dans
`documents_ecartes/` : elle n'est jamais comptabilisée, même si le document
porte le mot « facture ». Un avoir peut porter le même numéro que sa facture
d'origine : l'unicité en base tient compte du type (facture ou avoir), donc
l'avoir n'est plus écarté comme doublon et il est rattaché à sa facture.

Une facture en devise étrangère (livre, dollar, franc suisse...) n'est jamais
comptabilisée comme des euros : elle va dans `A_VERIFIER/` avec la devise lue
(Factur-X ou IA). De même, une facture qui indique que la TVA est due par le
client (autoliquidation, reverse charge ou TVA intracommunautaire due par
l'acheteur) va dans `A_VERIFIER/`, car ces régimes ne sont pas gérés. Une
simple mention du numéro de TVA intracommunautaire du fournisseur ne déclenche
pas ce contrôle. Dans un tableau Excel importé, une colonne « Devise » est
reconnue : une ligne en devise étrangère est refusée, comme une ligne dont les
montants HT + TVA = TTC sont incohérents. Le motif de chaque refus (taux sans
compte, devise, montants) est affiché dans le bilan d'import. Ces lignes
refusées ne peuvent donc plus bloquer l'export comptable.

Un document de type « autre » va aussi dans `A_VERIFIER/`. Les noms de fichiers
ambigus comme `LICENCE_2026.pdf`, `CGV_2026.pdf` ou `EULA_2026.pdf` ne sont plus
écartés sans lecture. Seuls les noms qui annoncent des conditions générales,
des conditions de vente, une politique de confidentialité ou des mentions
légales le sont. Deux fournisseurs qui ne diffèrent que par leur forme
juridique, par exemple `ACME SAS` et `ACME SARL`, ne sont pas traités comme des
doublons. Si une ancienne facture ne porte aucune forme juridique et entre en
collision avec une nouvelle entité, elle va dans `A_VERIFIER/` pour un contrôle
manuel.

## Validation humaine avant comptabilisation

Une facture lue n'est pas toujours comptabilisée pendant le tri. Elle attend
votre décision dans `A_VERIFIER/` et une ligne est enregistrée dans la table
`factures_a_valider` quand :

- elle est lisible mais le contrôle de la facture trouve une anomalie
  (montants incohérents, TVA sans compte comptable, devise étrangère,
  autoliquidation, date ou numéro illisible...) ;
- son destinataire, son SIREN, son numéro de TVA ou son IBAN diffère de ce
  qui est habituel pour ce fournisseur (voir ci-dessous) ;
- son type de document est « autre » (ni facture, ni avoir, ni devis écarté) ;
- c'est une facture cohérente dont le montant TTC dépasse 2 000 €
  (`SEUIL_VALIDATION_HUMAINE` dans `src/config.py`). Le lot témoin de douze
  factures, toutes sous ce seuil, reste entièrement automatique.

La lecture impossible et les anomalies propres aux avoirs (facture d'origine
absente, avoir trop grand ou TVA incohérente) restent dans le flux existant de
`A_VERIFIER/`, sans ligne en attente. Un avoir cohérent n'est jamais mis en
attente à cause du seuil.

Dans l'interface, la carte « Factures restées à vérifier dans le dossier »
compte seulement ces PDF sans fiche de validation. Une facture en attente de
décision est comptée uniquement dans « Factures à valider avant
comptabilisation », jamais dans les deux cartes. La carte « Factures à valider
avant comptabilisation » ouvre la liste des factures en attente. Pour chacune,
vous pouvez :

- **Ouvrir le PDF** pour vérifier la facture ;
- **Valider** : la facture est enregistrée, son PDF est rangé dans
  `archives_fournisseurs/` et les tableaux Excel, le dossier du comptable et
  les copies Numbers sont mis à jour. Une facture qui garde une anomalie
  bloquante n'est pas validée : l'interface demande de la corriger ou de la
  refuser ;
- **Corriger** : le formulaire de correction habituel s'ouvre. Après
  enregistrement, la facture est corrigée puis validée, avec le même contrôle
  des montants et de la TVA qu'une facture normale ;
- **Refuser** : la facture n'est pas comptabilisée et son PDF est déplacé dans
  `documents_ecartes/` (jamais supprimé).

Le bouton « Réessayer ces factures » ignore les PDF qui attendent une
validation : ils gardent leur place dans `A_VERIFIER/` et leur rapport
d'Anomalie.txt jusqu'à la décision. Un nouveau document identique à une
facture en attente est traité comme un doublon. La remise à zéro vide aussi
la table d'attente. Les sauvegardes chiffrées incluent les PDF en attente
dans `A_VERIFIER/`, et la restauration les remet à leur place. Avant de
valider, l'application vérifie que le PDF est toujours présent dans
`A_VERIFIER/` et que son empreinte SHA-256 n'a pas changé depuis le tri ;
sinon elle demande de remettre le PDF d'origine ou de refuser la facture.

## Identité du fournisseur

L'application mémorise automatiquement, pour chaque fournisseur, les valeurs
habituelles lues sur les factures déjà acceptées : le destinataire (votre
entreprise), le SIREN (ou les 9 premiers chiffres du SIRET), le numéro de TVA
et l'IBAN. Ces informations sont lues dans Factur-X ou demandées à l'IA, puis
conservées avec la facture.

Une facture dont le destinataire change, dont le SIREN ou le numéro de TVA
diffère, ou qui utilise un IBAN jamais vu pour ce fournisseur va dans
`A_VERIFIER/` et « À valider », avec le motif correspondant. Les comparaisons
ignorent les espaces, la casse et les tirets ; le destinataire tolère les
variantes de forme juridique (SAS, SARL...). Une valeur absente n'est jamais
bloquante, et les premières valeurs rencontrées sont acceptées sans contrôle.

Depuis « À valider », vous pouvez corriger le destinataire, le SIREN, le
numéro de TVA ou l'IBAN avant de valider. La validation mémorise les valeurs
acceptées ; un refus ne mémorise rien.

## Limites connues

- Tous les achats sont écrits sur le compte 606300 « Achats non stockés » et
  toute la TVA est mise en déductible. Les lignes de facture ne sont pas
  conservées : les pièces et accessoires destinés à la revente (607 / 6037),
  l'outillage ou les motos de démonstration ne peuvent pas être classés
  automatiquement. Le comptable doit reclasser ces achats.
- `ecritures_fec.txt` est un journal d'achats au format FEC sur tous les
  exercices présents dans la base, pas un FEC légal complet (il ne contient ni
  les ventes ni la clôture des exercices).
- Gmail récupère toute pièce jointe PDF d'un mail non lu, même si l'objet ne
  parle pas de facture ; le tri écarte ensuite les devis, les bons de livraison
  et les conditions générales reconnues par leur nom de fichier, puis place les
  documents non reconnus dans `A_VERIFIER/`. Les mails déjà lus avec un PDF ne
  sont pas récupérés automatiquement : ils apparaissent dans la liste des mails
  avec PDF non retenus pour une récupération manuelle. Côté Gmail, la première
  recherche propose les 20 mails lus les plus récents avec un PDF ; les mails
  plus anciens que cette première liste ne sont pas repris automatiquement.
  Les nouveaux mails lus sont ensuite repris aux recherches suivantes (20 par
  recherche). Côté Orange, les mails lus sont examinés au fur et à mesure des
  recherches (20 nouveaux mails par recherche). Côté Outlook, les mails sans mot-clé facture
  qui contiennent un PDF sont listés de la même façon ; lors de la première
  recherche après la mise à jour, les mails déjà ignorés auparavant sont
  repris une fois dans cette liste.
- La lecture par IA n'est pas garantie : le contrôle mathématique et la
  vérification TVA détectent les erreurs incohérentes, mais une valeur fausse
  et cohérente (numéro, date ou montants proportionnels erronés) reste
  possible. Le lot témoin de non-régression est synthétique et en Factur-X ;
  aucun essai réel sur des factures de fournisseurs moto n'est automatisé.

## Structure

- `main.py` : point d'entrée en ligne de commande ; il réexporte la logique
  historique pour rester compatible avec les anciens scripts.
- `src/pipeline.py` : logique métier du tri (lecture, contrôle, classement,
  tableaux, exports).
- `src/validation.py` : validation, correction et refus des factures en attente
  avant comptabilisation.
- `app_gui.py` : démarrage de la fenêtre PyWebView uniquement.
- `src/api_gui.py` : fonctions appelées par la page web.
- `tests/` : tests pytest modulaires (métier, API, pipeline).
- `tests_visuels/` : captures Playwright des écrans et contrôle axe-core de
  l'accessibilité, avec une API PyWebView simulée.
- `test_pipeline.py` : test d'intégration historique de bout en bout ; il reste
  exécutable seul et dans un dossier temporaire isolé.
- `restaurer_sauvegarde.py` : restauration contrôlée d'une sauvegarde chiffrée.
- `src/securite_logs.py` : masquage et analyse des secrets des journaux.
- `src/chiffrement_sauvegarde.py` : chiffrement AES-256-GCM des sauvegardes.

## Tests et qualité

Le test d'intégration travaille dans un dossier temporaire. Il ne touche ni la
base réelle, ni les PDF réels, et ne fait aucun appel réseau.

```bash
./.venv/bin/python test_pipeline.py
```

Le lot témoin de 12 factures a son propre test de non-régression. Il vérifie
la TVA, le TTC et les écritures exportées dans un dossier temporaire :

```bash
./.venv/bin/python -m pytest tests/test_lot_temoin.py -q
```

Il est aussi lancé par la suite pytest complète.

Suite pytest, avec mesure de couverture sur tout `src` :

```bash
./.venv/bin/pytest --cov=src --cov-branch \
  --cov-report=term-missing --cov-fail-under=85
```

Le seuil de 85 % est appliqué par la CI. Les mesures locales actuelles
donnent 87,7 % sur l'ensemble de `src`. Les tests utilisent des dossiers
temporaires pour le verrou, les sauvegardes, les paires écartées et la
configuration Outlook/Gmail : ils ne touchent pas au dossier de production.

### Intégrations Gmail, Gemini et Outlook

Les tests de contrat locaux figent les requêtes envoyées à chaque service
(adresse IMAP, lecture seule, en-têtes HTTP, schéma Gemini, délai maximal et
nouvelles tentatives). Ils ne font aucun appel réseau :

```bash
./.venv/bin/python -m pytest tests/test_contrats_integrations.py -q
```

Les tests avec un vrai compte de test sont facultatifs et ignorés tant que les
variables d'environnement ne sont pas fournies. Ils restent en lecture seule
pour Gmail et Outlook ; le test Gemini envoie seulement le PDF indiqué :

```bash
export FACTURE_AUTO_LIVE_GMAIL_ADRESSE="test@example.com"
export FACTURE_AUTO_LIVE_GMAIL_MOT_DE_PASSE="mot-de-passe-application"
export FACTURE_AUTO_LIVE_GEMINI_CLE="cle-api"
export FACTURE_AUTO_LIVE_GEMINI_PDF="/chemin/vers/une-facture-de-test.pdf"
export FACTURE_AUTO_LIVE_OUTLOOK_CLIENT_ID="identifiant-application"
export FACTURE_AUTO_LIVE_OUTLOOK_REFRESH_TOKEN="jeton-de-rafraichissement"
./.venv/bin/python -m pytest -m live -q
```

Gmail réessaie l'ouverture de la boîte, Outlook chaque requête HTTP : 3
tentatives, pauses de 0,5 s puis 1 s, et aucun nouvel essai sur un mot de passe
ou un droit refusé. Gemini réessaie les erreurs 429/5xx avec des pauses
croissantes et abandonne après 60 secondes sans réponse. Les causes sont
affichées dans l'interface, dans le message de recherche et dans le journal du
tri.

Style et types :

```bash
./.venv/bin/ruff check .
./.venv/bin/mypy
```

Contrôle de syntaxe :

```bash
./.venv/bin/python -m compileall -q main.py app_gui.py corriger_avoir.py restaurer_sauvegarde.py src tests test_pipeline.py
```

### Revue visuelle

La revue visuelle charge la vraie page `ui/index.html` dans Chrome, sans lire
les vraies factures. Elle produit des captures dans `artifacts/revue_visuelle/`
et un rapport axe-core par écran pour :

- le tableau de bord vide ;
- le tableau de bord avec factures ;
- la fenêtre « Mes factures » et la correction du taux de TVA ;
- les erreurs et avertissements ;
- le bouton « Arrêter le tri » avant et après le clic ;
- la fenêtre de restauration et le refus d'une sauvegarde sans manifeste ;
- la sauvegarde hebdomadaire en échec au démarrage ;
- les aides (import, sauvegarde) et leur ordre de titres ;
- la validation humaine des factures.

D'autres contrôles visuels vérifient sans capture l'import d'un tableau Excel
avec des lignes refusées et leurs motifs exacts, ainsi que la conservation du
bilan d'import après une annulation, son effacement après une erreur ou une
panne, et l'affichage de plusieurs motifs de refus.

```bash
./.venv/bin/python -m pytest tests_visuels -q
```

Le premier lancement télécharge Chromium si Chrome n'est pas disponible :

```bash
./.venv/bin/playwright install chromium
```

Les tests échouent si axe-core trouve une violation d'accessibilité.

## Correction d'un avoir

La correction est toujours manuelle. Elle demande une confirmation et une
sauvegarde vérifiée.

Créez d'abord la sauvegarde avec le bouton « Sauvegarder maintenant » de
l'application. Utilisez ensuite le dossier affiché par l'application dans
l'option `--sauvegarde`.

```bash
./.venv/bin/python corriger_avoir.py --dry-run
./.venv/bin/python corriger_avoir.py --appliquer \
  --confirmation JE_CONFIRME \
  --sauvegarde sauvegardes/2026-12-14
```

La sauvegarde doit contenir la ligne négative d'origine et son manifeste doit
être valide.

Si le rapport ou les exports échouent après l'écriture en base, la correction
restaure la ligne SQLite, les classeurs, le rapport et le dossier comptable dans
leur état précédent. Une interruption volontaire déclenche la même restauration.

Avant d'écrire la base, la correction crée un journal durable dans
`data/.corrections_avoir/`. Si le processus est coupé brutalement, l'application
reprend ce journal au démarrage suivant et restaure la ligne et les fichiers.
Une transaction terminée est seulement nettoyée. Une restauration incomplète est
signalée avec le détail des fichiers concernés et le journal est conservé.

## Sauvegardes et remise à zéro

Une sauvegarde vérifiée est créée avant les opérations sensibles. La copie
hebdomadaire est aussi créée à l'ouverture de l'application. Un minuteur la
crée pendant que l'application reste ouverte, même si aucun tri n'a eu lieu. La
remise à zéro conserve les sauvegardes et les réglages de l'interface (dossiers,
IA, boîtes de messagerie).

Un réglage permet de copier chaque sauvegarde chiffrée vers un dossier choisi
(disque externe ou dossier synchronisé). Le logiciel crée un sous-dossier
`sauvegardes_factures` et y garde les huit dernières copies. La copie se fait
dans une file de fond, après le verrou des opérations : un disque lent ne
bloque ni le retour d'un tri ni le bouton de sauvegarde. Un message affiche le
résultat quand elle est terminée. La fermeture de la fenêtre attend la fin
d'une copie en attente ; le tri planifié note un échec de copie dans son compte
rendu.

La clé de déchiffrement n'est jamais copiée avec les sauvegardes. Le bouton
« Enregistrer une copie de la clé » écrit `cle_sauvegarde-AAAA-MM-JJ.bin` dans
un autre dossier. Gardez ce fichier secret et séparé des sauvegardes. Une copie
de même date n'est jamais remplacée par une clé différente. Pour restaurer,
remettez-le dans `config/cle_sauvegarde.bin`.

Ne supprimez pas un dossier de sauvegarde avant d'avoir vérifié son manifeste
et contrôlé les fichiers qu'il contient.

## Intégration continue

Le workflow GitHub Actions tourne sur **macOS 14** et **Windows Server 2022**,
avec **Python 3.12**. Il installe `uv` en version figée, synchronise `uv.lock`,
puis lance :

1. l'installation des dépendances verrouillées ;
2. `test_pipeline.py` ;
3. `pytest` avec le seuil de couverture de 85 % ;
4. `ruff check .` ;
5. `mypy` ;
6. `compileall` sur les scripts, `src` et `tests`.

Un second job, sur macOS, installe Chromium, lance `tests_visuels` et publie
les captures et les rapports axe-core comme artefacts. Il vérifie aussi
l'accessibilité de l'écran d'arrêt du tri.

Le workflow se trouve dans `.github/workflows/ci.yml`.
