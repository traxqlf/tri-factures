# Connecter une boîte Outlook

L'application lit les factures reçues par e-mail. Avec Gmail, un simple mot de
passe d'application suffit. Avec Outlook (ou Microsoft 365), Microsoft a
supprimé ce mode : l'accès passe obligatoirement par une autorisation OAuth2,
accordée une fois par l'utilisateur.

Pour cela, il faut un **identifiant d'application** (client ID) créé une seule
fois dans Azure, puis partagé avec les utilisateurs du logiciel.

## 1. Créer l'identifiant d'application (une fois, par le responsable du logiciel)

1. Ouvrir <https://portal.azure.com> puis **Microsoft Entra ID → Inscriptions
   d'applications → Nouvelle inscription**.
2. Nom : `Tri Factures` par exemple. **Types de comptes pris en charge** :
   « Comptes de tout annuaire organisationnel et comptes personnels Microsoft »
   (cela couvre les adresses `@outlook.fr`, `@hotmail.com` et les comptes
   professionnels).
3. Une fois l'application créée, copier **ID d'application (client)** : c'est la
   valeur à distribuer.
4. **Authentification → Paramètres avancés → Autoriser les flux de client
   public** : passer à **Oui** (obligatoire pour le flux « code d'appareil »).
5. **Autorisations d'API → Ajouter une autorisation → Microsoft Graph →
   Autorisations déléguées → Mail.Read**. Aucun consentement administrateur
   n'est nécessaire pour `Mail.Read`.
6. Aucun secret, aucun certificat, aucune URL de redirection n'est nécessaire.

## 2. Renseigner l'identifiant

Deux possibilités, au choix :

- **Dans l'interface** : bloc « Recevez vos factures depuis Outlook », coller
  l'identifiant et cliquer sur *Enregistrer*. Il est mémorisé dans
  `config/app_settings.json`.
- **Dans le fichier `.env`** (utile si plusieurs postes partagent la même
  installation) :

```
OUTLOOK_CLIENT_ID=00000000-0000-0000-0000-000000000000
# facultatif : OUTLOOK_TENANT=common (défaut) ou l'identifiant du domaine
```

## 3. Connecter la boîte (une fois par utilisateur)

Cliquer sur **Connecter ma boîte Outlook** : le navigateur s'ouvre sur la page
Microsoft, l'interface affiche un code à recopier. Après validation, la fenêtre
se met à jour d'elle-même et l'adresse de la boîte s'affiche.

Le bouton **Récupérer les nouvelles factures** télécharge alors les PDF (et les
archives ZIP) des mails non lus, dans le dossier d'arrivée.

## Ce que l'application fait et ne fait pas

- Droit demandé : `Mail.Read` uniquement, en **lecture seule**.
- Les mails **ne sont jamais marqués comme lus**, ni déplacés, ni supprimés :
  seule la pièce jointe est copiée. Rien n'est modifié dans la boîte.
- Seuls les mails non lus avec pièce jointe sont examinés ; les images et
  fichiers autres que PDF/ZIP sont ignorés.
- Comme pour Gmail, seuls les mails dont l'objet (ou le début du texte) parle de
  facture, d'avoir ou de relevé sont ouverts : une pièce jointe sans rapport
  (photo, contrat, publicité) n'est plus récupérée.
- Les mails déjà examinés sont mémorisés dans `data/outlook_vus.json` (comme
  pour Gmail) : une pièce jointe n'est jamais retéléchargée au tri suivant. Un
  téléchargement interrompu, lui, est retenté.
- Le jeton d'accès est stocké dans `data/outlook_token.json` (droits `600`,
  dossier ignoré par git). Le bouton **Déconnecter** le supprime.
- En ligne de commande, `python main.py` récupère aussi Outlook si la boîte est
  connectée ; `--sans-outlook` désactive cette étape.

## En cas de problème

| Message | Cause probable |
| --- | --- |
| « L'identifiant d'application n'est pas reconnu par Microsoft » | identifiant erroné, ou application supprimée dans Azure |
| « Microsoft a refusé l'accès au courrier » | l'autorisation `Mail.Read` n'a pas été ajoutée |
| « La demande de code n'a pas abouti » | « Autoriser les flux de client public » n'est pas à Oui |
| « La connexion à Outlook a expiré » | le jeton a été révoqué (mot de passe changé, accès retiré) : reconnecter la boîte |
