/* ------------------------------------------------------------------
   Tri Automatique des Factures — logique de l'interface
   Tout passe par les fonctions proposées par l'application Python
   (window.pywebview.api.*). Aucun réseau, aucun traitement ici.
   ------------------------------------------------------------------ */

const formatEuro = new Intl.NumberFormat("fr-FR", {
  style: "currency",
  currency: "EUR",
});

const LIBELLES = {
  factures: {
    singulier: "Facture rangée et ajoutée aux tableaux Excel",
    pluriel: "Factures rangées et ajoutées aux tableaux Excel",
  },
  doublons: {
    singulier: "Doublon ignoré",
    pluriel: "Doublons ignorés",
  },
  aVerifier: {
    singulier: "Facture restée à vérifier dans le dossier",
    pluriel: "Factures restées à vérifier dans le dossier",
  },
};

const etatInterface = {
  reglages: null,
  fichiers: 0,
  enCours: false,
  aVerifier: 0,
  aValider: 0,
  mails_ignores: 0,
  avertissementsTri: [],
  avertissementsArchives: [],
  avertissementsFactures: [],
};

/* ------------------------------------------------------------ utilitaires */
function nombre(n, formes) {
  return n > 1 ? formes.pluriel : formes.singulier;
}

function euro(montant) {
  return formatEuro.format(Number(montant || 0)).replace(/\u202f|\u00a0/g, " ");
}

function dateFrancaise(iso) {
  if (!iso) return "";
  const [annee, mois, jour] = String(iso).split("-");
  if (!annee || !mois || !jour) return iso;
  return `${jour}/${mois}/${annee}`;
}

function dateAujourdHuiIso() {
  const maintenant = new Date();
  const deuxChiffres = (valeur) => String(valeur).padStart(2, "0");
  return `${maintenant.getFullYear()}-${deuxChiffres(maintenant.getMonth() + 1)}-${deuxChiffres(
    maintenant.getDate()
  )}`;
}

function nomCourt(chemin) {
  if (!chemin) return "—";
  const morceaux = String(chemin).split(/[\\/]/).filter(Boolean);
  return morceaux.length ? morceaux[morceaux.length - 1] : chemin;
}

/* ------------------------------------------------- couches (fenêtres modales) */
// Une seule pile : la dernière ouverte est au-dessus, et c'est toujours elle
// qui réagit à Échap et qui garde le clavier. Le fond ne défile plus.
const pileCouches = [];

function coucheAuDessus() {
  const sommet = pileCouches[pileCouches.length - 1];
  return sommet ? document.getElementById(sommet.id) : null;
}

function majVerrouDefilement() {
  const ouvertes = document.querySelectorAll(".voile:not([hidden])").length > 0;
  document.documentElement.classList.toggle("sans-defilement", ouvertes);
  document.body.classList.toggle("sans-defilement", ouvertes);
}

function ouvrirCouche(id) {
  const couche = document.getElementById(id);
  if (!couche) return null;
  if (!couche.hidden) return couche;
  couche.hidden = false;
  pileCouches.push({ id, focus: document.activeElement });
  majVerrouDefilement();
  return couche;
}

function fermerCouche(id) {
  const couche = document.getElementById(id);
  if (!couche || couche.hidden) return;
  couche.hidden = true;
  const index = pileCouches.map((entree) => entree.id).lastIndexOf(id);
  const entree = index >= 0 ? pileCouches.splice(index, 1)[0] : null;
  majVerrouDefilement();
  if (entree && entree.focus && typeof entree.focus.focus === "function") {
    entree.focus.focus();
  }
}

function elementsFocusables(racine) {
  return Array.from(
    racine.querySelectorAll(
      'button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), a[href], [tabindex]:not([tabindex="-1"])'
    )
  ).filter((element) => element.offsetParent !== null);
}

// Échap ferme la fenêtre du dessus ; Tab tourne en rond dans cette fenêtre.
document.addEventListener("keydown", (evenement) => {
  const couche = coucheAuDessus();
  if (!couche) return;

  if (evenement.key === "Escape") {
    evenement.preventDefault();
    if (couche.id === "voile-factures") {
      fermerMesFactures();
    } else if (couche.id === "voile-mails-ignores") {
      fermerMailsIgnores();
    } else {
      fermerCouche(couche.id);
    }
    return;
  }

  if (evenement.key !== "Tab") return;
  const modale = couche.querySelector(".modale");
  if (!modale) return;
  const focusables = elementsFocusables(modale);
  if (!focusables.length) return;
  const premier = focusables[0];
  const dernier = focusables[focusables.length - 1];
  const dehors = !modale.contains(document.activeElement);

  if (evenement.shiftKey && (dehors || document.activeElement === premier)) {
    evenement.preventDefault();
    dernier.focus();
  } else if (!evenement.shiftKey && (dehors || document.activeElement === dernier)) {
    evenement.preventDefault();
    premier.focus();
  }
});

let minuterieMessage = null;
function afficherMessage(texte, duree = 4200) {
  const zone = document.getElementById("message");
  zone.textContent = texte;
  zone.hidden = false;
  clearTimeout(minuterieMessage);
  minuterieMessage = setTimeout(() => {
    zone.hidden = true;
  }, duree);
}

/* ------------------------------------------------------------ état affiché */
function appliquerEtat(etat) {
  if (!etat) return;
  if (etat.reglages) {
    etatInterface.reglages = etat.reglages;
    document.querySelectorAll("#liste-chemins .ligne-chemin").forEach((ligne) => {
      const cle = ligne.dataset.cle;
      const valeur = etat.reglages[cle] || "";
      ligne.querySelector("[data-nom]").textContent = nomCourt(valeur);
      ligne.querySelector("[data-chemin]").textContent = valeur;
    });
    afficherDerniereRecherche(etat.reglages);
    afficherPlancher(etat.reglages);
    afficherCopieSauvegarde(etat.reglages);
    // Ordre du tableau de TVA choisi lors d'une ouverture precedente.
    const triMemorise = etat.reglages.tri_tva;
    if ((triMemorise === "date" || triMemorise === "total") && triMemorise !== triMoisTva) {
      triMoisTva = triMemorise;
      majBoutonTriMoisTva();
      dessinerMoisTva();
    }
  }
  if (typeof etat.fichiers === "number") {
    etatInterface.fichiers = etat.fichiers;
  }
  if (typeof etat.enCours === "boolean") {
    etatInterface.enCours = etat.enCours;
  }
  if (typeof etat.a_valider === "number") {
    etatInterface.aValider = etat.a_valider;
  }
  majBoutonValidation();
  rafraichirCompteur();
  afficherBoutonArret(etatInterface.enCours);
  if (etat.tableaux) {
    afficherTableaux(etat.tableaux);
  }
  if (etat.bilan) {
    afficherResultats(etat.bilan);
  }
  if (Array.isArray(etat.avertissements_factures)) {
    majAvertissementsFactures(etat.avertissements_factures);
  }
  if (etat.outlook) {
    afficherOutlook(etat.outlook, etat.reglages || {});
  }
  if (etat.auto) {
    afficherTriAuto(etat.auto);
  }
  if (etat.sauvegarde) {
    afficherSauvegarde(etat.sauvegarde);
  }
  if (etat.relances) {
    afficherRelances(etat.relances);
  }
  if (etat.ressemblances) {
    afficherRessemblances(etat.ressemblances);
  }
  if (etat.paiements) {
    afficherEcheances(etat.paiements);
  }
  if (typeof etat.mails_ignores === "number" && Number.isFinite(etat.mails_ignores)) {
    etatInterface.mails_ignores = etat.mails_ignores;
  }
  rafraichirBoutonMailsIgnores();
  if (etat.gmail || etat.outlook) {
    afficherBoites(etat);
  }
}

/* ------------------------------------------------------------ boîte Outlook */
const outlook = {
  enAttente: false,
  choixOuvert: false,
};

function afficherOutlook(infos, reglages) {
  const titre = document.getElementById("titre-outlook");
  const detail = document.getElementById("detail-outlook");
  const sansIdentifiant = document.getElementById("outlook-sans-identifiant");
  const aConnecter = document.getElementById("outlook-a-connecter");
  const zoneCode = document.getElementById("outlook-code");
  const connecte = document.getElementById("outlook-connecte");
  if (!detail || !sansIdentifiant || !aConnecter || !zoneCode || !connecte) return;

  sansIdentifiant.hidden = true;
  aConnecter.hidden = true;
  connecte.hidden = true;
  if (!outlook.enAttente) zoneCode.hidden = true;
  if (!outlook.choixOuvert) {
    const zoneChoix = document.getElementById("outlook-choix-dossiers");
    if (zoneChoix) zoneChoix.hidden = true;
    const boutonChoisir = document.getElementById("bouton-choisir-dossiers-outlook");
    if (boutonChoisir) boutonChoisir.hidden = false;
  }

  if (titre) titre.textContent = "Outlook";

  if (!infos.outlook_disponible) {
    detail.textContent =
      "Collez une seule fois l'identifiant d'application Microsoft fourni avec le logiciel.";
    zoneCode.hidden = true;
    sansIdentifiant.hidden = false;
    return;
  }

  if (!infos.outlook_connecte) {
    detail.textContent = "Votre boîte n'est pas encore connectée.";
    if (!outlook.enAttente) aConnecter.hidden = false;
    return;
  }

  detail.textContent = infos.outlook_adresse
    ? `${infos.outlook_adresse} — les factures sont lues sans être marquées comme lues.`
    : "Les factures sont lues sans être marquées comme lues.";
  connecte.hidden = false;
  zoneCode.hidden = true;
  outlook.enAttente = false;
  afficherDossiersSurveilles(infos.outlook_dossiers || []);
}

/* Dossiers du courrier lus pendant le tri. */
function afficherDossiersSurveilles(dossiers) {
  const zone = document.getElementById("detail-dossiers-outlook");
  if (!zone) return;
  const noms = (dossiers || [])
    .map((dossier) => String((dossier && dossier.nom) || ""))
    .filter(Boolean);
  zone.textContent = noms.length
    ? noms.join(" · ")
    : "Boîte de réception (le choix de départ).";
}

function ouvrirChoixDossiers() {
  const zone = document.getElementById("outlook-choix-dossiers");
  if (!zone) return;
  outlook.choixOuvert = true;
  zone.hidden = false;
  const boutonChoisir = document.getElementById("bouton-choisir-dossiers-outlook");
  if (boutonChoisir) boutonChoisir.hidden = true;
  const ligneDeconnecter = document.getElementById("ligne-deconnecter-outlook");
  if (ligneDeconnecter) ligneDeconnecter.hidden = true;
  chargerDossiersOutlook();
}

function fermerChoixDossiers() {
  outlook.choixOuvert = false;
  const zone = document.getElementById("outlook-choix-dossiers");
  if (zone) zone.hidden = true;
  const boutonChoisir = document.getElementById("bouton-choisir-dossiers-outlook");
  if (boutonChoisir) boutonChoisir.hidden = false;
  const ligneDeconnecter = document.getElementById("ligne-deconnecter-outlook");
  if (ligneDeconnecter) ligneDeconnecter.hidden = false;
}

async function chargerDossiersOutlook() {
  const statut = document.getElementById("etat-dossiers-outlook");
  const liste = document.getElementById("liste-dossiers-outlook");
  if (statut) statut.textContent = "Recherche de vos dossiers… (quelques secondes)";
  if (liste) liste.innerHTML = "";

  const reponse = await window.pywebview.api.dossiers_outlook();
  if (!reponse || !reponse.ok) {
    if (statut) {
      statut.textContent =
        (reponse && reponse.message) || "Impossible de lire vos dossiers pour le moment.";
    }
    return;
  }
  afficherListeDossiers(reponse);
}

function afficherListeDossiers(reponse) {
  const statut = document.getElementById("etat-dossiers-outlook");
  const liste = document.getElementById("liste-dossiers-outlook");
  if (!statut || !liste) return;

  const dossiers = reponse.dossiers || [];
  const choisis = new Set(reponse.choisis || []);
  const rienChoisi = choisis.size === 0;
  liste.innerHTML = "";

  if (!dossiers.length) {
    statut.textContent = "Aucun dossier trouvé dans votre courrier pour le moment.";
    return;
  }

  dossiers.forEach((dossier) => {
    const ligne = document.createElement("li");
    ligne.className = "dossier-outlook";

    const etiquette = document.createElement("label");
    etiquette.className = "etiquette-dossier-outlook";

    const case_ = document.createElement("input");
    case_.type = "checkbox";
    case_.value = String(dossier.id || "");
    case_.dataset.nom = dossier.nom || "Dossier";
    case_.checked = choisis.has(dossier.id) || (rienChoisi && Boolean(dossier.defaut));

    const nom = document.createElement("span");
    nom.className = "nom-dossier-outlook";
    nom.textContent = dossier.nom || "Dossier";

    const nombre = document.createElement("span");
    nombre.className = "nombre-dossier-outlook";
    const total = Number(dossier.nombre || 0);
    if (total > 1) nombre.textContent = `${total} messages`;
    else if (total === 1) nombre.textContent = "1 message";
    else nombre.textContent = "Vide";

    etiquette.append(case_, nom, nombre);
    ligne.append(etiquette);
    liste.append(ligne);
  });

  compterDossiersCoches();
}

function compterDossiersCoches() {
  const statut = document.getElementById("etat-dossiers-outlook");
  if (!statut) return;
  const cases = document.querySelectorAll("#liste-dossiers-outlook input[type='checkbox']");
  if (!cases.length) return;
  const coches = document.querySelectorAll(
    "#liste-dossiers-outlook input[type='checkbox']:checked"
  ).length;
  if (!coches) statut.textContent = "Cochez au moins un dossier.";
  else if (coches > 1) statut.textContent = `${coches} dossiers cochés.`;
  else statut.textContent = "1 dossier coché.";
}

async function enregistrerDossiersOutlook() {
  const coches = Array.from(
    document.querySelectorAll("#liste-dossiers-outlook input[type='checkbox']:checked")
  );
  if (!coches.length) {
    afficherMessage("Cochez au moins un dossier avant d'enregistrer.");
    return;
  }
  const dossiers = coches.map((case_) => ({
    id: case_.value,
    nom: case_.dataset.nom || "Dossier",
  }));
  const reponse = await window.pywebview.api.definir_dossiers_outlook(dossiers);
  if (!reponse || !reponse.ok) {
    afficherMessage((reponse && reponse.message) || "Enregistrement impossible pour le moment.");
    return;
  }
  if (reponse.etat) appliquerEtat(reponse.etat);
  fermerChoixDossiers();
  afficherMessage("Vos dossiers sont enregistrés. Le prochain tri les lira.");
}

function afficherCodeOutlook(information) {
  outlook.enAttente = true;
  document.getElementById("outlook-sans-identifiant").hidden = true;
  document.getElementById("outlook-a-connecter").hidden = true;
  document.getElementById("outlook-connecte").hidden = true;
  const code = (information && information.code) || "—";
  document.getElementById("valeur-code-outlook").textContent = code;
  const zone = document.getElementById("outlook-code");
  zone.hidden = false;

  // Le code s'affiche aussi sous le curseur Outlook de l'en-tête.
  const codeBoite = document.getElementById("code-boite-outlook");
  if (codeBoite) {
    codeBoite.textContent = `Code à taper sur la page Microsoft : ${code}`;
    codeBoite.hidden = false;
  }
}

/* -------------------------------- import d'un tableau Excel deja rempli */
function afficherImport(bilan) {
  const zone = document.getElementById("resultat-import");
  if (!zone || !bilan) return;

  if (bilan.erreur) {
    zone.textContent = bilan.erreur;
    zone.hidden = false;
    return;
  }

  let texte = "Import terminé : ";
  if (bilan.ajoutees) {
    texte += `${bilan.ajoutees} ${nombre(bilan.ajoutees, {
      singulier: "facture ajoutée",
      pluriel: "factures ajoutées",
    })}`;
  } else {
    texte += "Aucune nouvelle facture";
  }
  if (bilan.deja_presentes) {
    texte += `, ${bilan.deja_presentes} déjà présente${bilan.deja_presentes > 1 ? "s" : ""} (pas de doublon)`;
  }
  if (bilan.ignorees) {
    texte += `, ${bilan.ignorees} ligne${bilan.ignorees > 1 ? "s" : ""} sans date ni montant ignorée${
      bilan.ignorees > 1 ? "s" : ""
    }`;
  }
  if (bilan.refusees) {
    const taux = (bilan.taux_refuses || []).map(
      (valeur) => `${String(valeur).replace(".", ",")} %`
    );
    const motifs = (bilan.motifs_refuses || [])
      .map((motif) => String(motif).trim().replace(/\.+$/, ""))
      .filter(Boolean);
    const raisons = motifs.length
      ? motifs.join(" ; ")
      : `taux de TVA sans compte comptable${taux.length ? ` (${taux.join(", ")})` : ""}`;
    texte += `, ${bilan.refusees} ligne${bilan.refusees > 1 ? "s" : ""} refusée${
      bilan.refusees > 1 ? "s" : ""
    } : ${raisons}`;
  }
  zone.textContent = `${texte}.${bilan.avertissement ? " " + bilan.avertissement : ""}`;
  zone.hidden = false;
}

function effacerImport() {
  const zone = document.getElementById("resultat-import");
  if (!zone) return;
  zone.hidden = true;
  zone.textContent = "";
}

async function importerTableau() {
  const bouton = document.getElementById("bouton-importer-excel");
  if (!bouton) return;
  bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.importer_tableau();
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    if (reponse && reponse.ok === false) {
      effacerImport();
      afficherMessage(reponse.message || "Le tableau n'a pas pu être importé.");
      return;
    }
    if (reponse && reponse.import) afficherImport(reponse.import);
  } catch (erreur) {
    effacerImport();
    afficherMessage("Le tableau n'a pas pu être lu. Vérifiez qu'il s'agit bien d'un fichier Excel.");
  } finally {
    bouton.disabled = false;
  }
}

/* ----------------------------------------------- remise a zero des donnees */
function ouvrirReinitialisation() {
  ouvrirCouche("voile-reset");
  const bouton = document.getElementById("bouton-confirmer-reset");
  if (bouton) bouton.focus();
}

async function confirmerReinitialisation() {
  const bouton = document.getElementById("bouton-confirmer-reset");
  if (!bouton) return;
  bouton.disabled = true;
  bouton.textContent = "Remise à zéro en cours…";
  try {
    const reponse = await window.pywebview.api.reinitialiser_donnees();
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    if (!reponse || !reponse.ok) {
      afficherMessage((reponse && reponse.message) || "La remise à zéro n'a pas abouti.");
      return;
    }
    const bilan = reponse.reinitialisation || {};
    effacerImport();
    const avertissements = bilan.avertissements || [];
    afficherMessage(
      `Tout est remis à zéro. Sauvegarde complète conservée dans « mes sauvegardes » : ${
        bilan.nom_dossier || "sauvegardes"
      }.` +
        (avertissements.length ? ` Points à vérifier : ${avertissements.join(" ")}` : "")
    );
    fermerCouche("voile-reset");
  } catch (erreur) {
    afficherMessage("La remise à zéro n'a pas abouti. Réessayez.");
  } finally {
    bouton.disabled = false;
    bouton.textContent = "Oui, repartir de zéro";
  }
}

/* ---------------------------------------- mes boîtes de messagerie (en-tête) */
const boites = {
  gmail: { connecte: false, actif: false, adresse: "" },
  outlook: { connecte: false, actif: false, adresse: "" },
};

function afficherBoites(etat) {
  const gmail = (etat && etat.gmail) || {};
  const infosOutlook = (etat && etat.outlook) || {};

  boites.gmail.connecte = Boolean(gmail.gmail_connecte);
  boites.gmail.actif = Boolean(gmail.gmail_actif);
  boites.gmail.adresse = gmail.gmail_adresse || "";
  boites.outlook.connecte = Boolean(infosOutlook.outlook_connecte);
  boites.outlook.actif = Boolean(infosOutlook.outlook_actif);
  boites.outlook.adresse = infosOutlook.outlook_adresse || "";

  majCurseurBoite("gmail");
  majCurseurBoite("outlook");

  if (boites.outlook.connecte) {
    const codeBoite = document.getElementById("code-boite-outlook");
    if (codeBoite) codeBoite.hidden = true;
  }

  const libelle = document.getElementById("libelle-boites");
  const actives = boitesActives();
  if (libelle) {
    libelle.textContent = actives.length
      ? `Mes boîtes · ${actives.join(" + ")}`
      : "Mes boîtes";
  }

  rafraichirBoutonRecherche();
  rafraichirCompteur();
}

/* Nom lisible de la boîte principale, d'après le domaine de l'adresse. */
function nomBoiteMail() {
  const adresse = (boites.gmail.adresse || "").toLowerCase();
  if (adresse.endsWith("@wanadoo.fr") || adresse.endsWith("@orange.fr")) return "Orange";
  return "Gmail";
}

function boitesActives() {
  const noms = [];
  if (boites.gmail.connecte && boites.gmail.actif) noms.push(nomBoiteMail());
  if (boites.outlook.connecte && boites.outlook.actif) noms.push("Outlook");
  return noms;
}

/* Bouton « Chercher les nouvelles factures » de l'étape 2. */
function rafraichirBoutonRecherche() {
  const bouton = document.getElementById("bouton-chercher");
  const detail = document.getElementById("detail-recherche");
  if (!bouton) return;

  const actives = boitesActives();
  bouton.disabled = actives.length === 0;
  bouton.title = actives.length
    ? `Chercher dans ${actives.join(" et ")}`
    : "Connectez d'abord une boîte dans « Mes boîtes »";

  const depuis = moisLisible((etatInterface.reglages || {}).recherche_depuis);
  if (detail) {
    detail.textContent = actives.length
      ? `Recherche dans ${actives.join(" et ")}${
          depuis ? `, depuis ${depuis}` : ""
        }. Vos e-mails ne sont ni marqués comme lus, ni déplacés.`
      : "Aucune boîte active pour le moment : ouvrez « Mes boîtes » et connectez Gmail, Orange ou Outlook.";
  }
}

/* ------------------------------------------- mails avec PDF non retenus */
const mailsIgnores = {
  mails: [],
  requete: 0,
};

function rafraichirBoutonMailsIgnores(nombreConnu) {
  const bouton = document.getElementById("bouton-mails-ignores");
  const libelle = document.getElementById("libelle-mails-ignores");
  if (!bouton || !libelle) return;
  const total = Number.isFinite(Number(nombreConnu))
    ? Number(nombreConnu)
    : Number(etatInterface.mails_ignores || 0);
  libelle.textContent =
    total > 0
      ? `Mails avec un PDF non retenu (${total})`
      : "Mails avec un PDF non retenu";
  bouton.title = total
    ? `${total} mail${total > 1 ? "s" : ""} avec un PDF non retenu par la recherche automatique`
    : "Mails avec un PDF non retenu par la recherche automatique";
}

function afficherNoteMailsIgnores(texte, estErreur = false) {
  const note = document.getElementById("note-mails-ignores");
  if (!note) return;
  note.textContent = texte || "";
  note.hidden = !texte;
  note.classList.toggle("est-erreur", Boolean(estErreur && texte));
}

function afficherListeMailsIgnores() {
  const liste = document.getElementById("liste-mails-ignores");
  const compteur = document.getElementById("compteur-mails-ignores");
  const vide = document.getElementById("vide-mails-ignores");
  if (!liste || !compteur || !vide) return;
  const mails = Array.isArray(mailsIgnores.mails) ? mailsIgnores.mails : [];
  liste.innerHTML = "";
  if (!mails.length) {
    liste.hidden = true;
    vide.hidden = false;
    compteur.textContent = "";
    rafraichirBoutonMailsIgnores(0);
    return;
  }

  compteur.textContent =
    mails.length > 1
      ? `${mails.length} mails avec un PDF non retenu.`
      : "1 mail avec un PDF non retenu.";
  vide.hidden = true;
  liste.hidden = false;
  mails.forEach((mail) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-mail-ignore";

    const entete = document.createElement("div");
    entete.className = "entete-mail-ignore";
    const boite = document.createElement("span");
    boite.className = "etiquette-mail-boite";
    boite.textContent = mail.boite || "Boîte";
    entete.appendChild(boite);
    const dateTexte = dateFrancaise(mail.date);
    if (dateTexte) {
      const date = document.createElement("span");
      date.className = "date-mail-ignore";
      date.textContent = dateTexte;
      entete.appendChild(date);
    }
    const expediteur = document.createElement("span");
    expediteur.className = "expediteur-mail-ignore";
    expediteur.textContent = mail.expediteur || "Expéditeur inconnu";
    entete.appendChild(expediteur);

    const objet = document.createElement("div");
    objet.className = "objet-mail-ignore";
    objet.textContent = mail.objet || "(sans objet)";

    const pieces = Array.isArray(mail.pieces) ? mail.pieces.filter(Boolean) : [];
    const detail = document.createElement("div");
    detail.className = "detail-mail-ignore";
    const morceaux = [];
    if (pieces.length) morceaux.push(`PDF : ${pieces.join(", ")}`);
    if (mail.raison) morceaux.push(mail.raison);
    detail.textContent = morceaux.join(" · ");

    const actions = document.createElement("div");
    actions.className = "actions-mail-ignore";
    const bouton = document.createElement("button");
    bouton.type = "button";
    bouton.className = "bouton bouton-secondaire bouton-petit bouton-recuperer-mail-ignore";
    bouton.textContent = pieces.length > 1 ? "Récupérer les PDF" : "Récupérer le PDF";
    bouton.setAttribute(
      "aria-label",
      `${bouton.textContent} du mail « ${mail.objet || "sans objet"} »`
    );
    bouton.addEventListener("click", () => recupererMailIgnore(mail.cle, bouton));
    const boutonRetirer = document.createElement("button");
    boutonRetirer.type = "button";
    boutonRetirer.className = "bouton bouton-clair bouton-petit bouton-retirer-mail-ignore";
    boutonRetirer.textContent = "Retirer de la liste";
    boutonRetirer.setAttribute(
      "aria-label",
      `Retirer de la liste le mail « ${mail.objet || "sans objet"} »`
    );
    boutonRetirer.title = "Ne supprime ni le mail dans la boîte ni le PDF";
    boutonRetirer.addEventListener("click", () => retirerMailIgnore(mail.cle, boutonRetirer));
    actions.append(bouton, boutonRetirer);

    ligne.append(entete, objet, detail, actions);
    liste.appendChild(ligne);
  });
  rafraichirBoutonMailsIgnores(mails.length);
}

function viderAffichageMailsIgnores() {
  mailsIgnores.mails = [];
  const liste = document.getElementById("liste-mails-ignores");
  const compteur = document.getElementById("compteur-mails-ignores");
  const vide = document.getElementById("vide-mails-ignores");
  if (liste) {
    liste.innerHTML = "";
    liste.hidden = true;
  }
  if (compteur) compteur.textContent = "";
  if (vide) vide.hidden = true;
}

async function chargerMailsIgnores() {
  const api = window.pywebview && window.pywebview.api;
  if (!api || typeof api.lister_mails_ignores !== "function") return;
  const numero = ++mailsIgnores.requete;
  afficherNoteMailsIgnores("Chargement des mails…", false);
  try {
    const reponse = await api.lister_mails_ignores();
    if (numero !== mailsIgnores.requete) return;
    if (!reponse || reponse.ok === false) {
      mailsIgnores.mails = [];
      afficherNoteMailsIgnores(
        (reponse && reponse.message) || "La liste des mails n'a pas pu être chargée.",
        true
      );
      return;
    }
    mailsIgnores.mails = Array.isArray(reponse.mails) ? reponse.mails : [];
    afficherNoteMailsIgnores("", false);
    afficherListeMailsIgnores();
  } catch (erreur) {
    if (numero !== mailsIgnores.requete) return;
    mailsIgnores.mails = [];
    afficherNoteMailsIgnores(
      "La liste des mails n'a pas pu être chargée. Réessayez.",
      true
    );
  }
}

function ouvrirMailsIgnores() {
  if (!ouvrirCouche("voile-mails-ignores")) return;
  afficherNoteMailsIgnores("", false);
  viderAffichageMailsIgnores();
  const boutonFermer = document.getElementById("bouton-fermer-mails-ignores");
  if (boutonFermer) boutonFermer.focus();
  chargerMailsIgnores();
}

function fermerMailsIgnores() {
  mailsIgnores.requete += 1;
  fermerCouche("voile-mails-ignores");
}

async function agirSurMailIgnore(cle, bouton, options) {
  if (!cle || (bouton && bouton.disabled)) return;
  const api = window.pywebview && window.pywebview.api;
  if (!api || typeof api[options.action] !== "function") return;
  if (bouton) {
    bouton.disabled = true;
    if (options.libelleAttente) bouton.textContent = options.libelleAttente;
  }
  afficherNoteMailsIgnores(options.noteAttente, false);
  try {
    const reponse = await api[options.action](cle);
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    const succes = Boolean(reponse && reponse.ok);
    if (reponse && Array.isArray(reponse.mails)) {
      mailsIgnores.mails = reponse.mails;
    }
    afficherListeMailsIgnores();
    const message =
      (reponse && reponse.message) ||
      (succes ? options.messageSucces : options.messageEchec);
    afficherNoteMailsIgnores(message, !succes);
    afficherMessage(message, succes ? 4200 : 10000);
  } catch (erreur) {
    afficherListeMailsIgnores();
    afficherNoteMailsIgnores(options.messageEchec, true);
    afficherMessage(options.messageEchec, 10000);
  }
}

function recupererMailIgnore(cle, bouton) {
  return agirSurMailIgnore(cle, bouton, {
    action: "recuperer_mail_ignore",
    libelleAttente: "Récupération…",
    noteAttente: "Récupération du PDF…",
    messageSucces: "PDF récupéré. Vous pouvez lancer le tri.",
    messageEchec: "Le PDF n'a pas pu être récupéré. Réessayez.",
  });
}

function retirerMailIgnore(cle, bouton) {
  return agirSurMailIgnore(cle, bouton, {
    action: "retirer_mail_ignore",
    noteAttente: "Retrait du mail de la liste…",
    messageSucces: "Mail retiré de la liste. Aucun mail n'a été modifié dans la boîte.",
    messageEchec: "Le mail n'a pas pu être retiré de la liste. Réessayez.",
  });
}

/* Ligne « Dernière recherche : 09/12/2026 à 01:05 — 3 factures trouvées. » */
function afficherDerniereRecherche(reglages) {
  const zone = document.getElementById("derniere-recherche");
  if (!zone) return;

  const valeurs = reglages || {};
  const iso = String(valeurs.derniere_recherche || "");
  const nombre = Number(valeurs.derniere_recherche_nombre || 0);
  if (!iso) {
    zone.hidden = true;
    zone.textContent = "";
    return;
  }

  const [date, heure] = iso.split("T");
  const [annee, mois, jour] = String(date || "").split("-");
  const minutes = String(heure || "").slice(0, 5);
  const quand = jour && mois && annee
    ? `${jour}/${mois}/${annee}${minutes ? ` à ${minutes}` : ""}`
    : iso;

  let bilan;
  if (nombre > 1) bilan = `${nombre} factures trouvées`;
  else if (nombre === 1) bilan = "1 facture trouvée";
  else bilan = "Aucune nouvelle facture";

  zone.textContent = `Dernière recherche : ${quand} — ${bilan}.`;
  zone.hidden = false;
}

/* ------------------------------------- limite de date de la recherche (mois) */
const MOIS_FR = [
  "janvier", "février", "mars", "avril", "mai", "juin",
  "juillet", "août", "septembre", "octobre", "novembre", "décembre",
];

const plancher = { pret: false };

/* « 2023-09 » -> « septembre 2023 », pour parler comme l'utilisateur. */
function moisLisible(valeur) {
  const [annee, mois] = String(valeur || "").split("-");
  const nom = MOIS_FR[Number(mois) - 1];
  return nom && annee ? `${nom} ${annee}` : "";
}

function remplirPlancher() {
  const choixMois = document.getElementById("choix-plancher-mois");
  const choixAnnee = document.getElementById("choix-plancher-annee");
  if (!choixMois || !choixAnnee) return;

  if (!plancher.pret) {
    choixMois.innerHTML = MOIS_FR.map(
      (nom, index) => `<option value="${String(index + 1).padStart(2, "0")}">${nom}</option>`
    ).join("");
    const cetteAnnee = new Date().getFullYear();
    const annees = [];
    for (let annee = cetteAnnee; annee >= 2010; annee -= 1) annees.push(annee);
    choixAnnee.innerHTML = annees
      .map((annee) => `<option value="${annee}">${annee}</option>`)
      .join("");
    plancher.pret = true;
  }
}

function afficherPlancher(reglages) {
  remplirPlancher();
  const choixMois = document.getElementById("choix-plancher-mois");
  const choixAnnee = document.getElementById("choix-plancher-annee");
  if (!choixMois || !choixAnnee) return;

  const valeur = String((reglages || {}).recherche_depuis || "");
  const [annee, mois] = valeur.split("-");
  if (!annee || !mois) return;

  // Une année plus ancienne que la liste reste sélectionnable.
  if (![...choixAnnee.options].some((option) => option.value === annee)) {
    choixAnnee.insertAdjacentHTML(
      "beforeend",
      `<option value="${annee}">${annee}</option>`
    );
  }
  choixAnnee.value = annee;
  choixMois.value = mois;
}

async function enregistrerPlancher() {
  const choixMois = document.getElementById("choix-plancher-mois");
  const choixAnnee = document.getElementById("choix-plancher-annee");
  if (!choixMois || !choixAnnee) return;

  const valeur = `${choixAnnee.value}-${choixMois.value}`;
  try {
    const etat = await window.pywebview.api.definir_recherche_depuis(valeur);
    if (etat) appliquerEtat(etat);
    afficherMessage(
      `Recherche limitée aux factures reçues depuis ${moisLisible(valeur)}.`
    );
  } catch (erreur) {
    afficherMessage("La limite de date n'a pas pu être enregistrée.");
  }
}

/* ------------------------------------------------- mes factures (recherche) */
const mesFactures = {
  minuterie: null,
  requete: 0,
  exportEnCours: false,
  selectionExportable: false,
};

function lireFiltresFactures() {
  const valeur = (id) => {
    const element = document.getElementById(id);
    return element ? String(element.value || "").trim() : "";
  };
  return {
    fournisseur: valeur("filtre-fournisseur"),
    date_debut: valeur("filtre-debut"),
    date_fin: valeur("filtre-fin"),
    type_document: valeur("filtre-type"),
    montant_min: valeur("filtre-montant-min"),
    montant_max: valeur("filtre-montant-max"),
    pdf: valeur("filtre-pdf"),
  };
}

function filtresFacturesActifs(filtres) {
  const valeurs = filtres || lireFiltresFactures();
  return Object.values(valeurs).some((valeur) => String(valeur || "").trim() !== "");
}

function reinitialiserChampsFiltresFactures() {
  [
    "filtre-fournisseur",
    "filtre-debut",
    "filtre-fin",
    "filtre-type",
    "filtre-montant-min",
    "filtre-montant-max",
    "filtre-pdf",
  ].forEach((id) => {
    const element = document.getElementById(id);
    if (element) element.value = "";
  });
}

function majSelectFournisseursFactures(fournisseurs) {
  const select = document.getElementById("filtre-fournisseur");
  if (!select || !Array.isArray(fournisseurs)) return;
  const courant = select.value;
  select.innerHTML = "";
  const tous = document.createElement("option");
  tous.value = "";
  tous.textContent = "Tous les fournisseurs";
  select.appendChild(tous);
  fournisseurs.forEach((nom) => {
    const valeur = String(nom || "").trim();
    if (!valeur) return;
    const option = document.createElement("option");
    option.value = valeur;
    option.textContent = valeur;
    select.appendChild(option);
  });
  if ([...select.options].some((option) => option.value === courant)) {
    select.value = courant;
  }
}

function effacerNoteExportFactures() {
  const note = document.getElementById("note-export-factures");
  if (note) {
    note.textContent = "";
    note.hidden = true;
  }
}

function ouvrirMesFactures() {
  if (!ouvrirCouche("voile-factures")) return;
  reinitialiserChampsFiltresFactures();
  effacerNoteExportFactures();
  const champ = document.getElementById("champ-recherche-facture");
  if (champ) {
    champ.value = "";
    champ.focus();
  }
  chargerMesFactures("");
}

function annulerRechercheFactures() {
  clearTimeout(mesFactures.minuterie);
  mesFactures.minuterie = null;
  mesFactures.requete += 1;
}

function fermerMesFactures() {
  annulerRechercheFactures();
  fermerCouche("voile-factures");
}

function afficherMesFactures(reponse, texte) {
  const liste = document.getElementById("liste-recherche-factures");
  const compteur = document.getElementById("compteur-factures");
  const vide = document.getElementById("vide-recherche-factures");
  const boutonExport = document.getElementById("bouton-exporter-factures");
  const noteFiltres = document.getElementById("note-filtres-factures");
  if (!liste || !compteur || !vide) return;

  majSelectFournisseursFactures(reponse.fournisseurs);
  const filtres = lireFiltresFactures();
  const rechercheActive = Boolean(String(texte || "").trim());
  const filtresActifs = filtresFacturesActifs(filtres);
  const activite = rechercheActive || filtresActifs;
  const resultats = reponse.resultats || [];
  const total = Number(reponse.total || 0);
  const totalFiltres = Number.isFinite(Number(reponse.total_filtres))
    ? Number(reponse.total_filtres)
    : resultats.length;
  mesFactures.selectionExportable = false;
  if (boutonExport) boutonExport.disabled = true;
  if (noteFiltres) {
    noteFiltres.textContent = reponse.erreur || "";
    noteFiltres.hidden = !reponse.erreur;
  }
  liste.innerHTML = "";
  vide.hidden = true;

  if (reponse.erreur) {
    compteur.textContent = "Corrigez les filtres pour afficher les factures.";
    return;
  }

  if (!total) {
    compteur.textContent =
      "Aucune facture enregistrée pour le moment. Lancez un tri pour commencer.";
    return;
  }

  if (!resultats.length) {
    const portee = filtresActifs
      ? "à cette recherche ou à ces filtres"
      : "à cette recherche";
    compteur.textContent =
      total > 1
        ? `Vos ${total} factures sont enregistrées, mais aucune ne correspond ${portee}.`
        : `Votre facture enregistrée ne correspond pas ${portee}.`;
    vide.textContent = filtresActifs
      ? "Aucune facture ne correspond à cette recherche ou à ces filtres."
      : "Aucune facture ne correspond à cette recherche.";
    vide.hidden = false;
    return;
  }

  if (activite) {
    compteur.textContent =
      totalFiltres > 1
        ? `${totalFiltres} factures trouvées sur ${total}.`
        : `1 facture trouvée sur ${total}.`;
  } else {
    compteur.textContent =
      total > 1
        ? `Vos ${total} factures, de la plus récente à la plus ancienne.`
        : "Votre facture enregistrée.";
  }
  if (reponse.tronque) {
    compteur.textContent +=
      " Affinez la recherche ou les filtres, ou exportez toute la sélection.";
  }
  mesFactures.selectionExportable = totalFiltres > 0;
  if (boutonExport) boutonExport.disabled = !mesFactures.selectionExportable;

  resultats.forEach((facture) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-facture ligne-recherche";

    const date = document.createElement("span");
    date.className = "date-facture";
    date.textContent = dateFrancaise(facture.date);

    const estAvoir = Boolean(facture.avoir);
    const statutPaiement = estAvoir
      ? "avoir"
      : facture.statut ||
        (facture.payee ? "payee" : facture.en_retard ? "en_retard" : "a_payer");
    const estPayee = statutPaiement === "payee";

    const nom = document.createElement("strong");
    nom.className = "nom-fournisseur";
    nom.textContent = facture.fournisseur || "Fournisseur";
    if (!estAvoir) {
      const etiquettePaiement = document.createElement("span");
      etiquettePaiement.className = `etiquette-paiement etat-${statutPaiement.replace("_", "-")}`;
      etiquettePaiement.textContent =
        statutPaiement === "payee"
          ? "Payée"
          : statutPaiement === "en_retard"
            ? "En retard"
            : "À payer";
      nom.append(etiquettePaiement);
    }
    if (Array.isArray(facture.taux_sans_compte) && facture.taux_sans_compte.length) {
      const alerteTva = document.createElement("span");
      alerteTva.className = "etiquette-tva";
      alerteTva.textContent = "TVA à corriger";
      alerteTva.title =
        "Taux de TVA sans compte comptable : corrigez-le pour débloquer l'export.";
      nom.append(alerteTva);
    }

    const numero = document.createElement("span");
    numero.className = "numero-facture";
    numero.textContent = facture.numero ? `n° ${facture.numero}` : "";

    const montant = document.createElement("span");
    montant.className = "montant-facture";
    if (facture.avoir) {
      ligne.classList.add("est-avoir");
      montant.textContent = `Avoir ${euro(Math.abs(Number(facture.montant || 0)))}`;
    } else {
      montant.textContent = euro(facture.montant);
    }

    let detailPaiement = null;
    if (!estAvoir) {
      const morceaux = [];
      if (estPayee) {
        morceaux.push(`Payée le ${dateFrancaise(facture.date_paiement)}`);
        if (facture.date_echeance) {
          morceaux.push(`échéance du ${dateFrancaise(facture.date_echeance)}`);
        }
      } else if (facture.date_echeance) {
        morceaux.push(`Échéance le ${dateFrancaise(facture.date_echeance)}`);
        if (statutPaiement === "en_retard") {
          const jours = Number(facture.jours_retard || 0);
          morceaux.push(`en retard de ${jours} jour${jours > 1 ? "s" : ""}`);
        }
      }
      if (morceaux.length) {
        detailPaiement = document.createElement("span");
        detailPaiement.className = "detail-paiement-facture";
        detailPaiement.textContent = morceaux.join(" — ");
      }
    }

    const actions = document.createElement("div");
    actions.className = "actions-facture";

    if (!estAvoir) {
      const paiement = document.createElement("button");
      paiement.type = "button";
      paiement.className = "bouton bouton-secondaire bouton-ouvrir-facture bouton-paiement-facture";
      paiement.textContent = estPayee ? "Marquer à payer" : "Marquer payée";
      paiement.title = estPayee
        ? "Retirer la date de paiement"
        : "Enregistrer le paiement à la date d'aujourd'hui";
      paiement.addEventListener("click", () =>
        changerPaiementFacture(facture, !estPayee, paiement)
      );
      actions.append(paiement);
    }

    const ouvrir = document.createElement("button");
    ouvrir.type = "button";
    ouvrir.className = "bouton bouton-secondaire bouton-ouvrir-facture";
    if (facture.a_pdf) {
      ouvrir.textContent = "Ouvrir le PDF";
      ouvrir.addEventListener("click", () => ouvrirFactureEnregistree(facture.id));
    } else {
      ouvrir.textContent = "PDF introuvable";
      ouvrir.disabled = true;
    }

    const corriger = document.createElement("button");
    corriger.type = "button";
    corriger.className = "bouton bouton-secondaire bouton-ouvrir-facture";
    corriger.textContent = "Corriger";
    corriger.title = "Réparer une erreur de lecture sur cette facture";
    corriger.addEventListener("click", () => ouvrirCorrection(facture));

    const annuler = document.createElement("button");
    annuler.type = "button";
    annuler.className = "bouton bouton-clair bouton-ouvrir-facture bouton-annuler-facture";
    annuler.textContent = "Annuler";
    annuler.title = "Retirer cette facture des tableaux";
    annuler.addEventListener("click", () => ouvrirAnnulation(facture));

    actions.append(ouvrir, corriger, annuler);
    ligne.append(date, nom, numero, montant);
    if (detailPaiement) ligne.append(detailPaiement);
    ligne.append(actions);
    liste.appendChild(ligne);
  });
}

async function changerPaiementFacture(facture, payee, bouton) {
  if (!facture) return;
  if (bouton) bouton.disabled = true;
  const datePaiement = payee ? dateAujourdHuiIso() : "";
  try {
    const reponse = await window.pywebview.api.modifier_paiement_facture(
      facture.id,
      facture.date_echeance || "",
      datePaiement
    );
    if (reponse && reponse.ok) {
      if (reponse.etat) appliquerEtat(reponse.etat);
      afficherMessage(
        reponse.message ||
          (payee ? "Facture marquée payée." : "Facture marquée à payer.")
      );
      const voile = document.getElementById("voile-factures");
      if (voile && !voile.hidden) rechargerMesFactures();
    } else {
      if (bouton) bouton.disabled = false;
      afficherMessage(
        (reponse && reponse.message) || "Le paiement n'a pas pu être enregistré."
      );
    }
  } catch (erreur) {
    if (bouton) bouton.disabled = false;
    afficherMessage("Le paiement n'a pas pu être enregistré. Réessayez dans un instant.");
  }
}

/* ------------------------------------- corriger ou annuler une facture ---- */
const correction = {
  facture: null,
  annulation: null,
  texteListe: null,
  mode: null,
  revenirValidation: false,
  paiementInitial: null,
};

function majBlocPaiement() {
  const bloc = document.getElementById("bloc-paiement");
  if (!bloc) return;
  const type = document.getElementById("corriger-type");
  const statut = document.getElementById("corriger-statut-paiement");
  const blocDate = document.getElementById("bloc-date-paiement");
  const champDate = document.getElementById("corriger-date-paiement");
  const masquer =
    correction.mode === "validation" || Boolean(type && type.value === "AVOIR");
  bloc.hidden = masquer;
  if (blocDate) {
    const payee = !masquer && Boolean(statut) && statut.value === "payee";
    blocDate.hidden = !payee;
    if (payee && champDate && !champDate.value) {
      champDate.value = dateAujourdHuiIso();
    }
  }
}

// « Corriger » et « Annuler » remplacent la liste : jamais deux fenetres
// superposees. On retrouve la liste, et sa recherche, en revenant.
function fermerListeFactures() {
  const liste = document.getElementById("voile-factures");
  if (!liste || liste.hidden) return null;
  const champ = document.getElementById("champ-recherche-facture");
  const texte = champ ? champ.value : "";
  annulerRechercheFactures();
  fermerCouche("voile-factures");
  return texte;
}

function rouvrirListeFactures(texte) {
  if (texte === null) return;
  const champ = document.getElementById("champ-recherche-facture");
  if (!ouvrirCouche("voile-factures")) return;
  if (champ) {
    champ.value = texte;
    champ.focus();
  }
  chargerMesFactures(texte);
}

function ouvrirCorrection(facture, mode = "facture") {
  correction.facture = facture;
  correction.mode = mode;
  if (mode === "validation") {
    correction.revenirValidation = true;
    correction.texteListe = null;
    fermerCouche("voile-validation");
  } else {
    correction.revenirValidation = false;
    correction.texteListe = fermerListeFactures();
  }
  const titreCorriger = document.getElementById("titre-corriger");
  if (titreCorriger) {
    titreCorriger.textContent =
      mode === "validation"
        ? "Corriger la facture avant de la valider"
        : "Corriger une facture";
  }
  const boutonEnregistrer = document.getElementById("bouton-enregistrer-correction");
  if (boutonEnregistrer) {
    boutonEnregistrer.textContent =
      mode === "validation" ? "Corriger et valider" : "Enregistrer la correction";
  }
  document.getElementById("corriger-fournisseur").value = facture.fournisseur || "";
  document.getElementById("corriger-numero").value = facture.numero || "";
  document.getElementById("corriger-date").value = facture.date || "";
  document.getElementById("corriger-montant").value = String(
    Math.abs(Number(facture.montant || 0))
  )
    .replace(".", ",");
  document.getElementById("corriger-type").value = facture.avoir ? "AVOIR" : "FACTURE";
  const echeanceInitiale = facture.date_echeance || "";
  const paiementInitial = facture.date_paiement || "";
  correction.paiementInitial = {
    echeance: echeanceInitiale,
    paiement: paiementInitial,
  };
  const champEcheance = document.getElementById("corriger-echeance");
  const choixStatutPaiement = document.getElementById("corriger-statut-paiement");
  const champDatePaiement = document.getElementById("corriger-date-paiement");
  if (champEcheance) champEcheance.value = echeanceInitiale;
  if (choixStatutPaiement) {
    choixStatutPaiement.value = paiementInitial ? "payee" : "a_payer";
  }
  if (champDatePaiement) champDatePaiement.value = paiementInitial;
  majBlocPaiement();
  document.getElementById("note-correction").textContent = "";
  const blocOrigine = document.getElementById("bloc-origine-avoir");
  const origineAvoir = document.getElementById("corriger-numero-origine");
  if (origineAvoir) origineAvoir.value = facture.numero_origine || "";
  if (blocOrigine) blocOrigine.hidden = mode !== "validation";
  const blocIdentite = document.getElementById("bloc-identite");
  if (blocIdentite) blocIdentite.hidden = mode !== "validation";
  document.getElementById("corriger-destinataire").value = facture.destinataire || "";
  document.getElementById("corriger-siren").value = facture.siren || "";
  document.getElementById("corriger-tva").value = facture.numero_tva || "";
  document.getElementById("corriger-iban").value = facture.iban || "";
  const blocTaux = document.getElementById("bloc-taux-tva");
  const choixTaux = document.getElementById("corriger-taux-tva");
  const noteTaux = document.getElementById("note-taux-tva");
  const tauxSansCompte = Array.isArray(facture.taux_sans_compte)
    ? facture.taux_sans_compte
    : [];
  if (choixTaux) choixTaux.value = "";
  if (blocTaux) blocTaux.hidden = tauxSansCompte.length === 0;
  if (noteTaux) {
    noteTaux.textContent = tauxSansCompte.length
      ? `Cette facture utilise un ou plusieurs taux de TVA sans compte comptable (${
          tauxSansCompte
            .map((taux) => `${String(taux).replace(".", ",")} %`)
            .join(", ")
        }). Choisissez un taux avec compte comptable : il s'applique aux lignes concernées, le montant TTC ne change pas, le HT et la TVA sont recalculés.`
      : "";
  }
  if (!ouvrirCouche("voile-corriger")) return;
  document.getElementById("corriger-fournisseur").focus();
}

function fermerCorrection(revenir = false) {
  const texte = correction.texteListe;
  const validation = correction.revenirValidation;
  correction.facture = null;
  correction.texteListe = null;
  correction.revenirValidation = false;
  correction.mode = null;
  correction.paiementInitial = null;
  fermerCouche("voile-corriger");
  if (revenir) {
    if (validation) ouvrirValidation();
    else rouvrirListeFactures(texte);
  }
}

async function enregistrerCorrection() {
  const facture = correction.facture;
  if (!facture) return;
  const modeValidation = correction.mode === "validation";
  const note = document.getElementById("note-correction");
  const bouton = document.getElementById("bouton-enregistrer-correction");
  bouton.disabled = true;
  note.textContent = "Enregistrement…";
  try {
    const argumentsCorrection = [
      facture.id,
      document.getElementById("corriger-fournisseur").value.trim(),
      document.getElementById("corriger-numero").value.trim(),
      document.getElementById("corriger-date").value,
      document.getElementById("corriger-montant").value.trim(),
      document.getElementById("corriger-type").value,
      document.getElementById("corriger-taux-tva").value,
    ];
    if (modeValidation) {
      argumentsCorrection.push(
        document.getElementById("corriger-numero-origine").value.trim(),
        document.getElementById("corriger-destinataire").value.trim(),
        document.getElementById("corriger-siren").value.trim(),
        document.getElementById("corriger-tva").value.trim(),
        document.getElementById("corriger-iban").value.trim()
      );
    } else if (document.getElementById("corriger-type").value !== "AVOIR") {
      const statutPaiement = document.getElementById("corriger-statut-paiement").value;
      const champDatePaiement = document.getElementById("corriger-date-paiement");
      const dateEcheance = document.getElementById("corriger-echeance").value;
      const datePaiement = statutPaiement === "payee" ? champDatePaiement.value : "";
      if (statutPaiement === "payee" && !datePaiement) {
        note.textContent =
          "Indiquez la date de paiement, ou choisissez « À payer ».";
        return;
      }
      const initial = correction.paiementInitial || { echeance: "", paiement: "" };
      if (dateEcheance !== initial.echeance || datePaiement !== initial.paiement) {
        argumentsCorrection.push(dateEcheance, datePaiement);
      }
    }
    const reponse = modeValidation
      ? await window.pywebview.api.corriger_facture_a_valider(...argumentsCorrection)
      : await window.pywebview.api.corriger_facture(...argumentsCorrection);
    if (reponse && reponse.ok) {
      fermerCorrection();
      if (reponse.etat) appliquerEtat(reponse.etat);
      afficherMessage(reponse.message || "La facture est corrigée.");
      if (modeValidation) {
        if (etatInterface.aValider > 0 || !reponse.etat) ouvrirValidation();
      } else {
        rechargerMesFactures();
      }
    } else {
      note.textContent = (reponse && reponse.message) || "La correction n'a pas abouti.";
    }
  } catch (erreur) {
    note.textContent = "La correction n'a pas abouti. Réessayez dans un instant.";
  } finally {
    bouton.disabled = false;
  }
}

function ouvrirAnnulation(facture) {
  correction.annulation = facture;
  correction.texteListe = fermerListeFactures();
  const montant = euro(Math.abs(Number(facture.montant || 0)));
  document.getElementById("texte-annuler").textContent =
    `Voulez-vous vraiment retirer la facture n° ${facture.numero || "—"} de ` +
    `${facture.fournisseur || "ce fournisseur"}, du ${dateFrancaise(facture.date)} ` +
    `(${montant}) ? Elle disparaîtra des tableaux et du dossier de votre comptable.`;
  if (!ouvrirCouche("voile-annuler")) return;
  document.getElementById("bouton-garder-facture").focus();
}

function fermerAnnulation(revenir = false) {
  const texte = correction.texteListe;
  correction.annulation = null;
  correction.texteListe = null;
  fermerCouche("voile-annuler");
  if (revenir) rouvrirListeFactures(texte);
}

async function confirmerAnnulation() {
  const facture = correction.annulation;
  if (!facture) return;
  const bouton = document.getElementById("bouton-confirmer-annulation");
  bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.annuler_facture(facture.id);
    if (reponse && reponse.ok) {
      fermerAnnulation();
      appliquerEtat(reponse.etat);
      afficherMessage(reponse.message || "La facture a été annulée.");
      rechargerMesFactures();
    } else {
      fermerAnnulation();
      afficherMessage(
        (reponse && reponse.message) || "La facture n'a pas pu être annulée."
      );
    }
  } catch (erreur) {
    afficherMessage("La facture n'a pas pu être annulée. Réessayez dans un instant.");
  } finally {
    bouton.disabled = false;
  }
}

function rechargerMesFactures() {
  const champ = document.getElementById("champ-recherche-facture");
  chargerMesFactures(champ ? champ.value : "");
}

async function chargerMesFactures(texte = "") {
  const numero = ++mesFactures.requete;
  effacerNoteExportFactures();
  const filtres = lireFiltresFactures();
  try {
    const reponse = await window.pywebview.api.rechercher_dans_mes_factures(
      texte,
      filtres
    );
    if (numero !== mesFactures.requete) return;
    afficherMesFactures(reponse || {}, texte);
  } catch (erreur) {
    if (numero !== mesFactures.requete) return;
    afficherMessage("La recherche n'a pas pu aboutir. Réessayez.");
  }
}

async function exporterSelectionFactures() {
  if (mesFactures.exportEnCours || !mesFactures.selectionExportable) return;
  const bouton = document.getElementById("bouton-exporter-factures");
  const note = document.getElementById("note-export-factures");
  const champ = document.getElementById("champ-recherche-facture");
  const texte = champ ? champ.value : "";
  const filtres = lireFiltresFactures();
  mesFactures.exportEnCours = true;
  if (bouton) bouton.disabled = true;
  if (note) {
    note.textContent = "Préparation de l'export…";
    note.hidden = false;
  }
  try {
    const reponse = await window.pywebview.api.exporter_selection_factures(
      texte,
      filtres
    );
    if (reponse && reponse.ok) {
      const message =
        reponse.message ||
        `Export enregistré : ${reponse.nombre || 0} facture(s).`;
      if (note) {
        note.textContent = message;
        note.hidden = false;
      }
    } else if (reponse && reponse.annule) {
      if (note) {
        note.textContent = "";
        note.hidden = true;
      }
    } else {
      if (note) {
        note.textContent =
          (reponse && reponse.message) ||
          "L'export n'a pas pu être enregistré.";
        note.hidden = false;
      }
    }
  } catch (erreur) {
    if (note) {
      note.textContent =
        "L'export n'a pas pu être enregistré. Réessayez dans un instant.";
      note.hidden = false;
    }
  } finally {
    mesFactures.exportEnCours = false;
    if (bouton) bouton.disabled = !mesFactures.selectionExportable;
  }
}

async function ouvrirFactureEnregistree(identifiant) {
  try {
    const reponse = await window.pywebview.api.ouvrir_facture(identifiant);
    if (!reponse || !reponse.ok) {
      afficherMessage(
        (reponse && reponse.message) || "Le PDF n'a pas pu être ouvert."
      );
    }
  } catch (erreur) {
    afficherMessage("Le PDF n'a pas pu être ouvert.");
  }
}

/* ------------------------- validation humaine avant comptabilisation ---- */
const validationFactures = {
  factureARefuser: null,
  chargement: 0,
};

function majBoutonValidation() {
  const nb = Number(etatInterface.aValider || 0);
  const valeur = document.getElementById("resultat-a-valider");
  if (valeur) valeur.textContent = String(nb);
  const bouton = document.getElementById("bouton-valider-factures");
  if (bouton) bouton.hidden = nb < 1;
}

function ouvrirValidation() {
  if (!ouvrirCouche("voile-validation")) return;
  chargerValidation();
}

function fermerValidation() {
  fermerCouche("voile-validation");
}

function boutonValidation(texte, classes, action) {
  const bouton = document.createElement("button");
  bouton.type = "button";
  bouton.className = `bouton ${classes} bouton-ouvrir-facture`;
  bouton.textContent = texte;
  bouton.addEventListener("click", action);
  return bouton;
}

function afficherValidation(reponse) {
  const liste = document.getElementById("liste-validation");
  const compteur = document.getElementById("compteur-validation");
  const vide = document.getElementById("vide-validation");
  if (!liste || !compteur || !vide) return;
  const factures = (reponse && reponse.factures) || [];
  liste.innerHTML = "";
  vide.hidden = true;
  if (reponse && reponse.message) {
    compteur.textContent = reponse.message;
    vide.hidden = false;
    return;
  }
  if (!factures.length) {
    compteur.textContent = "";
    vide.hidden = false;
    return;
  }
  compteur.textContent =
    factures.length > 1
      ? `${factures.length} factures attendent votre décision.`
      : "1 facture attend votre décision.";

  factures.forEach((facture) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-validation";
    ligne.dataset.id = String(facture.id);

    const entete = document.createElement("div");
    entete.className = "entete-validation";

    const texte = document.createElement("div");
    texte.className = "texte-validation";
    const nom = document.createElement("strong");
    nom.textContent = facture.fournisseur || "Fournisseur";
    const details = document.createElement("span");
    const morceaux = [];
    if (facture.date) morceaux.push(`du ${dateFrancaise(facture.date)}`);
    if (facture.numero) morceaux.push(`n° ${facture.numero}`);
    if (Array.isArray(facture.taux_sans_compte) && facture.taux_sans_compte.length) {
      morceaux.push("TVA à corriger");
    }
    details.textContent = morceaux.join(" — ");
    texte.append(nom, details);

    const montant = document.createElement("span");
    montant.className = "montant-facture";
    montant.textContent = facture.avoir
      ? `Avoir ${euro(Math.abs(Number(facture.montant || 0)))}`
      : euro(facture.montant);
    if (facture.avoir) ligne.classList.add("est-avoir");
    entete.append(texte, montant);

    const motifs = document.createElement("ul");
    motifs.className = "motifs-validation";
    const listeMotifs = facture.motifs || [];
    listeMotifs.forEach((motif) => {
      const item = document.createElement("li");
      item.textContent = motif;
      motifs.appendChild(item);
    });
    if (!listeMotifs.length) motifs.hidden = true;

    const actions = document.createElement("div");
    actions.className = "actions-validation";

    const ouvrir = boutonValidation(
      facture.a_pdf ? "Ouvrir le PDF" : "PDF introuvable",
      "bouton-secondaire",
      () => ouvrirFactureAValider(facture)
    );
    if (!facture.a_pdf) ouvrir.disabled = true;

    const valider = boutonValidation("Valider", "bouton-principal", () =>
      validerFactureEnAttente(facture, valider)
    );
    valider.dataset.action = "valider";

    const corriger = boutonValidation("Corriger", "bouton-secondaire", () =>
      ouvrirCorrection(facture, "validation")
    );
    corriger.dataset.action = "corriger";

    const refuser = boutonValidation(
      "Refuser",
      "bouton-clair bouton-annuler-facture",
      () => demanderRefusFacture(facture)
    );
    refuser.dataset.action = "refuser";

    actions.append(ouvrir, valider, corriger, refuser);
    ligne.append(entete, motifs, actions);
    liste.appendChild(ligne);
  });
}

async function chargerValidation() {
  const jeton = ++validationFactures.chargement;
  try {
    const reponse = await window.pywebview.api.lister_factures_a_valider();
    if (jeton !== validationFactures.chargement) return;
    afficherValidation(reponse || {});
  } catch (erreur) {
    if (jeton !== validationFactures.chargement) return;
    afficherMessage("La liste des factures à valider n'a pas pu être chargée.");
  }
}

async function ouvrirFactureAValider(facture) {
  try {
    const reponse = await window.pywebview.api.ouvrir_facture_a_valider(facture.id);
    if (!reponse || !reponse.ok) {
      afficherMessage((reponse && reponse.message) || "Le PDF n'a pas pu être ouvert.");
    }
  } catch (erreur) {
    afficherMessage("Le PDF n'a pas pu être ouvert.");
  }
}

async function validerFactureEnAttente(facture, bouton) {
  if (bouton) bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.valider_facture(facture.id);
    if (reponse && reponse.ok) {
      if (reponse.etat) appliquerEtat(reponse.etat);
      afficherMessage(reponse.message || "La facture est validée.");
      if (etatInterface.aValider < 1) fermerValidation();
      else chargerValidation();
    } else {
      if (bouton) bouton.disabled = false;
      afficherMessage(
        (reponse && reponse.message) || "La facture n'a pas pu être validée."
      );
    }
  } catch (erreur) {
    if (bouton) bouton.disabled = false;
    afficherMessage("La facture n'a pas pu être validée. Réessayez dans un instant.");
  }
}

function demanderRefusFacture(facture) {
  validationFactures.factureARefuser = facture;
  const texte = document.getElementById("texte-refuser");
  const montant = euro(Math.abs(Number(facture.montant || 0)));
  if (texte) {
    texte.textContent =
      `Voulez-vous vraiment refuser la facture n° ${facture.numero || "—"} de ` +
      `${facture.fournisseur || "ce fournisseur"}, du ${dateFrancaise(facture.date)} ` +
      `(${montant}) ? Elle ne sera pas comptabilisée.`;
  }
  fermerValidation();
  if (!ouvrirCouche("voile-refuser")) return;
  const bouton = document.getElementById("bouton-annuler-refus");
  if (bouton) bouton.focus();
}

function fermerRefus(revenir = false) {
  validationFactures.factureARefuser = null;
  fermerCouche("voile-refuser");
  if (revenir) ouvrirValidation();
}

async function confirmerRefusFacture() {
  const facture = validationFactures.factureARefuser;
  if (!facture) return;
  const bouton = document.getElementById("bouton-confirmer-refus");
  if (bouton) bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.refuser_facture(facture.id);
    if (reponse && reponse.ok) {
      fermerRefus();
      if (reponse.etat) appliquerEtat(reponse.etat);
      afficherMessage(reponse.message || "La facture est refusée.");
      if (etatInterface.aValider > 0) ouvrirValidation();
    } else {
      afficherMessage(
        (reponse && reponse.message) || "La facture n'a pas pu être refusée."
      );
    }
  } catch (erreur) {
    afficherMessage("La facture n'a pas pu être refusée. Réessayez dans un instant.");
  } finally {
    if (bouton) bouton.disabled = false;
  }
}

/* ------------------------------- tri automatique quotidien (étape 2) ----- */
const triAuto = {
  actif: false,
  disponible: true,
  pret: false,
};

function creneau(select, valeur) {
  if (!select) return;
  if (!Array.from(select.options).some((option) => option.value === valeur)) {
    const option = document.createElement("option");
    option.value = valeur;
    option.textContent = valeur;
    select.appendChild(option);
    // L'option doit rester dans l'ordre de la liste.
    Array.from(select.options)
      .sort((a, b) => Number(a.value) - Number(b.value))
      .forEach((element) => select.appendChild(element));
  }
  select.value = valeur;
}

function remplirCreneaux(heures, minutes) {
  const champHeure = document.getElementById("champ-heure-auto");
  const champMinute = document.getElementById("champ-minute-auto");
  if (!champHeure || !champMinute) return;

  if (!triAuto.pret) {
    for (let h = 0; h < 24; h += 1) {
      const option = document.createElement("option");
      option.value = String(h).padStart(2, "0");
      option.textContent = String(h).padStart(2, "0");
      champHeure.appendChild(option);
    }
    for (let m = 0; m < 60; m += 15) {
      const option = document.createElement("option");
      option.value = String(m).padStart(2, "0");
      option.textContent = String(m).padStart(2, "0");
      champMinute.appendChild(option);
    }
    triAuto.pret = true;
  }

  creneau(champHeure, String(heures).padStart(2, "0"));
  creneau(champMinute, String(minutes).padStart(2, "0"));
}

function afficherTriAuto(infos) {
  const curseur = document.getElementById("curseur-auto");
  const detail = document.getElementById("detail-auto");
  const champHeure = document.getElementById("champ-heure-auto");
  const champMinute = document.getElementById("champ-minute-auto");
  if (!curseur || !detail || !champHeure || !champMinute) return;

  triAuto.disponible = Boolean(infos.auto_disponible);
  triAuto.actif = Boolean(infos.auto_actif);

  const [heures, minutes] = String(infos.auto_heure || "18:00").split(":");
  remplirCreneaux(Number(heures || 18), Number(minutes || 0));

  curseur.setAttribute("aria-checked", triAuto.actif ? "true" : "false");
  curseur.disabled = !triAuto.disponible;
  champHeure.disabled = !triAuto.disponible;
  champMinute.disabled = !triAuto.disponible;

  if (!triAuto.disponible) {
    detail.textContent = "Le tri automatique n'est pas disponible sur cet ordinateur.";
  } else if (triAuto.actif) {
    detail.textContent =
      `Activé : l'ordinateur trie tout seul chaque jour à ${heures}:${minutes}, même fenêtre fermée.`;
  } else {
    detail.textContent = "Désactivé : le tri ne démarre que lorsque vous cliquez sur le bouton.";
  }

  const prochain = document.getElementById("prochain-tri-auto");
  if (prochain) {
    const texte = infos.auto_prochain || "";
    prochain.hidden = !(triAuto.actif && texte);
    prochain.textContent = texte ? `Prochain tri : ${texte}.` : "";
  }

  const dernier = document.getElementById("dernier-tri-auto");
  if (dernier) {
    const texte = infos.auto_dernier_texte || "";
    dernier.hidden = !texte;
    dernier.textContent = texte ? `Dernier tri automatique : ${texte}.` : "";
  }
}

function heureAutoChoisie() {
  const heures = Number(document.getElementById("champ-heure-auto").value || 18);
  const minutes = Number(document.getElementById("champ-minute-auto").value || 0);
  return [heures, minutes];
}

async function basculerTriAuto() {
  const curseur = document.getElementById("curseur-auto");
  if (!curseur || !triAuto.disponible) return;
  curseur.disabled = true;
  try {
    let reponse;
    if (triAuto.actif) {
      reponse = await window.pywebview.api.desactiver_tri_auto();
    } else {
      const [heures, minutes] = heureAutoChoisie();
      reponse = await window.pywebview.api.activer_tri_auto(heures, minutes);
    }
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    afficherMessage((reponse && reponse.message) || "Réglage enregistré.");
  } catch (erreur) {
    afficherMessage("Le réglage n'a pas pu être enregistré. Réessayez.");
  } finally {
    curseur.disabled = !triAuto.disponible;
  }
}

async function changerHeureAuto() {
  if (!triAuto.actif) return;
  const [heures, minutes] = heureAutoChoisie();
  try {
    const reponse = await window.pywebview.api.activer_tri_auto(heures, minutes);
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    afficherMessage((reponse && reponse.message) || "Heure enregistrée.");
  } catch (erreur) {
    afficherMessage("L'heure n'a pas pu être enregistrée. Réessayez.");
  }
}

/* ------------------------------------- sauvegardes (fin de l'étape 3) ----- */
function afficherCopieSauvegarde(reglages) {
  const detail = document.getElementById("detail-copie-sauvegarde");
  if (!detail) return;
  const chemin = (reglages && reglages.dossier_copie_sauvegardes) || "";
  detail.textContent = chemin
    ? `Copie chiffrée vers : ${chemin} (sous-dossier sauvegardes_factures). La clé n'est jamais copiée.`
    : "Aucun dossier choisi. La clé n'est jamais copiée.";
  const bouton = document.getElementById("bouton-oublier-copie");
  if (bouton) bouton.hidden = !chemin;
}

function afficherSauvegarde(infos) {
  const detail = document.getElementById("detail-sauvegarde");
  if (!detail) return;
  detail.textContent =
    infos.sauvegarde_texte ||
    "Une copie de sécurité se fait automatiquement chaque semaine, sans attendre une ouverture ou un tri.";

  const prochaine = document.getElementById("prochaine-sauvegarde");
  if (prochaine) {
    const texte = infos.sauvegarde_prochaine || "";
    prochaine.hidden = !texte;
    prochaine.textContent = texte;
  }
}

async function sauvegarderMaintenant() {
  const bouton = document.getElementById("bouton-sauvegarder");
  if (!bouton) return;
  bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.sauvegarder_maintenant();
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    const texte = (reponse && reponse.message) || "Sauvegarde terminée.";
    afficherMessage(texte, texte.toLowerCase().includes("copie") ? 10000 : 4200);
  } catch (erreur) {
    afficherMessage("La sauvegarde n'a pas pu se faire. Réessayez.");
  } finally {
    bouton.disabled = false;
  }
}

async function choisirCopieSauvegardes() {
  const bouton = document.getElementById("bouton-choisir-copie");
  if (bouton) bouton.disabled = true;
  try {
    const etat = await window.pywebview.api.choisir_dossier("dossier_copie_sauvegardes");
    if (etat) appliquerEtat(etat);
    if (etat && etat.message) afficherMessage(etat.message, 8000);
  } catch (erreur) {
    afficherMessage("Le dossier de copie n'a pas pu être enregistré.");
  } finally {
    if (bouton) bouton.disabled = false;
  }
}

async function oublierCopieSauvegardes() {
  try {
    const reponse = await window.pywebview.api.oublier_copie_sauvegardes();
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    afficherMessage(
      "Copie automatique arrêtée. Les copies déjà faites restent sur le disque.",
      10000
    );
  } catch (erreur) {
    afficherMessage("Le réglage n'a pas pu être retiré.");
  }
}

async function enregistrerCopieCle() {
  const bouton = document.getElementById("bouton-enregistrer-cle");
  if (bouton) bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.enregistrer_copie_cle();
    if (reponse && reponse.message) {
      afficherMessage(reponse.message, reponse.ok ? 12000 : 8000);
    }
  } catch (erreur) {
    afficherMessage("La copie de la clé n'a pas pu être enregistrée.");
  } finally {
    if (bouton) bouton.disabled = false;
  }
}

/* ------------------------------------- restauration d'une sauvegarde ------- */
const restauration = {
  chemin: "",
  valide: false,
  verification: 0,
};

function reinitialiserRestauration() {
  const select = document.getElementById("choix-sauvegarde");
  const resume = document.getElementById("resume-sauvegarde");
  const confirmation = document.getElementById("confirmation-restauration");
  const resultat = document.getElementById("resultat-restauration");
  const ouvrir = document.getElementById("bouton-ouvrir-restauration");
  if (select) {
    select.innerHTML = "";
    select.disabled = false;
  }
  majDetailSauvegarde();
  if (resume) {
    resume.className = "aide-cle";
    resume.textContent = "Chargement des sauvegardes…";
  }
  if (confirmation) confirmation.checked = false;
  if (resultat) resultat.hidden = true;
  if (ouvrir) ouvrir.hidden = true;
  restauration.chemin = "";
  restauration.valide = false;
  restauration.verification += 1;
  majBoutonRestaurer();
}

function majBoutonRestaurer() {
  const bouton = document.getElementById("bouton-restaurer-temporaire");
  const confirmation = document.getElementById("confirmation-restauration");
  if (!bouton) return;
  bouton.disabled = !restauration.valide || !(confirmation && confirmation.checked);
}

function ajouterOptionSauvegarde(chemin, libelle) {
  const select = document.getElementById("choix-sauvegarde");
  if (!select) return;
  const deja = Array.from(select.options).some((option) => option.value === chemin);
  if (!deja) select.add(new Option(libelle, chemin));
  select.disabled = false;
  select.value = chemin;
  majDetailSauvegarde();
}

function majDetailSauvegarde() {
  const select = document.getElementById("choix-sauvegarde");
  const detail = document.getElementById("detail-choix-sauvegarde");
  if (!select || !detail) return;
  const choix = select.options[select.selectedIndex];
  detail.textContent = choix && choix.value ? choix.textContent : "";
}

async function chargerSauvegardes() {
  const select = document.getElementById("choix-sauvegarde");
  const resume = document.getElementById("resume-sauvegarde");
  if (!select || !resume) return;
  reinitialiserRestauration();
  try {
    const reponse = await window.pywebview.api.lister_sauvegardes();
    const liste = (reponse && reponse.sauvegardes) || [];
    if (!reponse || !reponse.ok || !liste.length) {
      select.add(new Option("Aucune sauvegarde disponible", ""));
      select.disabled = true;
      majDetailSauvegarde();
      resume.className = "aide-cle est-invalide";
      resume.textContent =
        (reponse && reponse.message) ||
        "Aucune sauvegarde datée n'est disponible. Créez d'abord une sauvegarde.";
      return;
    }
    liste.forEach((sauvegarde) => {
      const date = sauvegarde.date_texte || sauvegarde.date || "Sauvegarde";
      const nombre = Number(sauvegarde.fichiers || 0);
      const protection = sauvegarde.chiffree ? "chiffrée" : "non chiffrée";
      select.add(
        new Option(
          `${date} — ${nombre} fichier${nombre > 1 ? "s" : ""} — ${protection}`,
          sauvegarde.chemin
        )
      );
    });
    select.value = liste[0].chemin;
    await verifierSauvegardeChoisie();
  } catch (erreur) {
    if (select) {
      select.innerHTML = "";
      select.add(new Option("Liste indisponible", ""));
      select.disabled = true;
    }
    majDetailSauvegarde();
    resume.className = "aide-cle est-invalide";
    resume.textContent = "La liste des sauvegardes n'a pas pu être lue.";
  }
}

async function verifierSauvegardeChoisie() {
  const select = document.getElementById("choix-sauvegarde");
  const resume = document.getElementById("resume-sauvegarde");
  const confirmation = document.getElementById("confirmation-restauration");
  const resultat = document.getElementById("resultat-restauration");
  const ouvrir = document.getElementById("bouton-ouvrir-restauration");
  if (!select || !resume) return;
  majDetailSauvegarde();

  const chemin = select.value;
  const jeton = ++restauration.verification;
  restauration.chemin = chemin;
  restauration.valide = false;
  if (confirmation) confirmation.checked = false;
  if (resultat) resultat.hidden = true;
  if (ouvrir) ouvrir.hidden = true;
  majBoutonRestaurer();

  if (!chemin) return;
  resume.className = "aide-cle";
  resume.textContent = "Vérification du manifeste, des empreintes et de la clé…";
  try {
    const reponse = await window.pywebview.api.verifier_restauration(chemin);
    // Une autre sauvegarde a pu être choisie pendant la vérification :
    // la réponse précédente ne doit jamais valider le nouveau choix.
    if (jeton !== restauration.verification || select.value !== chemin) return;
    if (!reponse || !reponse.ok) {
      resume.className = "aide-cle est-invalide";
      resume.textContent =
        (reponse && reponse.message) || "Cette sauvegarde ne peut pas être restaurée.";
      return;
    }
    restauration.valide = true;
    resume.className = "aide-cle est-valide";
    resume.textContent = reponse.message || "Sauvegarde vérifiée.";
    majBoutonRestaurer();
  } catch (erreur) {
    if (jeton !== restauration.verification || select.value !== chemin) return;
    resume.className = "aide-cle est-invalide";
    resume.textContent = "La vérification de la sauvegarde a échoué.";
  }
}

async function choisirAutreSauvegarde() {
  try {
    const reponse = await window.pywebview.api.choisir_sauvegarde();
    if (!reponse || !reponse.ok) return;
    const chemin = String(reponse.chemin || "");
    if (!chemin) return;
    ajouterOptionSauvegarde(chemin, `Dossier choisi — ${nomCourt(chemin)}`);
    await verifierSauvegardeChoisie();
  } catch (erreur) {
    afficherMessage("Le sélecteur de dossier n'a pas pu s'ouvrir.");
  }
}

async function restaurerDansTemporaire() {
  const bouton = document.getElementById("bouton-restaurer-temporaire");
  const select = document.getElementById("choix-sauvegarde");
  const confirmation = document.getElementById("confirmation-restauration");
  const resume = document.getElementById("resume-sauvegarde");
  const resultat = document.getElementById("resultat-restauration");
  const texte = document.getElementById("texte-resultat-restauration");
  const ouvrir = document.getElementById("bouton-ouvrir-restauration");
  if (!bouton || !restauration.valide || !restauration.chemin) return;
  if (!select || select.value !== restauration.chemin) {
    afficherMessage("La sauvegarde choisie a changé. Vérifiez-la de nouveau.");
    return;
  }
  if (!confirmation || !confirmation.checked) {
    afficherMessage("Cochez la confirmation avant de lancer la restauration.");
    return;
  }

  bouton.disabled = true;
  if (select) select.disabled = true;
  if (confirmation) confirmation.disabled = true;
  bouton.textContent = "Restauration en cours…";
  if (resume) {
    resume.className = "aide-cle";
    resume.textContent = "Restauration dans un dossier temporaire…";
  }
  try {
    const reponse = await window.pywebview.api.restaurer_sauvegarde(
      restauration.chemin,
      "RESTAURER"
    );
    if (!reponse || !reponse.ok) {
      if (resume) {
        resume.className = "aide-cle est-invalide";
        resume.textContent =
          (reponse && reponse.message) || "La restauration n'a pas abouti.";
      }
      afficherMessage((reponse && reponse.message) || "La restauration n'a pas abouti.");
      return;
    }
    restauration.valide = false;
    if (resume) {
      resume.className = "aide-cle est-valide";
      resume.textContent = "Les données actuelles n'ont pas été modifiées.";
    }
    if (texte) {
      texte.textContent = reponse.message || "Restauration terminée.";
      if (reponse.destination) {
        texte.textContent += `\nDossier temporaire : ${reponse.destination}`;
      }
    }
    if (resultat) resultat.hidden = false;
    if (ouvrir) {
      ouvrir.hidden = false;
      ouvrir.focus();
    }
  } catch (erreur) {
    if (resume) {
      resume.className = "aide-cle est-invalide";
      resume.textContent = "La restauration n'a pas abouti. Réessayez.";
    }
    afficherMessage("La restauration n'a pas abouti. Réessayez.");
  } finally {
    if (select) select.disabled = false;
    if (confirmation) confirmation.disabled = false;
    bouton.textContent = "Restaurer dans un dossier temporaire";
    majBoutonRestaurer();
  }
}

async function ouvrirDossierRestaure() {
  try {
    const ouvert = await window.pywebview.api.ouvrir_restauration();
    if (!ouvert) {
      afficherMessage("Le dossier restauré n'a pas pu être ouvert.");
    }
  } catch (erreur) {
    afficherMessage("Le dossier restauré n'a pas pu être ouvert.");
  }
}

async function ouvrirRestauration() {
  if (!ouvrirCouche("voile-restauration")) return;
  await chargerSauvegardes();
  const select = document.getElementById("choix-sauvegarde");
  if (select && !select.disabled) select.focus();
}

function majCurseurBoite(nom) {
  const infos = boites[nom];
  const curseur = document.getElementById(`curseur-${nom}`);
  const texte = document.getElementById(`etat-boite-${nom}`);
  const ligne = document.querySelector(`.entete-boite[data-boite="${nom}"]`);
  if (!curseur || !texte) return;

  curseur.setAttribute(
    "aria-checked",
    infos.connecte && infos.actif ? "true" : "false"
  );
  if (ligne) ligne.classList.toggle("est-connectee", infos.connecte);

  if (!infos.connecte) {
    texte.textContent = "Non connecté";
  } else if (!infos.actif) {
    texte.textContent = "En pause";
  } else {
    texte.textContent = infos.adresse || "Connecté";
  }

  const nomLisible = nom === "gmail" ? nomBoiteMail() : "Outlook";
  const action = infos.connecte
    ? infos.actif
      ? `Mettre ${nomLisible} en pause`
      : `Réactiver ${nomLisible}`
    : `Connecter ${nomLisible}`;
  curseur.title = action;
  curseur.setAttribute("aria-label", action);
}

async function basculerBoite(nom) {
  const infos = boites[nom];
  if (!infos.connecte) {
    if (nom === "gmail") {
      // Boîte pas encore connectée : on guide vers les deux champs.
      const adresse = document.getElementById("champ-gmail-adresse");
      if (adresse) adresse.focus();
      afficherMessage(
        "Renseignez votre adresse e-mail et son mot de passe, puis cliquez sur « Connecter ma boîte »."
      );
    } else {
      await connecterOutlook();
    }
    return;
  }

  const actif = !infos.actif;
  try {
    const etat = await window.pywebview.api.definir_boite_active(nom, actif);
    appliquerEtat(etat);
    afficherMessage(actif ? "Boîte réactivée." : "Boîte mise en pause : elle ne sera plus lue.");
  } catch (erreur) {
    afficherMessage("Le réglage n'a pas pu être enregistré.");
  }
}

async function connecterOutlook() {
  try {
    const reponse = await window.pywebview.api.connecter_outlook();
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    if (reponse && reponse.demarre) {
      afficherCodeOutlook(reponse);
      afficherMessage("Tapez le code affiché sur la page Microsoft qui vient de s'ouvrir.");
    } else {
      afficherMessage(
        (reponse && reponse.message) || "La connexion Outlook n'a pas pu démarrer."
      );
    }
  } catch (erreur) {
    afficherMessage("La connexion Outlook n'a pas pu démarrer.");
  }
}

/* -------------------------------------------- menu « Mes boîtes » (en-tête) */
function ouvrirBoites() {
  const voile = ouvrirCouche("voile-boites");
  const adresse = document.getElementById("champ-gmail-adresse");
  const motDePasse = document.getElementById("champ-gmail-mdp");
  const deconnecter = document.getElementById("bouton-deconnecter-gmail");
  const aide = document.getElementById("aide-gmail");
  const champOutlook = document.getElementById("champ-outlook");
  if (!voile) return;

  if (adresse) adresse.value = boites.gmail.adresse || "";
  if (motDePasse) motDePasse.value = "";
  if (deconnecter) deconnecter.hidden = !boites.gmail.connecte;
  if (aide) {
    aide.textContent = boites.gmail.connecte
      ? "Cette boîte est déjà connectée. Laissez le mot de passe vide pour la conserver."
      : "Aucune boîte connectée pour le moment.";
  }
  if (champOutlook && !champOutlook.value) {
    champOutlook.value = (etatInterface.reglages || {}).outlook_client_id || "";
  }

  const bouton = document.getElementById("bouton-boites");
  if (bouton) bouton.setAttribute("aria-expanded", "true");
  if (adresse && !boites.gmail.connecte) adresse.focus();
}

function fermerBoites() {
  fermerCouche("voile-boites");
  const bouton = document.getElementById("bouton-boites");
  if (bouton) bouton.setAttribute("aria-expanded", "false");
}

async function enregistrerGmail() {
  const champAdresse = document.getElementById("champ-gmail-adresse");
  const champMotDePasse = document.getElementById("champ-gmail-mdp");
  const bouton = document.getElementById("bouton-enregistrer-gmail");
  const adresse = (champAdresse.value || "").trim();
  // Le mot de passe est transmis tel quel : chez Orange il peut contenir des
  // espaces ou des symboles. Les espaces du mot de passe Gmail sont retirés
  // côté logiciel, après lecture de l'adresse.
  const motDePasse = (champMotDePasse.value || "").trim();

  if (!adresse) {
    afficherMessage("Tapez votre adresse e-mail.");
    champAdresse.focus();
    return;
  }
  if (!motDePasse && !boites.gmail.connecte) {
    afficherMessage("Tapez le mot de passe de votre messagerie.");
    champMotDePasse.focus();
    return;
  }

  bouton.disabled = true;
  bouton.textContent = "Connexion…";
  try {
    const reponse = await window.pywebview.api.connecter_gmail(adresse, motDePasse);
    if (reponse && reponse.etat) appliquerEtat(reponse.etat);
    afficherMessage((reponse && reponse.message) || "Connexion terminée.");
    if (reponse && reponse.ok) champMotDePasse.value = "";
  } catch (erreur) {
    afficherMessage("La connexion n'a pas pu être vérifiée. Réessayez.");
  } finally {
    bouton.disabled = false;
    bouton.textContent = "Connecter ma boîte";
  }
}

async function deconnecterGmail() {
  try {
    const etat = await window.pywebview.api.deconnecter_gmail();
    appliquerEtat(etat);
    const bouton = document.getElementById("bouton-deconnecter-gmail");
    if (bouton) bouton.hidden = true;
    afficherMessage("Votre boîte est déconnectée.");
  } catch (erreur) {
    afficherMessage("La boîte n'a pas pu être déconnectée.");
  }
}

window.outlookConnecte = function (information) {
  outlook.enAttente = false;
  if (information && information.etat) appliquerEtat(information.etat);
  afficherMessage(
    (information && information.message) || "Votre boîte Outlook est connectée."
  );
};

window.outlookEchec = function (information) {
  outlook.enAttente = false;
  if (information && information.etat) appliquerEtat(information.etat);
  else document.getElementById("outlook-code").hidden = true;
  afficherMessage(
    (information && information.message) ||
      "La connexion à Outlook n'a pas abouti. Réessayez."
  );
};

function rafraichirCompteur() {
  const nombreFichiers = etatInterface.fichiers;
  const actives = boitesActives();
  const compteur = document.getElementById("compteur");

  if (nombreFichiers === 0 && actives.length) {
    compteur.textContent =
      "0 facture déposée — le tri commencera par chercher dans vos boîtes";
  } else {
    compteur.textContent =
      nombreFichiers > 1
        ? `${nombreFichiers} factures prêtes à être triées`
        : `${nombreFichiers} facture prête à être triée`;
  }

  // Le tri reste possible sans aucun fichier déposé : il commence alors par
  // la recherche dans les boîtes connectées, puis range ce qu'il a trouvé.
  const caseSimulation = document.getElementById("curseur-simulation");
  const simulation = Boolean(caseSimulation && caseSimulation.checked);
  const bouton = document.getElementById("bouton-lancer");
  bouton.disabled =
    etatInterface.enCours ||
    (nombreFichiers === 0 && (simulation || actives.length === 0));
  if (simulation && nombreFichiers === 0) {
    bouton.title =
      "Déposez au moins une facture : la simulation ne va pas la chercher dans vos boîtes.";
  } else if (nombreFichiers === 0 && actives.length) {
    bouton.title = `Chercher dans ${actives.join(" et ")}, puis trier`;
  } else {
    bouton.title = "";
  }
}

function majBoutonsVerification(visible) {
  const boutonVerifier = document.getElementById("bouton-a-verifier");
  if (boutonVerifier) boutonVerifier.hidden = !visible;
  const boutonReessayer = document.getElementById("bouton-reessayer-verifier");
  if (boutonReessayer) boutonReessayer.hidden = !visible;
}

function afficherResultats(bilan) {
  const factures = bilan.factures || 0;
  const doublons = bilan.doublons || 0;
  const aVerifier = bilan.a_verifier || 0;
  const simulation = Boolean(bilan.simulation);

  document.getElementById("resultat-factures").textContent = factures;
  document.getElementById("resultat-doublons").textContent = doublons;
  document.getElementById("resultat-a-verifier").textContent = aVerifier;

  // En simulation, on parle au conditionnel : rien n'a vraiment été fait.
  const libelle = (valeur, formes, futur) =>
    simulation ? (valeur > 1 ? futur.pluriel : futur.singulier) : nombre(valeur, formes);

  document.getElementById("libelle-factures").textContent = libelle(factures, LIBELLES.factures, {
    singulier: "Facture qui serait rangée et ajoutée",
    pluriel: "Factures qui seraient rangées et ajoutées",
  });
  document.getElementById("libelle-doublons").textContent = libelle(doublons, LIBELLES.doublons, {
    singulier: "Doublon qui serait ignoré",
    pluriel: "Doublons qui seraient ignorés",
  });
  document.getElementById("libelle-a-verifier").textContent = libelle(
    aVerifier,
    LIBELLES.aVerifier,
    {
      singulier: "Facture qui serait à vérifier",
      pluriel: "Factures qui seraient à vérifier",
    }
  );

  // Le dossier À vérifier est resté vide pendant une simulation.
  majBoutonsVerification(aVerifier >= 1 && !simulation);
  etatInterface.aVerifier = aVerifier;

  // Les avertissements viennent du tri. Un rafraichissement d'etat ulterieur
  // ne les fournit pas : on garde alors le bandeau affiche.
  if (Array.isArray(bilan.avertissements)) {
    majAvertissements(bilan.avertissements);
  }
}

function rendreAvertissements() {
  const avertissements = Array.from(
    new Set([
      ...etatInterface.avertissementsTri,
      ...etatInterface.avertissementsArchives,
      ...etatInterface.avertissementsFactures,
    ])
  );
  const bloc = document.getElementById("bandeau-avertissements");
  const liste = document.getElementById("liste-avertissements");
  if (!bloc || !liste) return;
  liste.innerHTML = "";
  if (!avertissements.length) {
    bloc.hidden = true;
    return;
  }
  avertissements.forEach((texte) => {
    const ligne = document.createElement("li");
    ligne.textContent = texte;
    liste.appendChild(ligne);
  });
  bloc.hidden = false;
}

function majAvertissements(avertissementsTri, avertissementsArchives = []) {
  etatInterface.avertissementsTri = (avertissementsTri || []).map((texte) =>
    String(texte)
  );
  etatInterface.avertissementsArchives = (avertissementsArchives || []).map((texte) =>
    String(texte)
  );
  rendreAvertissements();
}

function majAvertissementsFactures(avertissements) {
  etatInterface.avertissementsFactures = (avertissements || []).map((texte) =>
    String(texte)
  );
  rendreAvertissements();
}

/* ------------------------------------------ factures échues non payées */
function afficherEcheances(echeances) {
  const bloc = document.getElementById("bloc-echeances");
  const liste = document.getElementById("liste-echeances");
  const detail = document.getElementById("detail-echeances");
  if (!bloc || !liste || !detail) return;

  const factures = (echeances && echeances.factures) || [];
  liste.innerHTML = "";
  if (!factures.length) {
    bloc.hidden = true;
    return;
  }

  const total = Number(echeances.total || factures.length);
  const montantTotal = Number(echeances.montant_total || 0);
  const pluriel = total > 1;
  detail.textContent =
    `${total} facture${pluriel ? "s" : ""} échue${pluriel ? "s" : ""} ` +
    `non payée${pluriel ? "s" : ""} pour ${euro(montantTotal)}. ` +
    "Cliquez sur « Marquer payée » une fois le paiement fait.";

  factures.forEach((facture) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-echeance";

    const texte = document.createElement("div");
    texte.className = "texte-echeance";

    const nom = document.createElement("strong");
    nom.textContent = facture.fournisseur || "Fournisseur";

    const jours = Number(facture.jours_retard || 0);
    const numero = facture.numero ? `n° ${facture.numero}` : "sans numéro";
    const detailLigne = document.createElement("span");
    detailLigne.textContent =
      `${numero} — ${euro(facture.montant)} — échéance le ` +
      `${dateFrancaise(facture.date_echeance)} (retard de ${jours} ` +
      `jour${jours > 1 ? "s" : ""}).`;

    texte.append(nom, detailLigne);

    const actions = document.createElement("div");
    actions.className = "actions-echeance";

    const payer = document.createElement("button");
    payer.type = "button";
    payer.className = "bouton bouton-secondaire bouton-petit";
    payer.textContent = "Marquer payée";
    payer.title = "Enregistrer le paiement à la date d'aujourd'hui";
    payer.addEventListener("click", () =>
      changerPaiementFacture(facture, true, payer)
    );

    const ouvrir = document.createElement("button");
    ouvrir.type = "button";
    ouvrir.className = "bouton bouton-secondaire bouton-petit";
    if (facture.a_pdf) {
      ouvrir.textContent = "Ouvrir le PDF";
      ouvrir.addEventListener("click", () => ouvrirFactureEnregistree(facture.id));
    } else {
      ouvrir.textContent = "PDF introuvable";
      ouvrir.disabled = true;
    }

    actions.append(payer, ouvrir);
    ligne.append(texte, actions);
    liste.appendChild(ligne);
  });

  bloc.hidden = false;
}

/* -------------------------------- factures peut-être manquantes (étape 5) */
function afficherRelances(relances) {
  const bloc = document.getElementById("bloc-relances");
  const liste = document.getElementById("liste-relances");
  if (!bloc || !liste) return;

  const fournisseurs = (relances && relances.fournisseurs) || [];
  liste.innerHTML = "";
  if (!fournisseurs.length) {
    bloc.hidden = true;
    return;
  }

  fournisseurs.forEach((info) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-relance";

    const texte = document.createElement("div");
    texte.className = "texte-relance";

    const nom = document.createElement("strong");
    nom.textContent = info.fournisseur || "Fournisseur";

    const detail = document.createElement("span");
    detail.textContent =
      `Dernière facture le ${dateFrancaise(info.derniere)} — d'habitude, une tous les ` +
      `${info.rythme_jours} jours environ. Rien depuis ${info.retard_jours} jours.`;

    texte.append(nom, detail);

    const actions = document.createElement("div");
    actions.className = "actions-relance";

    const voir = document.createElement("button");
    voir.type = "button";
    voir.className = "bouton bouton-secondaire bouton-petit";
    voir.textContent = "Voir ses factures";
    voir.addEventListener("click", () => voirFacturesFournisseur(info.fournisseur));

    const fait = document.createElement("button");
    fait.type = "button";
    fait.className = "bouton bouton-clair bouton-petit";
    fait.textContent = "J'ai vérifié";
    fait.title = "Retirer ce fournisseur de la liste";
    fait.addEventListener("click", () => marquerRelanceVerifiee(info, fait));

    actions.append(voir, fait);
    ligne.append(texte, actions);
    liste.appendChild(ligne);
  });

  bloc.hidden = false;
}

async function marquerRelanceVerifiee(info, bouton) {
  bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.marquer_relance_verifiee(
      info.cle || "",
      info.derniere || ""
    );
    if (reponse && reponse.etat) {
      appliquerEtat(reponse.etat);
    } else {
      bouton.disabled = false;
    }
    afficherMessage(
      "C'est noté : ce fournisseur ne sera plus signalé avant sa prochaine facture."
    );
  } catch (erreur) {
    bouton.disabled = false;
    afficherMessage("La vérification n'a pas pu être notée. Réessayez dans un instant.");
  }
}

/* --------------------------------------- deux factures qui se ressemblent (étape 6) */
function afficherRessemblances(ressemblances) {
  const bloc = document.getElementById("bloc-ressemblances");
  const liste = document.getElementById("liste-ressemblances");
  if (!bloc || !liste) return;

  const paires = (ressemblances && ressemblances.paires) || [];
  liste.innerHTML = "";
  if (!paires.length) {
    bloc.hidden = true;
    return;
  }

  paires.forEach((paire) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-ressemblance ligne-ressemblance-cliquable";
    ligne.tabIndex = 0;
    ligne.setAttribute("role", "button");
    ligne.setAttribute(
      "aria-label",
      `Ouvrir les deux PDF de ${paire.fournisseur || "ce fournisseur"}`
    );
    ligne.addEventListener("click", () => ouvrirPaireFactures(paire));
    ligne.addEventListener("keydown", (evenement) => {
      if (evenement.target !== ligne) return;
      if (evenement.key !== "Enter" && evenement.key !== " ") return;
      evenement.preventDefault();
      ouvrirPaireFactures(paire);
    });

    const texte = document.createElement("div");
    texte.className = "texte-ressemblance";

    const nom = document.createElement("strong");
    nom.textContent = paire.fournisseur || "Fournisseur";

    const ecart = `à ${paire.ecart_jours} jour${paire.ecart_jours > 1 ? "s" : ""} d'écart`;
    const montant =
      paire.motif === "meme_montant"
        ? `même montant, ${euro(paire.a.montant)}, `
        : "";
    const detail = document.createElement("span");
    detail.textContent =
      `n° ${paire.a.numero || "—"} du ${dateFrancaise(paire.a.date)} et ` +
      `n° ${paire.b.numero || "—"} du ${dateFrancaise(paire.b.date)} — ${montant}${ecart}.`;

    texte.append(nom, detail);

    const actions = document.createElement("div");
    actions.className = "actions-ressemblance";

    const voir = document.createElement("button");
    voir.type = "button";
    voir.className = "bouton bouton-secondaire bouton-petit";
    voir.textContent = "Voir ces factures";
    voir.addEventListener("click", (evenement) => {
      evenement.stopPropagation();
      voirFacturesFournisseur(paire.fournisseur);
    });

    const normal = document.createElement("button");
    normal.type = "button";
    normal.className = "bouton bouton-clair bouton-petit";
    normal.textContent = "Ce sont deux factures";
    normal.title = "Ne plus montrer cette paire";
    normal.addEventListener("click", (evenement) => {
      evenement.stopPropagation();
      marquerPaireVerifiee(paire, normal);
    });

    actions.append(voir, normal);
    ligne.append(texte, actions);
    liste.appendChild(ligne);
  });

  bloc.hidden = false;
}

async function ouvrirPaireFactures(paire) {
  try {
    const reponse = await window.pywebview.api.ouvrir_paire(paire.a.id, paire.b.id);
    if (reponse && reponse.message) afficherMessage(reponse.message);
  } catch (erreur) {
    afficherMessage("Les PDF n'ont pas pu être ouverts. Utilisez « Voir ces factures ».");
  }
}

async function marquerPaireVerifiee(paire, bouton) {
  bouton.disabled = true;
  try {
    const reponse = await window.pywebview.api.marquer_paire_verifiee(paire.cle || "");
    if (reponse && reponse.etat) {
      appliquerEtat(reponse.etat);
    } else {
      bouton.disabled = false;
    }
    afficherMessage("C'est noté : ces deux factures ne seront plus montrées ensemble.");
  } catch (erreur) {
    bouton.disabled = false;
    afficherMessage("La vérification n'a pas pu être notée. Réessayez dans un instant.");
  }
}

function voirFacturesFournisseur(nom) {
  ouvrirMesFactures();
  const champ = document.getElementById("champ-recherche-facture");
  if (!champ) return;
  champ.value = nom || "";
  chargerMesFactures(champ.value);
}

/* ------------------------------------ contenu des tableaux (noms et totaux) */
function moisFrancais(mois) {
  const nomsMois = [
    "janvier", "février", "mars", "avril", "mai", "juin",
    "juillet", "août", "septembre", "octobre", "novembre", "décembre",
  ];
  const [annee, numero] = String(mois || "").split("-");
  const index = Number(numero) - 1;
  if (!annee || !nomsMois[index]) return mois || "";
  return `${nomsMois[index]} ${annee}`;
}

function afficherTotauxTableaux(tableaux) {
  const bloc = document.getElementById("bloc-totaux");
  const nombreFactures = tableaux.nombre || 0;
  if (!bloc) return;
  if (nombreFactures < 1) {
    bloc.hidden = true;
    return;
  }
  document.getElementById("titre-totaux").textContent =
    nombreFactures > 1
      ? `Totaux de vos ${nombreFactures} factures enregistrées`
      : "Totaux de votre facture enregistrée";
  document.getElementById("total-ht").textContent = euro(tableaux.totaux.ht);
  document.getElementById("total-tva").textContent = euro(tableaux.totaux.tva);
  document.getElementById("total-ttc").textContent = euro(tableaux.totaux.ttc);
  bloc.hidden = false;
}

function afficherListeFactures(tableaux) {
  const bloc = document.getElementById("bloc-factures");
  const liste = document.getElementById("liste-factures");
  const note = document.getElementById("note-liste");
  const factures = tableaux.factures || [];
  if (!bloc || !liste) return;

  liste.innerHTML = "";
  if (!factures.length) {
    bloc.hidden = true;
    return;
  }

  factures.forEach((facture) => {
    const ligne = document.createElement("li");
    ligne.className = "ligne-facture";

    const date = document.createElement("span");
    date.className = "date-facture";
    date.textContent = dateFrancaise(facture.date);

    const nom = document.createElement("strong");
    nom.className = "nom-fournisseur";
    nom.textContent = facture.fournisseur || "Fournisseur";

    const numero = document.createElement("span");
    numero.className = "numero-facture";
    numero.textContent = facture.numero ? `n° ${facture.numero}` : "";

    const montant = document.createElement("span");
    montant.className = "montant-facture";
    if (facture.type === "AVOIR") {
      ligne.classList.add("est-avoir");
      // Le montant arrive deja en negatif : le mot « Avoir » porte le signe.
      montant.textContent = `Avoir ${euro(Math.abs(Number(facture.montant_ttc || 0)))}`;
    } else {
      montant.textContent = euro(facture.montant_ttc);
    }

    ligne.append(date, nom, numero, montant);
    liste.appendChild(ligne);
  });

  const total = tableaux.nombre || factures.length;
  if (total > factures.length) {
    note.textContent = `Les ${factures.length} plus récentes, sur ${total} au total.`;
    note.hidden = false;
  } else {
    note.hidden = true;
  }
  bloc.hidden = false;
}

/* Tri du tableau TVA : ordre des mois par défaut, ou total le plus élevé d'abord.
   Le choix est conservé quand l'interface se rafraîchit toute seule. */
let triMoisTva = "date";
let lignesMoisTva = [];

function afficherMoisTva(tableaux) {
  const bloc = document.getElementById("bloc-mois");
  if (!bloc) return;
  lignesMoisTva = (tableaux && tableaux.tva_mois) || [];
  const bouton = document.getElementById("bouton-tri-mois");
  // Un seul mois : le tri n'aurait rien à changer.
  if (bouton) bouton.hidden = lignesMoisTva.length < 2;
  dessinerMoisTva();
}

function majBoutonTriMoisTva() {
  const bouton = document.getElementById("bouton-tri-mois");
  if (!bouton) return;
  const parTotal = triMoisTva === "total";
  bouton.textContent = parTotal ? "Trier par date" : "Trier par total";
  bouton.title = parTotal
    ? "Remet les mois dans l'ordre du calendrier"
    : "Classe les mois du plus gros total au plus petit";
  bouton.setAttribute("aria-pressed", parTotal ? "true" : "false");
}

function basculerTriMoisTva() {
  triMoisTva = triMoisTva === "total" ? "date" : "total";
  majBoutonTriMoisTva();
  dessinerMoisTva();
  // Enregistre dans les reglages : l'ordre est retrouve a la prochaine ouverture.
  const api = window.pywebview && window.pywebview.api;
  if (api && api.definir_tri_tva) {
    Promise.resolve(api.definir_tri_tva(triMoisTva)).catch(() => {});
  }
}

function dessinerMoisTva() {
  const bloc = document.getElementById("bloc-mois");
  const corps = document.getElementById("corps-mois");
  if (!bloc || !corps) return;

  corps.innerHTML = "";
  if (!lignesMoisTva.length) {
    bloc.hidden = true;
    return;
  }

  const mois = lignesMoisTva.slice();
  if (triMoisTva === "total") {
    mois.sort((a, b) => {
      const ecart = Number(b.ttc || 0) - Number(a.ttc || 0);
      // A total égal, le mois le plus récent passe devant.
      return ecart !== 0 ? ecart : String(b.mois).localeCompare(String(a.mois));
    });
  }

  // "Janvier 2024" suivi du nombre de factures en gris : "(2)".
  const celluleMois = (ligne) => {
    const th = document.createElement("th");
    th.setAttribute("scope", "row");
    const nom = moisFrancais(ligne.mois);
    th.textContent = nom.charAt(0).toUpperCase() + nom.slice(1);
    const nombre = Number(ligne.nombre) || 0;
    if (nombre > 0) {
      const compte = document.createElement("span");
      compte.className = "compte-mois";
      compte.textContent = `(${nombre})`;
      th.append(" ", compte);
    }
    return th;
  };

  mois.forEach((ligne) => {
    const tr = document.createElement("tr");
    tr.appendChild(celluleMois(ligne));

    // Fournisseurs du mois : « BOULANGER ALES · ADIDAS FRANCE ».
    const fournisseurs = Array.isArray(ligne.fournisseurs)
      ? ligne.fournisseurs.filter(Boolean)
      : [];
    const celluleFournisseurs = document.createElement("td");
    celluleFournisseurs.className = "cellule-fournisseurs";
    celluleFournisseurs.textContent = fournisseurs.length
      ? fournisseurs.join(" · ")
      : "—";
    tr.appendChild(celluleFournisseurs);

    [
      ["Total HT", euro(ligne.base)],
      ["TVA", euro(ligne.tva)],
      ["Total TTC", euro(ligne.ttc)],
    ].forEach(([libelle, texte]) => {
      const cellule = document.createElement("td");
      cellule.dataset.label = libelle;
      cellule.textContent = texte;
      tr.appendChild(cellule);
    });
    corps.appendChild(tr);
  });
  bloc.hidden = false;
}

function afficherTableaux(tableaux) {
  if (!tableaux) return;
  afficherTotauxTableaux(tableaux);
  afficherListeFactures(tableaux);
  afficherMoisTva(tableaux);
}

/* -------------------------------------------------------------- progression */
function afficherProgression(pourcentage, texte) {
  const bloc = document.getElementById("bloc-progression");
  bloc.hidden = false;
  const piste = document.getElementById("piste");
  const remplissage = document.getElementById("remplissage");
  const valeur = Math.max(0, Math.min(100, Math.round(pourcentage)));
  remplissage.style.width = `${valeur}%`;
  piste.setAttribute("aria-valuenow", String(valeur));
  piste.setAttribute("aria-valuetext", texte);
  document.getElementById("texte-progression").textContent = texte;
}

function afficherBoutonArret(actif) {
  const bouton = document.getElementById("bouton-arreter-tri");
  if (!bouton) return;
  bouton.hidden = !actif;
  bouton.disabled = false;
  bouton.textContent = "Arrêter le tri";
}

function masquerProgression() {
  document.getElementById("bloc-progression").hidden = true;
}

/* ------------------------------------------------------------------ journal */
function ajouterAuJournal(texte) {
  const liste = document.getElementById("journal");
  const vide = document.getElementById("journal-vide");
  if (vide) vide.remove();
  const element = document.createElement("li");
  element.textContent = texte;
  liste.appendChild(element);
  liste.scrollTop = liste.scrollHeight;
}

function reinitialiserJournal() {
  majAvertissements([]);
  const liste = document.getElementById("journal");
  liste.innerHTML = "";
}

function ligneFacture(evenement) {
  const qui = evenement.fournisseur || "Fournisseur";
  const detail = evenement.numero
    ? ` — Facture n°${evenement.numero}${
        evenement.date ? ` du ${dateFrancaise(evenement.date)}` : ""
      } (${euro(evenement.montant_ttc)} TTC)`
    : ` — ${evenement.fichier}`;
  return evenement.simulation
    ? `✅ ${qui}${detail} — Serait rangée et ajoutée (simulation)`
    : `✅ ${qui}${detail} — Rangée et ajoutée`;
}

function ligneDoublon(evenement) {
  const qui = evenement.fournisseur
    ? `${evenement.fournisseur}${
        evenement.numero ? ` — Facture n°${evenement.numero}` : ""
      }`
    : evenement.fichier;
  return evenement.simulation
    ? `🔁 ${qui} — Serait ignorée (déjà enregistrée, simulation)`
    : `🔁 ${qui} — Déjà enregistrée (doublon ignoré)`;
}

function ligneAnomalie(evenement) {
  if (evenement.simulation) {
    return `⚠️ ${evenement.fichier} — Serait placée dans « À vérifier » (simulation)`;
  }
  return `⚠️ ${evenement.fichier} — ${evenement.message || "Placée dans À vérifier"}`;
}

function ligneErreur(evenement) {
  return `❌ ${evenement.fichier} — ${evenement.message || "Fichier non traité"}`;
}

function ligneEcart(evenement) {
  const qui = evenement.fournisseur || "Document";
  const detail = evenement.numero ? ` n°${evenement.numero}` : ` ${evenement.fichier}`;
  if (evenement.simulation) {
    const quoi = (evenement.message || "Document écarté, non comptabilisé").replace(
      "écarté",
      "serait écarté"
    );
    return `🚫 ${qui}${detail} — ${quoi} (simulation, rien n'a été déplacé)`;
  }
  const quoi = evenement.message || "Document écarté, non comptabilisé";
  return `🚫 ${qui}${detail} — ${quoi} (rangé dans « documents écartés »)`;
}

/* Compteurs remplis au fur et à mesure : l'utilisateur voit les factures
   s'ajouter pendant le tri, sans attendre la toute fin. Les tableaux Excel,
   eux, ne sont réécrits qu'une fois le tri terminé. */
const compteursTri = { factures: 0, doublons: 0, aVerifier: 0 };

function remettreCompteursAZero() {
  compteursTri.factures = 0;
  compteursTri.doublons = 0;
  compteursTri.aVerifier = 0;
  document.getElementById("resultat-factures").textContent = "0";
  document.getElementById("resultat-doublons").textContent = "0";
  document.getElementById("resultat-a-verifier").textContent = "0";
  // Les boutons du dossier réapparaissent dès la première facture à vérifier.
  majBoutonsVerification(false);
}

function incrementerCompteur(evenement) {
  if (evenement.simulation) return; // en simulation, les chiffres viennent du bilan
  if (evenement.nature === "facture") compteursTri.factures += 1;
  else if (evenement.nature === "doublon") compteursTri.doublons += 1;
  else if (evenement.nature === "anomalie") {
    if (evenement.a_valider) {
      // La facture attend une décision : elle compte dans « À valider »,
      // pas dans « À vérifier ».
      etatInterface.aValider = Number(etatInterface.aValider || 0) + 1;
      majBoutonValidation();
      return;
    }
    compteursTri.aVerifier += 1;
    // Le dossier À vérifier se remplit pendant le tri : ses boutons doivent
    // apparaître tout de suite, sans attendre la fin du tri.
    majBoutonsVerification(true);
  } else return;
  document.getElementById("resultat-factures").textContent = String(compteursTri.factures);
  document.getElementById("resultat-doublons").textContent = String(compteursTri.doublons);
  document.getElementById("resultat-a-verifier").textContent = String(
    compteursTri.aVerifier
  );
}

/* ------------------------------------------------- événements de l'application */
window.surEvenement = function (evenement) {
  if (!evenement) return;

  if (evenement.nature === "progression") {
    const total = evenement.total || 1;
    const index = evenement.index || 1;
    afficherProgression((index / total) * 100, `Analyse de la facture ${index} sur ${total}…`);
    return;
  }

  incrementerCompteur(evenement);

  if (evenement.nature === "facture") {
    ajouterAuJournal(ligneFacture(evenement));
  } else if (evenement.nature === "doublon") {
    ajouterAuJournal(ligneDoublon(evenement));
  } else if (evenement.nature === "ecarte") {
    ajouterAuJournal(ligneEcart(evenement));
  } else if (evenement.nature === "anomalie") {
    ajouterAuJournal(ligneAnomalie(evenement));
  } else if (evenement.nature === "erreur") {
    ajouterAuJournal(ligneErreur(evenement));
  } else if (evenement.nature === "info") {
    ajouterAuJournal(`ℹ️ ${evenement.message || "Information"}`);
  }
};

window.triTermine = function (bilan) {
  etatInterface.enCours = false;
  const simulation = Boolean(bilan && bilan.simulation);
  const arrete = Boolean(bilan && bilan.arrete);
  afficherResultats(bilan || {});
  afficherBoutonArret(false);
  afficherProgression(
    100,
    arrete ? "Tri arrêté" : simulation ? "Simulation terminée" : "Tri terminé"
  );
  setTimeout(masquerProgression, 1200);

  const bouton = document.getElementById("bouton-lancer");
  bouton.disabled = false;
  document.getElementById("curseur-simulation").disabled = false;

  const bandeau = document.getElementById("bandeau-simulation");
  if (bandeau) bandeau.hidden = !simulation;

  const avertissements = (bilan && bilan.avertissements) || [];
  document.getElementById("sous-titre-resultat").textContent = arrete
    ? "Tri arrêté. Les factures déjà traitées restent enregistrées."
    : simulation
      ? "Simulation terminée : rien n'a été changé."
      : avertissements.length
        ? "Le tri est terminé, mais des points restent à vérifier."
        : bilan && bilan.factures > 0
          ? "Vos tableaux Excel sont à jour."
          : "Aucune nouvelle facture à ajouter.";
  if (arrete) {
    afficherMessage("Tri arrêté : aucune autre facture ne sera traitée.");
  } else if (avertissements.length) {
    afficherMessage(
      "Le tri est terminé, mais des points restent à vérifier. Ils sont détaillés dans « Points à vérifier ».",
      10000
    );
  }

  // Une simulation ne change rien : inutile de relire les données réelles,
  // cela effacerait les chiffres de l'essai à blanc.
  if (!simulation) {
    window.pywebview.api.rafraichir().then((etat) => {
      appliquerEtat(etat);
    });
  }
};

/* La sauvegarde hebdomadaire a echoue a l'ouverture : on le dit clairement. */
window.messageSauvegarde = function (information) {
  const texte =
    (information && information.texte) ||
    "La sauvegarde hebdomadaire n'a pas pu être créée.";
  afficherMessage(texte, 10000);
};

/* Le contrôle hebdomadaire des archives a trouvé des PDF non conformes.
   Les alertes du dernier tri restent affichées : elles ne sont pas remplacées. */
window.avertissementsArchives = function (information) {
  const avertissements = (information && information.avertissements) || [];
  if (Array.isArray(avertissements) && avertissements.length) {
    majAvertissements(etatInterface.avertissementsTri, avertissements);
  }
};

/* Une sauvegarde hebdomadaire vient d'être créée pendant que la fenêtre est ouverte. */
window.sauvegardeCreee = function (information) {
  afficherMessage(
    (information && information.texte) || "Sauvegarde hebdomadaire créée.",
    10000
  );
  window.pywebview.api.rafraichir().then((etat) => {
    appliquerEtat(etat);
  });
};

/* La copie externe de fond est terminée : on affiche son résultat. */
window.copieSauvegarde = function (resultat) {
  const ok = !!(resultat && resultat.ok);
  const texte =
    (resultat && resultat.message) ||
    (ok ? "Copie externe terminée." : "La copie externe a échoué.");
  afficherMessage(texte, ok ? 10000 : 12000);
  if (ok) {
    window.pywebview.api
      .rafraichir()
      .then((etat) => appliquerEtat(etat))
      .catch(() => {});
  }
};

window.triErreur = function (erreur) {
  etatInterface.enCours = false;
  masquerProgression();
  afficherBoutonArret(false);
  document.getElementById("bouton-lancer").disabled = false;
  document.getElementById("curseur-simulation").disabled = false;
  const detail = (erreur && erreur.message) || "raison inconnue";
  const interruption = Boolean(erreur && erreur.interruption);
  ajouterAuJournal(`❌ Le tri s'est arrêté : ${detail}`);
  if (interruption) {
    majAvertissements([detail]);
    document.getElementById("sous-titre-resultat").textContent =
      "Le tri a été interrompu. Vérifiez les points signalés.";
  }
  // La cause exacte reste affichée plus longtemps qu'une simple confirmation.
  afficherMessage(interruption ? detail : `Le tri s'est arrêté : ${detail}`, 10000);
};

window.depotRecu = function (etat) {
  appliquerEtat(etat);
  if (etat && etat.ajoutes > 0) {
    afficherMessage(
      etat.ajoutes > 1
        ? `${etat.ajoutes} fichiers ajoutés. Vous pouvez lancer le tri.`
        : "Fichier ajouté. Vous pouvez lancer le tri."
    );
  }
};

window.depotRefuse = function (information) {
  afficherMessage(
    (information && information.message) ||
      "Déposez les fichiers dans le cadre en pointillés, ou cliquez dedans pour les choisir."
  );
};

/* ------------------------------------------------------------------ actions */
async function initialiser() {
  try {
    const etat = await window.pywebview.api.etat_initial();
    appliquerEtat(etat);
  } catch (erreur) {
    afficherMessage("L'application n'a pas pu démarrer complètement.");
  }

  // Rafraîchissement régulier du compteur (dépôt direct dans le dossier).
  setInterval(async () => {
    if (etatInterface.enCours) return;
    try {
      const etat = await window.pywebview.api.rafraichir();
      appliquerEtat(etat);
    } catch (erreur) {
      /* fenêtre en cours de fermeture */
    }
  }, 4000);
}

function brancherBoutons() {
  // -- import d'un tableau Excel existant --------------------------------
  const boutonImport = document.getElementById("bouton-importer-excel");
  if (boutonImport) boutonImport.addEventListener("click", importerTableau);

  // -- tri du tableau TVA (par date ou par total) -------------------------
  const boutonTriMois = document.getElementById("bouton-tri-mois");
  if (boutonTriMois) boutonTriMois.addEventListener("click", basculerTriMoisTva);

  // -- remise a zero -----------------------------------------------------
  const boutonReset = document.getElementById("bouton-reset");
  if (boutonReset) boutonReset.addEventListener("click", ouvrirReinitialisation);
  const boutonFermerReset = document.getElementById("bouton-fermer-reset");
  if (boutonFermerReset) {
    boutonFermerReset.addEventListener("click", () => fermerCouche("voile-reset"));
  }
  const boutonAnnulerReset = document.getElementById("bouton-annuler-reset");
  if (boutonAnnulerReset) {
    boutonAnnulerReset.addEventListener("click", () => fermerCouche("voile-reset"));
  }
  const boutonConfirmerReset = document.getElementById("bouton-confirmer-reset");
  if (boutonConfirmerReset) {
    boutonConfirmerReset.addEventListener("click", confirmerReinitialisation);
  }

  // -- recherche des factures dans les boîtes ----------------------------
  const boutonChercher = document.getElementById("bouton-chercher");
  if (boutonChercher) {
    boutonChercher.addEventListener("click", async () => {
      const libelle = document.getElementById("libelle-chercher");
      const texteAvant = libelle ? libelle.textContent : "";
      boutonChercher.disabled = true;
      if (libelle) libelle.textContent = "Recherche en cours…";
      try {
        const reponse = await window.pywebview.api.rechercher_factures();
        if (reponse && reponse.etat) appliquerEtat(reponse.etat);
        // Une erreur de connexion reste affichée plus longtemps : l'utilisateur
        // doit pouvoir lire la cause exacte avant qu'elle disparaisse.
        afficherMessage(
          (reponse && reponse.message) || "Recherche terminée.",
          reponse && reponse.erreur ? 10000 : 4200
        );
      } catch (erreur) {
        afficherMessage("La recherche n'a pas abouti. Réessayez.");
      } finally {
        if (libelle) libelle.textContent = texteAvant;
        rafraichirBoutonRecherche();
      }
    });
  }

  // -- limite de date de la recherche ------------------------------------
  const choixMois = document.getElementById("choix-plancher-mois");
  const choixAnnee = document.getElementById("choix-plancher-annee");
  if (choixMois) choixMois.addEventListener("change", enregistrerPlancher);
  if (choixAnnee) choixAnnee.addEventListener("change", enregistrerPlancher);

  // -- portail Agiris (export des factures reçues) -----------------------
  const boutonAgiris = document.getElementById("bouton-agiris");
  if (boutonAgiris) {
    boutonAgiris.addEventListener("click", async () => {
      try {
        const ouvert = await window.pywebview.api.ouvrir_portail_agiris();
        afficherMessage(
          ouvert
            ? "Agiris est ouvert dans votre navigateur. Téléchargez l'export de vos factures, puis déposez-le dans le cadre ci-dessus."
            : "Le navigateur n'a pas pu s'ouvrir. Tapez « agiris.cecurity.com » dans votre navigateur."
        );
      } catch (erreur) {
        afficherMessage(
          "Le navigateur n'a pas pu s'ouvrir. Tapez « agiris.cecurity.com » dans votre navigateur."
        );
      }
    });
  }

  // -- bandeau « Mes boîtes » de l'en-tête -------------------------------
  const curseurGmail = document.getElementById("curseur-gmail");
  if (curseurGmail) {
    curseurGmail.addEventListener("click", () => basculerBoite("gmail"));
  }
  const curseurOutlook = document.getElementById("curseur-outlook");
  if (curseurOutlook) {
    curseurOutlook.addEventListener("click", () => basculerBoite("outlook"));
  }

  // -- mails avec un PDF non retenu --------------------------------------
  const boutonMailsIgnores = document.getElementById("bouton-mails-ignores");
  if (boutonMailsIgnores) {
    boutonMailsIgnores.addEventListener("click", ouvrirMailsIgnores);
  }
  const voileMailsIgnores = document.getElementById("voile-mails-ignores");
  if (voileMailsIgnores) {
    const boutonFermerMailsIgnores = document.getElementById(
      "bouton-fermer-mails-ignores"
    );
    if (boutonFermerMailsIgnores) {
      boutonFermerMailsIgnores.addEventListener("click", fermerMailsIgnores);
    }
    voileMailsIgnores.addEventListener("click", (evenement) => {
      if (evenement.target === voileMailsIgnores) fermerMailsIgnores();
    });
  }

  // -- mes factures (recherche) ------------------------------------------
  const boutonFactures = document.getElementById("bouton-factures");
  if (boutonFactures) {
    boutonFactures.addEventListener("click", ouvrirMesFactures);
  }
  const voileFactures = document.getElementById("voile-factures");
  if (voileFactures) {
    document
      .getElementById("bouton-fermer-factures")
      .addEventListener("click", fermerMesFactures);
    voileFactures.addEventListener("click", (evenement) => {
      if (evenement.target === voileFactures) fermerMesFactures();
    });
    const champRecherche = document.getElementById("champ-recherche-facture");
    champRecherche.addEventListener("input", () => {
      clearTimeout(mesFactures.minuterie);
      mesFactures.minuterie = setTimeout(
        () => chargerMesFactures(champRecherche.value),
        250
      );
    });
    champRecherche.addEventListener("keydown", (evenement) => {
      if (evenement.key !== "Enter") return;
      evenement.preventDefault();
      clearTimeout(mesFactures.minuterie);
      chargerMesFactures(champRecherche.value);
    });
    [
      "filtre-fournisseur",
      "filtre-type",
      "filtre-pdf",
      "filtre-debut",
      "filtre-fin",
    ].forEach((id) => {
      const element = document.getElementById(id);
      if (!element) return;
      element.addEventListener("change", () => {
        clearTimeout(mesFactures.minuterie);
        chargerMesFactures(champRecherche.value);
      });
    });
    ["filtre-montant-min", "filtre-montant-max"].forEach((id) => {
      const element = document.getElementById(id);
      if (!element) return;
      element.addEventListener("input", () => {
        clearTimeout(mesFactures.minuterie);
        mesFactures.minuterie = setTimeout(
          () => chargerMesFactures(champRecherche.value),
          300
        );
      });
    });
    const boutonResetFiltres = document.getElementById("bouton-reinitialiser-filtres");
    if (boutonResetFiltres) {
      boutonResetFiltres.addEventListener("click", () => {
        reinitialiserChampsFiltresFactures();
        clearTimeout(mesFactures.minuterie);
        chargerMesFactures(champRecherche.value);
      });
    }
    const boutonExporterFactures = document.getElementById("bouton-exporter-factures");
    if (boutonExporterFactures) {
      boutonExporterFactures.addEventListener("click", exporterSelectionFactures);
    }
  }

  // -- corriger une facture ----------------------------------------------
  const voileCorriger = document.getElementById("voile-corriger");
  if (voileCorriger) {
    document
      .getElementById("bouton-fermer-corriger")
      .addEventListener("click", () => fermerCorrection(true));
    document
      .getElementById("bouton-abandonner-correction")
      .addEventListener("click", () => fermerCorrection(true));
    document
      .getElementById("bouton-enregistrer-correction")
      .addEventListener("click", enregistrerCorrection);
    const choixStatutCorrection = document.getElementById("corriger-statut-paiement");
    if (choixStatutCorrection) {
      choixStatutCorrection.addEventListener("change", majBlocPaiement);
    }
    const choixTypeCorrection = document.getElementById("corriger-type");
    if (choixTypeCorrection) {
      choixTypeCorrection.addEventListener("change", majBlocPaiement);
    }
    document.getElementById("corriger-montant").addEventListener("keydown", (evenement) => {
      if (evenement.key !== "Enter") return;
      evenement.preventDefault();
      enregistrerCorrection();
    });
    voileCorriger.addEventListener("click", (evenement) => {
      if (evenement.target === voileCorriger) fermerCorrection(true);
    });
  }

  // -- annuler une facture -----------------------------------------------
  const voileAnnuler = document.getElementById("voile-annuler");
  if (voileAnnuler) {
    document
      .getElementById("bouton-fermer-annuler")
      .addEventListener("click", () => fermerAnnulation(true));
    document
      .getElementById("bouton-garder-facture")
      .addEventListener("click", () => fermerAnnulation(true));
    document
      .getElementById("bouton-confirmer-annulation")
      .addEventListener("click", confirmerAnnulation);
    voileAnnuler.addEventListener("click", (evenement) => {
      if (evenement.target === voileAnnuler) fermerAnnulation(true);
    });
  }

  // -- sauvegardes ------------------------------------------------------
  const boutonSauvegarder = document.getElementById("bouton-sauvegarder");
  if (boutonSauvegarder) {
    boutonSauvegarder.addEventListener("click", sauvegarderMaintenant);
  }
  const boutonChoisirCopie = document.getElementById("bouton-choisir-copie");
  if (boutonChoisirCopie) {
    boutonChoisirCopie.addEventListener("click", choisirCopieSauvegardes);
  }
  const boutonOublierCopie = document.getElementById("bouton-oublier-copie");
  if (boutonOublierCopie) {
    boutonOublierCopie.addEventListener("click", oublierCopieSauvegardes);
  }
  const boutonEnregistrerCle = document.getElementById("bouton-enregistrer-cle");
  if (boutonEnregistrerCle) {
    boutonEnregistrerCle.addEventListener("click", enregistrerCopieCle);
  }

  // -- restauration d'une sauvegarde -------------------------------------
  const boutonRestaurer = document.getElementById("bouton-restaurer");
  if (boutonRestaurer) {
    boutonRestaurer.addEventListener("click", ouvrirRestauration);
  }
  const voileRestauration = document.getElementById("voile-restauration");
  if (voileRestauration) {
    document
      .getElementById("bouton-fermer-restauration")
      .addEventListener("click", () => fermerCouche("voile-restauration"));
    document
      .getElementById("bouton-fermer-restauration-pied")
      .addEventListener("click", () => fermerCouche("voile-restauration"));
    voileRestauration.addEventListener("click", (evenement) => {
      if (evenement.target === voileRestauration) fermerCouche("voile-restauration");
    });
    const choixSauvegarde = document.getElementById("choix-sauvegarde");
    if (choixSauvegarde) {
      choixSauvegarde.addEventListener("change", verifierSauvegardeChoisie);
    }
    const confirmationRestauration = document.getElementById(
      "confirmation-restauration"
    );
    if (confirmationRestauration) {
      confirmationRestauration.addEventListener("change", majBoutonRestaurer);
    }
    document
      .getElementById("bouton-choisir-sauvegarde")
      .addEventListener("click", choisirAutreSauvegarde);
    document
      .getElementById("bouton-restaurer-temporaire")
      .addEventListener("click", restaurerDansTemporaire);
    document
      .getElementById("bouton-ouvrir-restauration")
      .addEventListener("click", ouvrirDossierRestaure);
  }

  // -- tri automatique quotidien ----------------------------------------
  const curseurAuto = document.getElementById("curseur-auto");
  if (curseurAuto) {
    curseurAuto.addEventListener("click", basculerTriAuto);
  }
  ["champ-heure-auto", "champ-minute-auto"].forEach((identifiant) => {
    const champ = document.getElementById(identifiant);
    if (champ) champ.addEventListener("change", changerHeureAuto);
  });

  const voileBoites = document.getElementById("voile-boites");
  const boutonBoites = document.getElementById("bouton-boites");
  if (boutonBoites) {
    boutonBoites.addEventListener("click", ouvrirBoites);
  }
  if (voileBoites) {
    document.getElementById("bouton-fermer-boites").addEventListener("click", fermerBoites);
    voileBoites.addEventListener("click", (evenement) => {
      if (evenement.target === voileBoites) fermerBoites();
    });
    document
      .getElementById("bouton-enregistrer-gmail")
      .addEventListener("click", enregistrerGmail);
    document
      .getElementById("bouton-deconnecter-gmail")
      .addEventListener("click", deconnecterGmail);
  }

  document.querySelectorAll("[data-modifier]").forEach((bouton) => {
    bouton.addEventListener("click", async () => {
      const cle = bouton.dataset.modifier;
      const etat = cle.startsWith("fichier_")
        ? await window.pywebview.api.choisir_fichier(cle)
        : await window.pywebview.api.choisir_dossier(cle);
      appliquerEtat(etat);
      if (etat && etat.message) afficherMessage(etat.message);
      else afficherMessage("Choix mémorisé.");
    });
  });

  document.querySelectorAll("[data-ouvrir]").forEach((bouton) => {
    bouton.addEventListener("click", async () => {
      const cle = bouton.dataset.ouvrir;
      const ok = await window.pywebview.api.ouvrir_element(cle);
      if (!ok) afficherMessage("Impossible d'ouvrir cet emplacement.");
    });
  });

  const zone = document.getElementById("zone-depot");
  const ouvrirAjout = async () => {
    const etat = await window.pywebview.api.ajouter_fichiers();
    appliquerEtat(etat);
    if (etat && etat.ajoutes > 0) {
      afficherMessage(
        etat.ajoutes > 1
          ? `${etat.ajoutes} fichiers ajoutés. Vous pouvez lancer le tri.`
          : "Fichier ajouté. Vous pouvez lancer le tri."
      );
    }
  };
  zone.addEventListener("click", ouvrirAjout);
  zone.addEventListener("keydown", (evenement) => {
    if (evenement.key === "Enter" || evenement.key === " ") {
      evenement.preventDefault();
      ouvrirAjout();
    }
  });

  // Le dépôt natif est traité côté application ; ici on ne fait que
  // l'effet visuel et l'empêchement d'ouverture du fichier dans la page.
  ["dragenter", "dragover"].forEach((type) => {
    zone.addEventListener(type, (evenement) => {
      evenement.preventDefault();
      zone.classList.add("survol");
    });
  });
  ["dragleave", "dragend", "drop"].forEach((type) => {
    zone.addEventListener(type, (evenement) => {
      evenement.preventDefault();
      zone.classList.remove("survol");
    });
  });

  const caseSimulation = document.getElementById("curseur-simulation");
  if (caseSimulation) caseSimulation.addEventListener("change", rafraichirCompteur);

  document.getElementById("bouton-lancer").addEventListener("click", async () => {
    const simulation = Boolean(caseSimulation && caseSimulation.checked);
    reinitialiserJournal();
    remettreCompteursAZero();
    etatInterface.enCours = true;
    document.getElementById("bouton-lancer").disabled = true;
    if (caseSimulation) caseSimulation.disabled = true;
    document.getElementById("sous-titre-resultat").textContent = simulation
      ? "Simulation en cours…"
      : "Tri en cours…";
    afficherProgression(3, simulation ? "Simulation du tri…" : "Préparation du tri…");
    afficherBoutonArret(true);

    const reponse = await window.pywebview.api.lancer_tri(simulation);
    if (!reponse || !reponse.demarre) {
      etatInterface.enCours = false;
      afficherBoutonArret(false);
      document.getElementById("bouton-lancer").disabled = false;
      if (caseSimulation) caseSimulation.disabled = false;
      afficherMessage((reponse && reponse.message) || "Un tri est déjà en cours.");
    }
  });

  // L'arrêt est coopératif : la facture en cours va au bout, puis le tri
  // s'arrête avant la suivante. Les fichiers déjà rangés restent en place.
  const boutonArreter = document.getElementById("bouton-arreter-tri");
  if (boutonArreter) {
    boutonArreter.addEventListener("click", async () => {
      boutonArreter.disabled = true;
      boutonArreter.textContent = "Arrêt en cours…";
      try {
        const reponse = await window.pywebview.api.arreter_tri();
        if (reponse && reponse.arret) {
          afficherMessage(reponse.message);
        } else {
          boutonArreter.disabled = false;
          boutonArreter.textContent = "Arrêter le tri";
          afficherMessage((reponse && reponse.message) || "Aucun tri n'est en cours.");
        }
      } catch (erreur) {
        boutonArreter.disabled = false;
        boutonArreter.textContent = "Arrêter le tri";
        afficherMessage("L'arrêt n'a pas pu être demandé. Réessayez dans un instant.");
      }
    });
  }

  document.getElementById("bouton-a-verifier").addEventListener("click", async () => {
    await window.pywebview.api.ouvrir_a_verifier();
  });

  // Une facture qui a echoue pour une raison passagere (coupure Internet,
  // service d'IA indisponible) peut etre relancee sans manipulation de dossiers.
  document.getElementById("bouton-reessayer-verifier").addEventListener("click", async () => {
    const bouton = document.getElementById("bouton-reessayer-verifier");
    bouton.disabled = true;
    try {
      const reponse = await window.pywebview.api.reessayer_a_verifier();
      if (reponse && reponse.etat) appliquerEtat(reponse.etat);
      const deplaces = (reponse && reponse.deplaces) || 0;
      if (deplaces < 1) {
        afficherMessage((reponse && reponse.message) || "Aucune facture à réessayer.");
      } else {
        afficherMessage(
          `${deplaces} ${nombre(deplaces, {
            singulier: "facture a été remise",
            pluriel: "factures ont été remises",
          })} dans le dossier d'arrivée. Cliquez sur « Lancer le tri maintenant » pour les analyser à nouveau.`
        );
      }
    } finally {
      bouton.disabled = false;
    }
  });

  // -- validation humaine avant comptabilisation -------------------------
  const boutonValiderFactures = document.getElementById("bouton-valider-factures");
  if (boutonValiderFactures) {
    boutonValiderFactures.addEventListener("click", ouvrirValidation);
  }
  const voileValidation = document.getElementById("voile-validation");
  if (voileValidation) {
    const fermerValidationBouton = document.getElementById("bouton-fermer-validation");
    if (fermerValidationBouton) {
      fermerValidationBouton.addEventListener("click", fermerValidation);
    }
    const boutonDossierValidation = document.getElementById("bouton-dossier-validation");
    if (boutonDossierValidation) {
      boutonDossierValidation.addEventListener("click", async () => {
        const ouvert = await window.pywebview.api.ouvrir_a_verifier();
        if (!ouvert) afficherMessage("Impossible d'ouvrir le dossier À vérifier.");
      });
    }
    voileValidation.addEventListener("click", (evenement) => {
      if (evenement.target === voileValidation) fermerValidation();
    });
  }
  const voileRefuser = document.getElementById("voile-refuser");
  if (voileRefuser) {
    const fermerRefuser = document.getElementById("bouton-fermer-refuser");
    if (fermerRefuser) {
      fermerRefuser.addEventListener("click", () => fermerRefus(true));
    }
    const annulerRefus = document.getElementById("bouton-annuler-refus");
    if (annulerRefus) {
      annulerRefus.addEventListener("click", () => fermerRefus(true));
    }
    const confirmerRefus = document.getElementById("bouton-confirmer-refus");
    if (confirmerRefus) {
      confirmerRefus.addEventListener("click", confirmerRefusFacture);
    }
    voileRefuser.addEventListener("click", (evenement) => {
      if (evenement.target === voileRefuser) fermerRefus(true);
    });
  }

  // -- boîte Outlook -----------------------------------------------------
  document.getElementById("bouton-enregistrer-outlook").addEventListener("click", async () => {
    const champ = document.getElementById("champ-outlook");
    const identifiant = champ.value.trim();
    if (!identifiant) {
      afficherMessage("Collez l'identifiant d'application avant d'enregistrer.");
      return;
    }
    const etat = await window.pywebview.api.enregistrer_outlook(identifiant);
    champ.value = "";
    appliquerEtat(etat);
    afficherMessage("Identifiant enregistré. Vous pouvez connecter votre boîte.");
  });

  document.getElementById("bouton-connecter-outlook").addEventListener("click", async () => {
    const reponse = await window.pywebview.api.connecter_outlook();
    if (!reponse || !reponse.demarre) {
      afficherMessage((reponse && reponse.message) || "Connexion impossible pour le moment.");
      return;
    }
    if (reponse.etat) appliquerEtat(reponse.etat);
    afficherCodeOutlook(reponse);
  });

  document.getElementById("bouton-ouvrir-microsoft").addEventListener("click", async () => {
    await window.pywebview.api.ouvrir_lien_outlook();
  });

  document.getElementById("bouton-choisir-dossiers-outlook").addEventListener("click", () => {
    ouvrirChoixDossiers();
  });

  const listeDossiers = document.getElementById("liste-dossiers-outlook");
  if (listeDossiers) {
    listeDossiers.addEventListener("change", compterDossiersCoches);
  }

  document.getElementById("bouton-enregistrer-dossiers-outlook").addEventListener("click", () => {
    enregistrerDossiersOutlook();
  });

  document.getElementById("bouton-fermer-dossiers-outlook").addEventListener("click", () => {
    fermerChoixDossiers();
  });

  document.getElementById("bouton-deconnecter-outlook").addEventListener("click", async () => {
    const etat = await window.pywebview.api.deconnecter_outlook();
    appliquerEtat(etat);
    afficherMessage("Boîte Outlook déconnectée.");
  });

  // -- fenêtre de réglages ------------------------------------------------
  const voile = document.getElementById("voile");
  const champCle = document.getElementById("champ-cle");
  const aide = document.getElementById("aide-cle");

  const ouvrirModale = () => {
    const reglages = etatInterface.reglages || {};
    document.querySelectorAll('input[name="fournisseur"]').forEach((radio) => {
      radio.checked = radio.value === (reglages.fournisseur_ia || "gemini");
    });
    champCle.value = "";
    aide.textContent = reglages.cle_enregistree
      ? `Une clé est déjà enregistrée (${reglages.cle_masquee || "••••"}). Laissez vide pour la conserver.`
      : "Aucune clé enregistrée : seules les factures électroniques seront lues.";
    ouvrirCouche("voile");
    champCle.focus();
  };

  const fermerModale = () => {
    fermerCouche("voile");
  };

  // -- fenêtres d'explication (boutons « i ») -----------------------------
  document.querySelectorAll("[data-aide]").forEach((bouton) => {
    bouton.addEventListener("click", () => afficherAide(bouton.dataset.aide));
  });

  const voileAide = document.getElementById("voile-aide");
  document.getElementById("bouton-fermer-aide").addEventListener("click", fermerAide);
  document.getElementById("bouton-compris-aide").addEventListener("click", fermerAide);
  voileAide.addEventListener("click", (evenement) => {
    if (evenement.target === voileAide) fermerAide();
  });

  // Les liens des explications s'ouvrent dans le vrai navigateur.
  document.getElementById("corps-aide").addEventListener("click", async (evenement) => {
    const lien = evenement.target.closest("a[href]");
    if (!lien) return;
    evenement.preventDefault();
    const url = lien.getAttribute("href") || "";
    if (!/^https?:\/\//i.test(url)) return;
    try {
      await window.pywebview.api.ouvrir_lien(url);
    } catch (erreur) {
      window.open(url, "_blank");
    }
  });

  document.getElementById("bouton-reglages-ia").addEventListener("click", ouvrirModale);
  document.getElementById("bouton-fermer-modale").addEventListener("click", fermerModale);
  voile.addEventListener("click", (evenement) => {
    if (evenement.target === voile) fermerModale();
  });


  document.getElementById("bouton-enregistrer-ia").addEventListener("click", async () => {
    const choisi = document.querySelector('input[name="fournisseur"]:checked');
    const fournisseur = choisi ? choisi.value : "gemini";
    const etat = await window.pywebview.api.enregistrer_ia(fournisseur, champCle.value.trim());
    appliquerEtat(etat);
    fermerModale();
    afficherMessage("Réglages enregistrés.");
  });
}

/* ---------------------------------------------------------- fenêtres d'aide */
const AIDES = {
  mes_factures: {
    titre: "Retrouver une facture, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Cette fenêtre sert à <strong>retrouver une facture déjà rangée</strong> et à ouvrir
        son PDF, sans passer par Excel ni par le dossier de rangement.
      </p>

      <h3>Comment chercher</h3>
      <p>
        Tapez dans le champ, au choix :
      </p>
      <ul>
        <li>le <strong>nom du fournisseur</strong>, même sans les accents (tapez « societe » pour « Société ») ;</li>
        <li>un <strong>mois</strong> en toutes lettres (« novembre ») ou en chiffres (« 11 ») ;</li>
        <li>une <strong>date</strong>, par exemple « 2026-11-05 » ;</li>
        <li>un <strong>numéro de facture</strong>, par exemple « FA-2026-0417 » ;</li>
        <li>un <strong>montant</strong>, par exemple « 1200 » ou « 1200,00 » ;</li>
        <li>un <strong>statut de paiement</strong> : « payée », « à payer » ou « en retard ».</li>
      </ul>
      <p>
        Pas besoin d'appuyer sur un bouton : la liste se met à jour pendant que vous tapez.
        Vous pouvez aussi taper plusieurs mots, comme « bihr novembre ».
      </p>

      <h3>Ouvrir la facture</h3>
      <p>
        Chaque ligne affiche la date, le fournisseur, le numéro, le montant, puis un bouton
        <strong>« Ouvrir le PDF »</strong>. Cliquez dessus : le PDF s'ouvre dans votre lecteur
        habituel. Vous pouvez alors l'imprimer ou l'envoyer par e-mail.
      </p>

      <h3>Suivre les paiements</h3>
      <p>
        Chaque facture porte une étiquette <strong>« À payer »</strong>, <strong>« En retard »</strong>
        ou <strong>« Payée »</strong>. Le bouton <strong>« Marquer payée »</strong> enregistre le
        paiement à la date du jour ; <strong>« Marquer à payer »</strong> retire cette date. La date
        d'échéance et la date de paiement se modifient aussi dans <strong>« Corriger »</strong>.
      </p>

      <h3>Filtrer la liste</h3>
      <p>
        Sous le champ de recherche, les filtres permettent de garder seulement :
      </p>
      <ul>
        <li>un <strong>fournisseur</strong> précis ;</li>
        <li>une <strong>période</strong>, avec une date de début et une date de fin ;</li>
        <li>un <strong>type</strong> : factures ou avoirs ;</li>
        <li>un <strong>montant TTC</strong> minimum et maximum (le montant d'un avoir est comparé en valeur positive) ;</li>
        <li>les factures dont le <strong>PDF</strong> est présent, ou introuvable.</li>
      </ul>
      <p>
        Les filtres se combinent avec le texte cherché. Le bouton <strong>« Effacer les
        filtres »</strong> remet les filtres à zéro sans effacer le texte cherché.
      </p>

      <h3>Exporter la sélection</h3>
      <p>
        Le bouton <strong>« Exporter la sélection »</strong> enregistre un fichier Excel
        <strong>.xlsx</strong> avec toutes les factures qui correspondent à la recherche et aux
        filtres, même s'il y en a plus de 80. Le fichier contient la date, le fournisseur, le
        numéro, le type, les montants HT, TVA et TTC, la date d'échéance, le statut de paiement,
        la date de paiement et la présence du PDF. Vous choisissez où l'enregistrer.
      </p>

      <h3>Corriger ou annuler une facture</h3>
      <p>
        Chaque ligne propose aussi <strong>« Corriger »</strong> et <strong>« Annuler »</strong> :
        le premier répare une erreur de lecture, le second retire une facture saisie par erreur.
        Les deux ont leur propre bouton « i » qui explique tout en détail.
      </p>

      <h3>Les avoirs</h3>
      <p>
        Les avoirs apparaissent en orange avec la mention « Avoir » et un montant négatif.
        Ce sont des notes de crédit reçues d'un fournisseur.
      </p>

      <h3>« PDF introuvable »</h3>
      <p>
        Cela veut dire que le fichier a été déplacé ou renommé hors du logiciel. La facture
        reste enregistrée dans les tableaux (rien n'est perdu), mais le PDF n'est plus à
        l'endroit prévu. Ouvrez le dossier <strong>archives_fournisseurs</strong> et cherchez
        le nom du fournisseur : le fichier y est sans doute encore.
      </p>

      <h3>Est-ce que cela envoie quelque chose sur Internet ?</h3>
      <p>
        Non. La recherche se fait uniquement dans les données déjà présentes sur cet ordinateur.
        Aucun e-mail n'est lu, rien n'est envoyé.
      </p>
    `,
  },
  corriger_facture: {
    titre: "Corriger une facture, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Il arrive qu'une facture soit mal lue : un nom de fournisseur à moitié écrit, un
        numéro qui manque, une date fausse, un montant décalé. Cette fenêtre sert à
        <strong>réparer ces erreurs sans rien ressaisir ailleurs</strong>.
      </p>

      <h3>Ce que vous pouvez changer</h3>
      <ul>
        <li>le <strong>nom du fournisseur</strong>, tel qu'il est écrit sur la facture ;</li>
        <li>le <strong>numéro de facture</strong> ;</li>
        <li>la <strong>date</strong> : cliquez sur le calendrier, ou tapez 05/11/2026 ;</li>
        <li>le <strong>montant total, toutes taxes comprises</strong> : celui qui est tout en bas de la facture ;</li>
        <li>le <strong>type</strong> : « Facture » pour un achat, « Avoir » pour une note de crédit d'un fournisseur ;</li>
        <li>la <strong>date d'échéance</strong> : la date limite de paiement écrite sur la facture, ou rien ;</li>
        <li>le <strong>suivi du paiement</strong> : « À payer » ou « Payée », avec la date du paiement.</li>
      </ul>
      <p>
        Un avoir n'a pas de suivi de paiement : ces champs sont masqués pour un avoir.
      </p>

      <h3>Et la TVA ?</h3>
      <p>
        Vous n'avez pas à la calculer. Le logiciel la déduit du montant total que vous tapez,
        avec le même taux que la facture. Vous n'avez donc qu'un seul chiffre à recopier.
      </p>
      <p>
        Si la facture est signalée parce que son taux de TVA n'a pas de compte comptable,
        une liste <strong>« Nouveau taux de TVA »</strong> apparaît. Choisissez 20 %, 10 %,
        5,5 % ou 2,1 % : il s'applique uniquement aux lignes dont le taux n'a pas de compte
        comptable. Le montant TTC reste le même, le HT et la TVA sont recalculés, et l'export
        comptable est débloqué sans annuler la facture.
      </p>

      <h3>Que se passe-t-il après « Enregistrer la correction » ?</h3>
      <p>
        La ligne est corrigée, puis <strong>les deux tableaux Excel et le dossier de votre
        comptable sont refaits automatiquement</strong>, avec les bons chiffres. Vous n'avez
        aucun autre bouton à cliquer. Le PDF, lui, reste à sa place.
      </p>

      <h3>Si le logiciel refuse</h3>
      <p>
        Deux messages sont possibles :
      </p>
      <ul>
        <li><strong>« Tapez le nom du fournisseur »</strong> ou <strong>« le numéro »</strong> :
        ces deux cases ne peuvent pas rester vides.</li>
        <li><strong>« Une autre facture n° … existe déjà »</strong> : deux factures ne peuvent
        pas porter le même numéro chez le même fournisseur. Vérifiez sur le papier, ou
        annulez d'abord l'autre facture.</li>
      </ul>
      <p class="astuce-aide">
        Vous vous êtes trompé dans votre correction ? Rouvrez la fiche et corrigez de nouveau :
        rien n'est définitif.
      </p>
    `,
  },
  annuler_facture: {
    titre: "Annuler une facture, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        « Annuler » retire complètement une facture de vos tableaux, comme si elle n'avait
        jamais été enregistrée. Cela sert quand la facture a été saisie <strong>par erreur</strong> :
        mauvais document, facture d'un autre commerce, fichier en double.
      </p>

      <h3>Attention : ne confondez pas avec un avoir</h3>
      <p>
        Un <strong>avoir</strong> est un vrai document envoyé par le fournisseur pour vous
        rembourser quelque chose. Il doit rester dans vos tableaux, avec le type « Avoir ».
        « Annuler » sert uniquement à effacer une erreur de saisie.
      </p>

      <h3>Ce qui se passe quand vous confirmez</h3>
      <ul>
        <li>la facture disparaît de la liste et des deux tableaux Excel ;</li>
        <li>le dossier de votre comptable est refait aussitôt, sans cette facture ;</li>
        <li>le PDF n'est <strong>pas supprimé</strong> : il est déplacé dans un dossier
        <strong>factures_annulees</strong>, à côté de vos archives.</li>
      </ul>
      <p>
        Vous pouvez donc revenir en arrière à la main : si vous vous êtes trompé, le PDF est
        toujours là, et il suffit de le redéposer dans l'étape 2 pour le faire réenregistrer.
      </p>

      <h3>Y a-t-il un bouton pour annuler l'annulation ?</h3>
      <p>
        Non, mais rien n'est perdu. Le PDF reste dans le dossier « factures_annulees » :
        déposez-le de nouveau dans le cadre de l'étape 2, puis lancez le tri, et la facture
        reviendra dans les tableaux.
      </p>
      <p class="astuce-aide">
        En cas de doute, ne confirmez pas : cliquez sur « Non, la garder ». Rien ne sera modifié.
      </p>
    `,
  },
  relance: {
    titre: "Les factures peut-être manquantes, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Certains fournisseurs vous facturent à intervalle régulier : une fois par mois,
        tous les deux mois, etc. Quand une facture de ce type n'arrive pas, il est utile de
        s'en apercevoir, sans pour autant s'inquiéter tout de suite.
      </p>

      <h3>Rien n'est envoyé à personne</h3>
      <p>
        Le logiciel <strong>n'écrit à aucun fournisseur</strong> et n'envoie aucun e-mail.
        Il ne fait que vous montrer une petite liste : c'est vous qui décidez de regarder,
        de chercher dans votre boîte, ou de ne rien faire.
      </p>

      <h3>Pourquoi la liste est souvent vide</h3>
      <p>
        Un fournisseur n'est surveillé que si le logiciel connaît bien son rythme : au moins
        <strong>six factures</strong> et des intervalles qui se ressemblent. Si vous commandez
        rarement, ou à des moments variables, il n'apparaîtra jamais ici : chez lui, un trou
        dans les factures est parfaitement normal.
      </p>
      <p>
        Même chez un fournisseur régulier, l'alerte attend <strong>beaucoup plus</strong> que
        le délai habituel : plus du double du temps normal, et jamais avant un mois et demi
        de retard. Pas de forcing, donc.
      </p>

      <h3>Quand un fournisseur apparaît</h3>
      <p>
        La ligne indique la date de sa dernière facture, son rythme habituel et le nombre de
        jours écoulés depuis. Deux boutons :
      </p>
      <ul>
        <li><strong>« Voir ses factures »</strong> ouvre votre liste de factures déjà filtrée
        sur ce fournisseur, pour vérifier qu'une facture n'a pas déjà été rangée ;</li>
        <li><strong>« J'ai vérifié »</strong> retire ce fournisseur de la liste. Il n'y
        reviendra qu'après une nouvelle facture de sa part et un nouveau retard important.</li>
      </ul>

      <h3>Ce que cela ne fait pas</h3>
      <p>
        Aucune facture n'est créée, aucun montant n'est modifié, rien n'est bloqué.
        Un fournisseur absent de la liste n'est pas forcément à jour : c'est simplement
        que le logiciel n'a rien remarqué d'inhabituel.
      </p>
      <p class="astuce-aide">
        Si vous savez qu'un fournisseur a arrêté de vous livrer, cliquez sur « J'ai vérifié » :
        la ligne disparaît et ne revient plus.
      </p>
    `,
  },
  doublon_proche: {
    titre: "Deux factures qui se ressemblent, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Le logiciel sait déjà reconnaître une facture reçue deux fois à l'identique : il la
        range alors dans le dossier « doublons ignorés » sans la compter. Mais il existe des
        cas plus discrets, où deux factures sont <strong>presque pareilles sans être
        exactement les mêmes</strong>. Cette petite liste les montre, pour que vous puissiez
        vérifier d'un coup d'œil.
      </p>

      <h3>Les deux cas possibles</h3>
      <ul>
        <li><strong>Numéros presque identiques :</strong> le fournisseur a renvoyé la facture
        avec un numéro qui commence par le même numéro. Par exemple « F5230369115 » et
        « F5230369115002 ».</li>
        <li><strong>Même fournisseur, même montant, dates proches :</strong> deux factures du
        même fournisseur, pour exactement le même montant, arrivées à trois semaines ou moins
        l'une de l'autre, avec deux numéros différents.</li>
      </ul>

      <h3>Rien n'est supprimé automatiquement</h3>
      <p>
        Ce sont des <strong>soupçons, pas des certitudes</strong> : deux achats réellement
        différents peuvent avoir le même montant la même semaine. C'est pourquoi les deux
        factures restent enregistrées dans vos tableaux, et que le logiciel attend votre avis.
      </p>

      <h3>Que faire quand une ligne apparaît</h3>
      <p>
        <strong>Cliquez sur la ligne</strong> : les deux PDF s'ouvrent en même temps, dans votre
        lecteur habituel, et vous pouvez les comparer côte à côte. Au clavier, placez-vous sur
        la ligne avec la touche Tab, puis appuyez sur Entrée.
      </p>
      <ul>
        <li><strong>« Voir ces factures »</strong> ouvre la fenêtre « Mes factures » déjà
        filtrée sur ce fournisseur : vous y trouvez les deux PDF, avec le bouton
        « Ouvrir le PDF ».</li>
        <li>Si c'est vraiment la même facture deux fois, ouvrez le <strong>PDF de la seconde</strong>
        pour être sûr, puis cliquez sur <strong>« Annuler »</strong> à sa droite. La facture en
        trop disparaîtra des tableaux, et son PDF sera conservé dans le dossier
        <strong>factures_annulees</strong>.</li>
        <li>Si ce sont deux factures différentes, cliquez sur <strong>« Ce sont deux factures »</strong> :
        la paire ne sera plus jamais signalée.</li>
      </ul>

      <h3>Pourquoi la liste est souvent vide</h3>
      <p>
        Les vrais doublons sont déjà bloqués au moment du tri. Il reste seulement ces cas
        rares : la plupart du temps, ce bloc n'apparaît pas du tout. Une facture isolée,
        ou deux factures du même fournisseur à plus de trois semaines d'écart, ne sont
        jamais montrées.
      </p>

      <h3>Est-ce que cela envoie quelque chose ?</h3>
      <p>
        Non. Tout se passe sur cet ordinateur, dans vos données déjà enregistrées. Aucun
        fournisseur n'est contacté, aucun e-mail n'est écrit ni envoyé.
      </p>
      <p class="astuce-aide">
        En cas de doute, ne cliquez sur rien : la facture reste dans vos tableaux, et vous
        pourrez vérifier plus tard sur le papier.
      </p>
    `,
  },
  import: {
    titre: "Importer votre tableau Excel, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Si vous teniez déjà vos factures dans un tableau Excel, inutile de tout
        ressaisir. Le logiciel lit votre fichier et <strong>ne garde que ce qui manque</strong>.
      </p>

      <h3>Ce qui est reconnu</h3>
      <ul>
        <li>les colonnes <strong>Date</strong>, <strong>Fournisseur</strong>,
          <strong>Numéro de facture</strong>, <strong>Type</strong>,
          <strong>Montant HT</strong>, <strong>TVA</strong>, <strong>Montant TTC</strong> ;</li>
        <li>peu importe l'ordre des colonnes et les lignes de titre au-dessus ;</li>
        <li>les montants écrits « 1 234,56 € », et les dates en 05/11/2026 ou 2026-11-05 ;</li>
        <li>les avoirs (montants négatifs ou ligne marquée « Avoir »).</li>
      </ul>

      <h3>Pas de doublon</h3>
      <p>
        Une facture déjà enregistrée — même fournisseur et même numéro — n'est jamais
        ajoutée deux fois. Les lignes de total et les doublons internes au tableau sont
        ignorés. Ensuite, vos deux tableaux sont réécrits avec toutes les factures,
        triées par date puis par fournisseur.
      </p>

      <h3>Votre fichier d'origine</h3>
      <p>
        Il n'est jamais modifié : le logiciel le lit seulement et écrit le résultat dans
        <strong>vos tableaux habituels</strong> (Suivi général et Calcul de la TVA).
      </p>
    `,
  },
  reset: {
    titre: "« Repartir de zéro », expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Ce bouton remet l'application exactement comme au premier jour : plus aucune
        facture enregistrée, tableaux vides, dossiers de travail vidés.
      </p>

      <h3>Une sauvegarde est faite avant</h3>
      <p>
        Tout est d'abord copié dans <strong>« mes sauvegardes »</strong>, dans un dossier
        qui commence par <strong>AVANT_RESET</strong>. Vos anciennes factures (PDF compris)
        et vos anciens tableaux y restent, même après l'effacement.
      </p>

      <h3>Ce qui est conservé</h3>
      <ul>
        <li>vos réglages et vos dossiers choisis ;</li>
        <li>votre clé d'accès et vos boîtes de messagerie connectées ;</li>
        <li>la limite de date choisie pour la recherche.</li>
      </ul>

      <h3>Après la remise à zéro</h3>
      <p>
        Les e-mails seront relus au prochain tri, et vous pouvez réinjecter un ancien
        tableau avec le bouton <strong>« Importer mon tableau »</strong> pour retrouver
        vos factures, sans doublon.
      </p>
    `,
  },
  plancher: {
    titre: "La limite de date, expliquée simplement",
    contenu: `
      <p class="intro-aide">
        Votre boîte mail contient peut-être des milliers de messages. Ce réglage indique
        <strong>à partir de quand</strong> le logiciel a le droit de chercher vos factures :
        tout ce qui est plus ancien que le mois choisi est laissé de côté.
      </p>

      <h3>Comment s'en servir</h3>
      <ul>
        <li>choisissez le mois et l'année (par exemple septembre 2023) ;</li>
        <li>le réglage est enregistré tout de suite, sans autre bouton à cliquer ;</li>
        <li>la recherche suivante — manuelle ou automatique — s'arrête à cette date.</li>
      </ul>

      <h3>À quoi cela sert</h3>
      <ul>
        <li>la recherche est plus rapide, car les vieux mails ne sont pas examinés ;</li>
        <li>vous évitez de récupérer d'anciennes factures déjà comptabilisées ailleurs ;</li>
        <li>vous pouvez revenir en arrière à tout moment en changeant le mois.</li>
      </ul>

      <h3>Vos e-mails restent intacts</h3>
      <p>
        Cette limite ne fait que réduire ce que le logiciel regarde : aucun mail n'est
        marqué comme lu, déplacé, filtré ou supprimé, et aucun réglage de votre boîte
        n'est modifié.
      </p>
    `,
  },
  simulation: {
    titre: "Le mode simulation, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Le mode simulation est un <strong>essai à blanc</strong>. Vous cochez la case, vous
        lancez le tri comme d'habitude, et le logiciel vous raconte exactement ce qu'il
        aurait fait — sans rien changer sur votre ordinateur.
      </p>

      <h3>Ce qui se passe pendant la simulation</h3>
      <ul>
        <li>chaque facture déposée est lue et vérifiée comme lors d'un vrai tri ;</li>
        <li>le journal indique « serait rangée », « serait ignorée », « serait placée dans
        À vérifier » ;</li>
        <li>les compteurs du haut montrent combien de factures auraient été ajoutées.</li>
      </ul>

      <h3>Ce qui n'est pas touché</h3>
      <p>
        <strong>Aucune facture n'entre dans vos tableaux</strong> et aucun PDF n'est déplacé :
        vos fichiers restent dans le dossier d'arrivée, exactement là où vous les avez
        déposés. Les deux classeurs Excel, le dossier de votre comptable et les sauvegardes
        restent tels quels.</p>
      <p>
        La simulation <strong>ne va pas non plus chercher</strong> de factures dans Gmail ou
        Outlook, et ne décompresse pas les archives ZIP : pour ne rien modifier, elle étudie
        seulement ce qui est déjà posé dans le cadre de l'étape 2.
      </p>

      <h3>À quoi cela sert</h3>
      <ul>
        <li>essayer le logiciel sans risque, quand on ne le connaît pas encore ;</li>
        <li>voir si un fichier serait mis dans « À vérifier » avant de lancer le vrai tri ;</li>
        <li>vérifier qu'une facture serait bien reconnue comme un doublon.</li>
      </ul>

      <h3>Pour revenir au fonctionnement normal</h3>
      <p>
        Décochez la case « Mode simulation », puis relancez le tri : cette fois, tout est
        réellement rangé et ajouté. Rien ne reste mémorisé du passage en simulation :
        les factures déposées sont toujours là, prêtes à être traitées.
      </p>

      <h3>Est-ce que cela consomme quelque chose ?</h3>
      <p>
        La lecture utilise le même service que d'habitude pour les factures scannées. Une
        facture déjà électronique ne coûte rien, et un essai à blanc ne modifie jamais vos
        données.
      </p>
      <p class="astuce-aide">
        En cas de doute sur ce que ferait le logiciel : cochez la case, lancez la simulation,
        puis regardez le journal du tri. Vous pourrez ensuite décocher et lancer le vrai tri.
      </p>
    `,
  },
  sauvegarde: {
    titre: "Vos sauvegardes, expliquées simplement",
    contenu: `
      <p class="intro-aide">
        Une sauvegarde est une copie de vos données, rangée à part. Si un jour l'ordinateur
        tombe en panne, ou si un fichier est abîmé par erreur, cette copie permet de tout
        retrouver. Le logiciel la fait <strong>tout seul, une fois par semaine</strong>,
        sans attendre une ouverture ou un tri : vous n'avez rien à faire.
      </p>

      <h3>Ce que contient une sauvegarde</h3>
      <ul>
        <li>la liste de toutes vos factures enregistrées (le fichier le plus important) ;</li>
        <li>vos deux tableaux : « Suivi général » et « Calcul de la TVA » ;</li>
        <li>les écritures préparées pour votre comptable.</li>
      </ul>
      <p>
        Les factures PDF ne sont pas recopiées : elles restent rangées dans le dossier
        « archives_fournisseurs ». Les recopier chaque semaine ferait grossir le disque pour rien.
      </p>

      <h3>Où sont-elles ?</h3>
      <p>
        Dans un dossier <strong>sauvegardes</strong>, à côté du logiciel. Chaque sauvegarde
        porte sa date, par exemple <strong>2026-12-09</strong>. Les huit dernières sont gardées,
        les plus anciennes sont supprimées automatiquement pour ne pas encombrer.
      </p>

      <h3>Copier sur un disque externe</h3>
      <p>
        Choisissez un dossier sur un <strong>disque externe</strong> ou dans un dossier
        synchronisé : chaque nouvelle sauvegarde y est copiée automatiquement dans le
        sous-dossier <strong>sauvegardes_factures</strong>. La copie se fait en
        arrière-plan ; un message s'affiche quand elle est terminée (ou si elle échoue).
        La fermeture attend la fin d'une copie en attente. Les huit dernières copies
        sont gardées. Le disque reçoit aussi les PDF ; prévoyez
        la place nécessaire. La clé de déchiffrement n'est jamais copiée : gardez-en une
        copie dans un autre endroit.
      </p>

      <h3>La clé de déchiffrement</h3>
      <p>
        Sans cette clé, les sauvegardes chiffrées ne peuvent pas être lues. Elle reste
        dans <strong>config/cle_sauvegarde.bin</strong>, hors des sauvegardes. Le bouton
        « Enregistrer une copie de la clé » écrit un fichier
        <strong>cle_sauvegarde-AAAA-MM-JJ.bin</strong> dans le dossier que vous choisissez.
        Gardez ce fichier secret, dans un autre endroit que les sauvegardes. Une copie de
        même date n'est jamais remplacée par une clé différente. Pour restaurer,
        remettez-le dans <strong>config/cle_sauvegarde.bin</strong>.
      </p>

      <h3>Le bouton « Sauvegarder maintenant »</h3>
      <p>
        Il crée une copie tout de suite, sans attendre la semaine. Utilisez-le avant de
        bricoler quelque chose, ou si cela vous rassure : il n'écrase rien d'autre.
      </p>

      <h3>Ce que je vous conseille en plus</h3>
      <p>
        Vérifiez de temps en temps que le disque de copie est branché et que la date de la
        copie est à jour. S'il est débranché, la sauvegarde locale reste valable et le
        logiciel vous prévient que la copie externe a échoué.
      </p>

      <h3>Comment s'en servir en cas de problème</h3>
      <p>
        Chaque sauvegarde contient un fichier <strong>LISEZ-MOI.txt</strong> qui explique, pas à
        pas, quels fichiers remettre et à quel endroit. En cas de doute, appelez la personne
        qui entretient votre informatique : elle comprendra tout de suite.
      </p>

      <h3>Et mes mots de passe ?</h3>
      <p>
        Ils ne sont <strong>pas</strong> dans les sauvegardes. Une copie volée ne donne donc accès
        ni à votre messagerie, ni à votre compte Google.
      </p>
    `,
  },
  tri_auto: {
    titre: "Le tri automatique, expliqué simplement",
    contenu: `
      <p class="intro-aide">
        Le tri automatique fait le travail tout seul, sans que vous ouvriez cette fenêtre.
        Vous choisissez une heure, par exemple <strong>18:00</strong>, et chaque jour à cette
        heure-là votre ordinateur :
      </p>
      <ul>
        <li>va chercher les nouvelles factures dans les boîtes que vous avez laissées actives ;</li>
        <li>les range dans votre dossier de rangement, classées par fournisseur ;</li>
        <li>met à jour les deux tableaux Excel et le dossier de votre comptable ;</li>
        <li>affiche une petite notification avec le résultat.</li>
      </ul>

      <h3>Comment l'activer</h3>
      <p>
        Cliquez sur le curseur à côté de « Tri automatique tous les jours ». Il devient vert.
        Choisissez l'heure avec les deux listes, puis fermez la fenêtre : c'est tout.
        Vous pouvez changer l'heure à tout moment ; le nouveau réglage est pris en compte
        immédiatement.
      </p>

      <h3>Et si mon ordinateur est éteint à cette heure-là ?</h3>
      <p>
        Rien n'est perdu : le tri se fait dès que vous rallumez l'ordinateur. Si l'ordinateur
        est en veille, il se réveille pour faire le tri, puis se rendort.
      </p>

      <h3>Où voir ce qui s'est passé ?</h3>
      <p>
        Sous le curseur, la ligne « Dernier tri automatique » indique la date, l'heure et le
        nombre de factures rangées. Tous les détails restent aussi dans le dossier
        <strong>logs</strong> (fichier <strong>tri_auto.log</strong>).
      </p>

      <h3>Comment l'arrêter</h3>
      <p>
        Cliquez de nouveau sur le curseur : il redevient gris et le tri ne se fera plus que
        lorsque vous cliquerez sur « Lancer le tri maintenant ». Le tri automatique ne
        supprime rien et ne marque aucun e-mail comme lu, exactement comme le tri à la main.
      </p>

      <h3>Si quelque chose ne marche pas</h3>
      <ul>
        <li><strong>Le curseur refuse de passer au vert :</strong> patientez une seconde et recliquez. Si cela dure, ouvrez le dossier du logiciel et relancez l'application.</li>
        <li><strong>Une facture à vérifier apparaît :</strong> c'est normal, elle attend votre coup d'œil dans le dossier « À vérifier ». Le reste a bien été rangé.</li>
        <li><strong>Rien ne s'est passé à l'heure prévue :</strong> l'ordinateur était peut-être éteint. Il fera le tri au rallumage.</li>
      </ul>
      <p class="astuce-aide">
        Ce réglage est propre à cet ordinateur. Si vous changez d'ordinateur, il faudra le réactiver.
      </p>
    `,
  },
  gemini: {
    titre: "Obtenir la clé gratuite de Google",
    contenu: `
      <p class="intro-aide">
        La « clé d'accès », c'est un très long mot de passe que Google fabrique pour vous.
        Il sert uniquement à ce que ce logiciel puisse lire vos factures.
        <strong>C'est gratuit et il n'y a rien à installer.</strong>
      </p>
      <p class="intro-aide">Prenez votre temps : faites les étapes dans l'ordre, l'une après l'autre.</p>

      <h3>1. Ouvrir la page de Google</h3>
      <p>Cliquez sur ce bouton. Une page de Google va s'ouvrir dans votre navigateur.</p>
      <p><a class="lien-externe bouton-aide" href="https://aistudio.google.com/apikey">Ouvrir la page des clés Google</a></p>

      <h3>2. Dire qui vous êtes</h3>
      <p>
        La page peut vous demander de choisir un compte Google : cliquez sur votre adresse Gmail,
        puis tapez votre mot de passe habituel.
      </p>
      <p>
        Vous n'avez pas de compte Google ? Cliquez ici pour en créer un, c'est gratuit :
        <a class="lien-externe" href="https://accounts.google.com/signup">créer un compte Google</a>.
      </p>

      <h3>3. Demander la clé</h3>
      <p>
        Cherchez sur la page un bouton bleu où il est écrit « Créer une clé API » ou « Create API key ».
        Cliquez dessus.
      </p>
      <p>
        Parfois Google affiche un texte de conditions d'utilisation : cliquez alors sur
        « J'accepte » ou « I agree ».
      </p>

      <h3>4. Copier la clé</h3>
      <p>
        Une longue suite de lettres et de chiffres apparaît (elle commence souvent par « AIza »).
        À côté, cliquez sur « Copier » ou « Copy ».
      </p>
      <p class="astuce-aide">
        Pas de bouton « Copier » ? Sélectionnez toute la ligne à la souris, puis appuyez sur
        <strong>Ctrl + C</strong> (sur Mac : <strong>cmd + C</strong>).
      </p>

      <h3>5. La coller ici</h3>
      <p>
        Revenez dans la fenêtre du logiciel, cliquez dans le champ « Clé d'accès », collez avec
        <strong>Ctrl + V</strong> (sur Mac : <strong>cmd + V</strong>), puis cliquez sur « Enregistrer ».
      </p>

      <h3>Si quelque chose ne marche pas</h3>
      <ul>
        <li><strong>Le champ reste vide :</strong> la copie n'a pas marché. Recommencez l'étape 4.</li>
        <li><strong>La clé est refusée :</strong> elle est incomplète ou a été supprimée. Retournez sur la page Google et copiez-la de nouveau.</li>
        <li><strong>« Quota dépassé » :</strong> gratuitement, Google limite le nombre de factures par jour. Attendez le lendemain, tout remarchera.</li>
        <li><strong>Vous avez perdu la clé :</strong> ce n'est pas grave. Retournez sur la page Google, la clé est là, il suffit de la recopier.</li>
      </ul>
      <p class="astuce-aide">
        Cette clé est un secret, comme un mot de passe : ne la donnez à personne et ne l'envoyez jamais par e-mail.
      </p>
    `,
  },
  gmail: {
    titre: "Connecter ma boîte Gmail ou Orange",
    contenu: `
      <p class="intro-aide">
        Le logiciel peut lire une boîte <strong>Gmail</strong> ou une boîte <strong>Mail Orange</strong>
        (orange.fr ou wanadoo.fr). Dans les deux cas, il a besoin de deux choses : votre adresse,
        et un <strong>mot de passe spécial messagerie</strong> — jamais votre mot de passe habituel.
      </p>

      <h3>Si votre adresse est Orange (orange.fr ou wanadoo.fr)</h3>
      <ol>
        <li>
          Dans votre boîte Mail Orange sur le web, cliquez sur la <strong>roue crantée</strong>,
          puis « tous les paramètres », puis <strong>Sécurité &gt; Protocoles POP ou IMAP</strong> :
          vérifiez que ces accès sont <strong>activés</strong> (ils sont désactivés par défaut
          sur les boîtes récentes).
        </li>
        <li>
          Dans votre
          <a class="lien-externe" href="https://espace-client.orange.fr/compte/securite">Espace client Orange</a>,
          rubrique « Connexion et sécurité », <strong>générez un mot de passe</strong> pour les
          logiciels de messagerie. Orange l'affiche une seule fois : copiez-le tout de suite.
        </li>
        <li>
          Revenez ici : tapez votre adresse <strong>@orange.fr</strong>, collez ce mot de passe,
          puis cliquez sur « Connecter ma boîte ». Rien d'autre à régler : le logiciel connaît
          déjà le serveur d'Orange.
        </li>
      </ol>
      <p class="astuce-aide">
        Si Orange refuse la connexion, c'est presque toujours l'un de ces deux points : le mot de
        passe dédié n'a pas encore été créé, ou les accès IMAP sont encore désactivés dans les
        paramètres de la boîte.
      </p>

      <h3>Si votre adresse est Gmail</h3>
      <p class="intro-aide">
        Un mot de passe d'application, c'est une suite de 16 lettres que Google fabrique
        exprès pour ce logiciel. Elle ne donne accès qu'à vos e-mails : elle ne permet pas
        de changer votre mot de passe, ni de payer quoi que ce soit.
        <strong>C'est gratuit, et il n'y a rien à installer.</strong>
      </p>
      <p class="intro-aide">
        Important : n'utilisez jamais votre mot de passe Gmail habituel dans ce champ.
        Google le refuse, et c'est normal.
      </p>

      <h3>1. Ouvrir la page de Google</h3>
      <p>Cliquez sur ce bouton. Une page de Google va s'ouvrir dans votre navigateur.</p>
      <p><a class="lien-externe bouton-aide" href="https://myaccount.google.com/apppasswords">Ouvrir la page des mots de passe d'application</a></p>

      <h3>2. Se connecter</h3>
      <p>
        Tapez votre adresse Gmail, puis votre mot de passe habituel, comme d'habitude.
        Si Google vous demande de confirmer sur votre téléphone, acceptez : c'est normal.
      </p>

      <h3>3. Si Google demande d'abord la double vérification</h3>
      <p>
        Il arrive que Google réponde « la validation en deux étapes n'est pas activée ».
        Dans ce cas, ouvrez d'abord cette page et suivez ce que Google indique :
        <a class="lien-externe" href="https://myaccount.google.com/security">ma sécurité Google</a>.
        Comptez cinq minutes. Revenez ensuite à l'étape 1.
      </p>

      <h3>4. Créer le mot de passe d'application</h3>
      <p>
        Sur la page, un cadre vous demande un nom. Tapez <strong>Tri Factures</strong>
        (c'est juste pour vous y retrouver), puis cliquez sur « Créer ».
      </p>

      <h3>5. Copier les 16 lettres</h3>
      <p>
        Google affiche alors un mot de passe en quatre groupes de quatre lettres
        (par exemple <strong>abcd efgh ijkl mnop</strong>). Cliquez sur « Copier ».
      </p>
      <p class="astuce-aide">
        Pas de bouton « Copier » ? Sélectionnez les 16 lettres à la souris, puis appuyez sur
        <strong>Ctrl + C</strong> (sur Mac : <strong>cmd + C</strong>).
      </p>

      <h3>6. Le coller dans le logiciel</h3>
      <p>
        Revenez ici : tapez votre adresse Gmail, cliquez dans le champ « Mot de passe
        d'application », collez avec <strong>Ctrl + V</strong> (sur Mac : <strong>cmd + V</strong>),
        puis cliquez sur « Connecter ».
      </p>
      <p class="astuce-aide">
        Si votre adresse est déjà enregistrée, laissez le champ du mot de passe vide :
        la boîte restera connectée.
      </p>

      <h3>Et mes e-mails, ils sont modifiés ?</h3>
      <p>
        Non. Le logiciel ouvre votre boîte, copie les factures jointes, et referme.
        Il ne met rien à la corbeille et n'efface rien.
      </p>
      <p>
        Si une facture est écrite directement dans le message, sans pièce jointe
        (comme les reçus Apple, Spotify ou certains abonnements), le logiciel en fait
        une copie PDF lisible et la traite comme les autres factures.
      </p>

      <h3>Si quelque chose ne marche pas</h3>
      <ul>
        <li><strong>« Gmail a refusé la connexion » :</strong> c'est presque toujours le mot de passe d'application qui est incomplet. Recommencez les étapes 4 et 5.</li>
        <li><strong>« Orange a refusé la connexion » :</strong> le mot de passe dédié n'est pas encore créé, ou les accès IMAP sont désactivés dans les paramètres de Mail Orange.</li>
        <li><strong>« Cette adresse n'est pas encore reconnue » :</strong> seules les adresses Gmail, orange.fr et wanadoo.fr sont lues. Pour les autres, déposez vos PDF dans le logiciel.</li>
        <li><strong>Vous avez tapé votre mot de passe Gmail habituel :</strong> ça ne peut pas marcher. Il faut celui de l'étape 5.</li>
        <li><strong>« Pas de connexion à Internet » :</strong> vérifiez votre wifi, puis réessayez.</li>
        <li><strong>Le curseur est sur « En pause » :</strong> la boîte reste connectée mais n'est plus lue. Cliquez sur le curseur pour la réactiver.</li>
        <li><strong>Vous voulez tout oublier :</strong> cliquez sur « Déconnecter ma boîte ». Le mot de passe enregistré est effacé.</li>
      </ul>
      <p class="astuce-aide">
        Ce mot de passe est un secret, comme votre mot de passe habituel : ne le donnez à personne.
      </p>
    `,
  },
  outlook: {
    titre: "Obtenir le code Outlook",
    contenu: `
      <p class="intro-aide">
        Le « code Outlook » permet au logiciel de lire les factures reçues sur votre boîte mail Outlook.
        Il ne donne accès ni à vos mots de passe, ni au droit d'écrire ou de supprimer des e-mails.
      </p>

      <h3>Cas n°1 — Quelqu'un vous a déjà donné un code</h3>
      <p>
        C'est le cas le plus fréquent. Le code ressemble à ceci :
        <strong>12345678-1234-1234-1234-123456789012</strong>.<br />
        Collez-le dans le champ, cliquez sur « Enregistrer », puis sur « Connecter ma boîte ».
        Vous pouvez passer le reste de cette page.
      </p>

      <h3>Cas n°2 — Vous devez le créer vous-même</h3>
      <p class="astuce-aide">
        Comptez dix minutes. C'est gratuit, et une seule fois pour toute l'entreprise.
      </p>

      <h3>1. Ouvrir la page de Microsoft</h3>
      <p>Cliquez sur ce bouton. Une page de Microsoft va s'ouvrir.</p>
      <p><a class="lien-externe bouton-aide" href="https://portal.azure.com">Ouvrir la page Microsoft</a></p>

      <h3>2. Se connecter</h3>
      <p>
        Tapez l'adresse e-mail Microsoft de l'entreprise et son mot de passe habituel.
        Pas encore de compte Microsoft ? Créez-en un ici :
        <a class="lien-externe" href="https://signup.live.com">créer un compte Microsoft</a>.
      </p>

      <h3>3. Regarder en haut de la page</h3>
      <p>
        Il y a une barre de recherche en haut. Tapez dedans : <strong>Entra</strong>,
        puis cliquez sur le résultat « Microsoft Entra ID ».
      </p>

      <h3>4. Créer une nouvelle inscription</h3>
      <p>
        Dans le menu de gauche, cliquez sur « Inscriptions d'applications ».
        Puis, en haut, sur « Nouvelle inscription ».
      </p>

      <h3>5. Remplir deux cases</h3>
      <p>
        — « Nom » : tapez <strong>Tri Factures</strong> (peu importe, c'est pour vous y retrouver).<br />
        — « Types de comptes pris en charge » : choisissez
        « Comptes de tout annuaire organisationnel et comptes personnels Microsoft ».
      </p>
      <p>Puis cliquez sur le bouton « Inscrire » (ou « Register »), en bas.</p>

      <h3>6. Copier le code</h3>
      <p>
        Une page s'ouvre. Cherchez la ligne « ID d'application (client) » : c'est une longue suite
        de lettres, de chiffres et de tirets. Cliquez sur la petite icône à côté pour la copier.
        <strong>C'est ce code-là qu'il faut coller dans le logiciel.</strong>
      </p>

      <h3>7. Autoriser le mode « code »</h3>
      <p>
        Toujours sur cette page : menu de gauche → « Authentification ».
        Descendez jusqu'à « Paramètres avancés », trouvez la ligne
        « Autoriser les flux de client public » et passez-la à <strong>Oui</strong>.
        Cliquez ensuite sur « Enregistrer » en haut de la page.
      </p>

      <h3>8. Donner le droit de lire les factures</h3>
      <p>
        Menu de gauche → « Autorisations d'API » → bouton « Ajouter une autorisation » →
        « Microsoft Graph » → « Autorisations déléguées » → cherchez <strong>Mail.Read</strong>,
        cochez-la, puis cliquez sur « Ajouter des autorisations ».
      </p>

      <h3>9. Coller le code dans le logiciel</h3>
      <p>
        Revenez dans cette fenêtre, collez le code dans le champ, cliquez sur « Enregistrer »,
        puis sur « Connecter ma boîte ».
      </p>

      <h3>10. Dire oui à Microsoft</h3>
      <p>
        Une page Microsoft s'ouvre dans votre navigateur. Elle affiche une case où taper un code court :
        recopiez celui qui s'affiche en grand dans cette fenêtre, puis cliquez sur « Suivant ».
        Choisissez votre compte, puis cliquez sur « Accepter ».
      </p>
      <p>
        Page introuvable ? Ouvrez-la en cliquant ici :
        <a class="lien-externe" href="https://microsoft.com/devicelogin">page Microsoft pour taper le code</a>.
      </p>

      <h3>Ce que le logiciel ne fait pas</h3>
      <p>
        Il ne marque aucun e-mail comme lu, ne déplace rien, ne supprime rien et ne répond à personne.
        Il se contente de <strong>copier les factures</strong> dans votre dossier de travail.
      </p>

      <h3>Si quelque chose ne marche pas</h3>
      <ul>
        <li><strong>Le code est refusé :</strong> il est incomplet. Copiez-le de nouveau à l'étape 6.</li>
        <li><strong>« Microsoft a refusé l'accès » :</strong> l'étape 8 (Mail.Read) n'a pas été faite.</li>
        <li><strong>« La demande de code n'a pas abouti » :</strong> à l'étape 7, « flux de client public » n'est pas à Oui.</li>
        <li><strong>La connexion a expiré :</strong> votre mot de passe Outlook a changé. Cliquez sur « Déconnecter », puis recommencez à l'étape 9.</li>
      </ul>
      <p class="astuce-aide">
        Le détail complet de cette procédure est aussi dans le fichier <strong>docs/outlook.md</strong> du dossier du logiciel.
      </p>
    `,
  },
  outlook_dossiers: {
    titre: "Choisir les dossiers où arrivent vos factures",
    contenu: `
      <p class="intro-aide">
        Votre courrier Outlook est rangé dans des dossiers, comme les tiroirs d'un meuble.
        Au départ, le logiciel ne regarde que la <strong>Boîte de réception</strong>,
        là où arrive tout le courrier.
      </p>
      <p class="intro-aide">
        Vous pouvez aussi lui indiquer d'autres tiroirs : par exemple un dossier
        <strong>Fournisseurs</strong> où vous rangez les factures à la main.
        Il lira ceux-là, et seulement ceux-là.
      </p>

      <h3>1. Ouvrir la liste</h3>
      <p>
        Cliquez sur « Choisir les dossiers ». Le logiciel va chercher la liste de vos dossiers
        dans votre courrier : comptez quelques secondes.
      </p>

      <h3>2. Cocher</h3>
      <p>
        Cochez chaque dossier à surveiller. Quand un dossier contient des sous-dossiers,
        ils apparaissent avec leur chemin complet, par exemple
        <strong>Fournisseurs / Motos</strong>.
      </p>

      <h3>3. Enregistrer</h3>
      <p>
        Cliquez sur « Enregistrer ». La ligne au-dessus de la liste rappelle
        ensuite les dossiers choisis. Le prochain tri lira uniquement ceux-là.
      </p>

      <h3>Et mes e-mails, ils sont modifiés ?</h3>
      <p>
        Non. Le logiciel ouvre le dossier, copie les factures jointes, et referme.
        Il ne marque rien comme lu, ne déplace rien et ne supprime rien.
        Seuls les e-mails pas encore lus sont examinés, exactement comme pour Gmail.
      </p>

      <h3>Si quelque chose ne marche pas</h3>
      <ul>
        <li><strong>La liste reste vide :</strong> vérifiez votre connexion Internet, puis recliquez sur « Choisir les dossiers ».</li>
        <li><strong>Un dossier n'apparaît pas :</strong> la liste ne montre que les dossiers de votre courrier. Un dossier créé à l'instant peut demander un moment avant d'apparaître.</li>
        <li><strong>Vous ne trouvez plus vos factures :</strong> rouvrez la liste, cochez « Boîte de réception », puis enregistrez.</li>
      </ul>
      <p class="astuce-aide">
        Pour tout remettre comme au départ, décochez tout sauf « Boîte de réception », puis enregistrez.
      </p>
    `,
  },
};

function afficherAide(cle) {
  const aide = AIDES[cle];
  if (!aide) return;
  document.getElementById("titre-aide").textContent = aide.titre;
  document.getElementById("corps-aide").innerHTML = aide.contenu;
  const voile = ouvrirCouche("voile-aide");
  if (!voile) return;
  const modale = voile.querySelector(".modale-aide");
  if (modale) {
    // Le clavier entre dans l'explication, sans faire sauter le défilement.
    modale.setAttribute("tabindex", "-1");
    modale.focus({ preventScroll: true });
    modale.scrollTop = 0;
  }
}

function fermerAide() {
  fermerCouche("voile-aide");
}

/* ------------------------------------------------------------------- départ */
window.addEventListener("pywebviewready", () => {
  brancherBoutons();
  initialiser();
});
