/* Version SANS inscription Microsoft : tout est gardé sur le téléphone.
   - L'Excel (et le fichier de prospection) sont importés depuis l'app OneDrive / Fichiers, puis gardés ici (IndexedDB).
   - Les commandes et réglages de l'appli sont gardés sur ce téléphone (localStorage).
   - « Envoyer au PC » crée un fichier à enregistrer dans OneDrive > YOUSDAM-appli : l'agent du PC l'écrit dans l'Excel. */
"use strict";

const BASE = (() => {
  let p = null;
  const ouvrir = () => p || (p = new Promise((ok, ko) => {
    const r = indexedDB.open("yousdam", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("fichiers");
    r.onsuccess = () => ok(r.result); r.onerror = () => ko(r.error);
  }));
  const op = (mode, fn) => ouvrir().then(db => new Promise((ok, ko) => { const t = db.transaction("fichiers", mode); const q = fn(t.objectStore("fichiers")); t.oncomplete = () => ok(q && q.result); t.onerror = () => ko(t.error); }));
  return {lire: k => op("readonly", s => s.get(k)), ecrire: (k, v) => op("readwrite", s => s.put(v, k)), effacer: k => op("readwrite", s => s.delete(k))};
})();

class StockLocal {
  async init() {}
  connecte() { return true; }
  compte() { return "Sur ce téléphone"; }
  prenom() { return localStorage.getItem("prenom") || ""; }
  connexion() {} deconnexion() {}
  cleDe(chemin) { return chemin === CHEMINS.excel ? "excel" : chemin === F_PROSP ? "prosp" : null; }
  async infos(chemin) {
    if (chemin === F_APPLI) return {etag: localStorage.getItem("appli_v") || "0"};
    if (chemin === F_FAIT) return {etag: "0"};
    const k = this.cleDe(chemin); if (!k) return null;
    const m = await BASE.lire(k + "_meta"); return m ? {etag: m.importe, modifie: m.importe, nom: m.nom} : null;
  }
  async binaire(chemin) { const k = this.cleDe(chemin); return k ? (await BASE.lire(k)) || null : null; }
  async json(chemin) {
    if (chemin === F_APPLI) return {data: JSON.parse(localStorage.getItem("appli") || "null"), etag: localStorage.getItem("appli_v") || "0"};
    return {data: {faits: {}, erreurs: {}}, etag: "0"};
  }
  async ecrireJSON(chemin, data) {
    if (chemin !== F_APPLI) return "0";
    localStorage.setItem("appli", JSON.stringify(data)); const v = String(Date.now()); localStorage.setItem("appli_v", v); return v;
  }
  async urlPhoto(nom) {
    const b = await BASE.lire("photo:" + nom.toLowerCase());
    if (!b) throw new Error(`Photo « ${nom} » pas encore importée. Réglages > Photos des règlements > Importer.`);
    return URL.createObjectURL(b);
  }
  async importerPhotos(fichiers) {          // photos choisies dans OneDrive > REGLEMENTS (plusieurs d'un coup)
    let n = 0;
    for (const f of fichiers) { await BASE.ecrire("photo:" + f.name.toLowerCase(), f); n++; }
    const l = new Set(JSON.parse(localStorage.getItem("photos") || "[]")); [...fichiers].forEach(f => l.add(f.name.toLowerCase()));
    localStorage.setItem("photos", JSON.stringify([...l]));
    return n;
  }
  /* « donnees-yousdam.json », préparé par l'agent du PC : l'Excel + les photos de ses liens hypertexte + la prospection */
  async importerDonnees(fichier) {
    const d = JSON.parse(await fichier.text());
    if (!d || d.type !== "yousdam-donnees" || !d.excel) throw new Error("Ce n'est pas le fichier « donnees-yousdam.json » de l'appli.");
    const versBuf = b64 => Uint8Array.from(atob(b64), c => c.charCodeAt(0)).buffer;
    const xl = versBuf(d.excel); lireClasseur(xl);
    await BASE.ecrire("excel", xl);
    await BASE.ecrire("excel_meta", {nom: d.excel_nom || "Excel", importe: d.cree || new Date().toISOString()});
    if (d.prospection) { const p = versBuf(d.prospection); await BASE.ecrire("prosp", p); await BASE.ecrire("prosp_meta", {nom: "Prospection", importe: d.cree}); }
    localStorage.setItem("couleurs", JSON.stringify(d.couleurs || {}));
    if (d.sync && d.sync.cle) localStorage.setItem("sync_cle", d.sync.cle);   // clé pour déchiffrer la copie partagée
    if (d.sync && d.sync.lien) localStorage.setItem("sync_lien", d.sync.lien); // lien OneDrive de la copie chiffrée
    if (d.sync && d.sync.pc && d.sync.pc.ip) { localStorage.setItem("pc_ip", d.sync.pc.ip); localStorage.setItem("pc_port", String(d.sync.pc.port || 8792)); }
    localStorage.setItem("sync_date", d.cree || "");   // couleurs des clients dans l'Excel (aperçu)
    const noms = [];
    for (const [nom, ph] of Object.entries(d.photos || {})) { await BASE.ecrire("photo:" + nom, new Blob([versBuf(ph.b64)], {type: ph.type})); noms.push(nom); }
    const l = new Set(JSON.parse(localStorage.getItem("photos") || "[]")); noms.forEach(n => l.add(n));
    localStorage.setItem("photos", JSON.stringify([...l]));
    return {photos: noms.length};
  }
  aPhoto(nom) { return JSON.parse(localStorage.getItem("photos") || "[]").includes(String(nom).toLowerCase()); }
  async importer(type, fichier) {
    if (/\.json$/i.test(fichier.name)) return this.importerDonnees(fichier);
    const buf = await fichier.arrayBuffer();
    if (type === "excel") lireClasseur(buf);            // vérifie que c'est bien le bon fichier avant de le garder
    else lireProspects(buf);
    await BASE.ecrire(type, buf);
    await BASE.ecrire(type + "_meta", {nom: fichier.name, importe: new Date().toISOString()});
  }
}

/* synchronisation automatique : lien de partage OneDrive vers « synchro-yousdam.chiffre »
   (AES-GCM 256, la clé vient du fichier lisible importé une fois ; le lien seul ne permet pas de lire les données) */
const b64url = s => btoa(unescape(encodeURIComponent(s))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
const NATIF = typeof YousdamNatif !== "undefined" ? YousdamNatif : null;
async function synchroniserOneDrive() {
  let rep;
  try { rep = await fetch(NATIF.urlDonnees() + "?t=" + Date.now(), {cache: "no-store"}); }
  catch (e) { throw new Error("Impossible de lire le fichier dans OneDrive. Vérifie internet et réessaie."); }
  if (rep.status === 403) throw new Error("OneDrive a retiré l'autorisation. Réglages > Fichier OneDrive > Choisir.");
  if (!rep.ok) throw new Error("Choisis d'abord « donnees-yousdam » dans OneDrive (Réglages).");
  const texte = await rep.text();
  let d; try { d = JSON.parse(texte); } catch (e) { throw new Error("Le fichier choisi n'est pas « donnees-yousdam ». Rechoisis-le dans Réglages."); }
  if (d.type !== "yousdam-donnees") throw new Error("Le fichier choisi n'est pas « donnees-yousdam ». Rechoisis-le dans Réglages.");
  if (d.cree && d.cree === localStorage.getItem("sync_date")) return {nouveau: false, cree: d.cree};
  const avant = new Set(JSON.parse(localStorage.getItem("photos") || "[]"));
  await STOCK.importerDonnees(new File([texte], "donnees-yousdam.json"));
  localStorage.setItem("sync_vu", new Date().toISOString());
  return {nouveau: true, cree: d.cree, photos: JSON.parse(localStorage.getItem("photos") || "[]").filter(n => !avant.has(n)).length};
}
/* à la maison : le PC donne directement les dernières données par le Wi-Fi (demande signée avec la clé partagée) */
const pcDispo = () => !!(NATIF && NATIF.aPC && localStorage.getItem("pc_ip") && localStorage.getItem("sync_cle"));
async function adressePC(nom) {
  const t = String(Math.floor(Date.now() / 1000)), cle = localStorage.getItem("sync_cle");
  const k = await crypto.subtle.importKey("raw", Uint8Array.from(atob(cle), c => c.charCodeAt(0)), {name: "HMAC", hash: "SHA-256"}, false, ["sign"]);
  const s = [...new Uint8Array(await crypto.subtle.sign("HMAC", k, new TextEncoder().encode(`get|${nom}|${t}`)))].map(b => b.toString(16).padStart(2, "0")).join("");
  return `__natif/pc/${nom}?h=${encodeURIComponent(localStorage.getItem("pc_ip") + ":" + (localStorage.getItem("pc_port") || "8792"))}&t=${t}&s=${s}`;
}
async function synchroniserPC() {
  if (!pcDispo()) return null;
  let v;
  try { const r = await fetch(await adressePC("version"), {cache: "no-store"}); if (!r.ok) return null; v = (await r.json()).v; }
  catch (e) { return null; }                                   // pas sur le Wi-Fi du PC, ou PC éteint
  localStorage.setItem("sync_vu", new Date().toISOString());
  if (v && v === localStorage.getItem("pc_version")) return {nouveau: false, pc: true};
  let texte, d;
  try { const r = await fetch(await adressePC("donnees"), {cache: "no-store"}); if (!r.ok) return null; texte = await r.text(); d = JSON.parse(texte); }
  catch (e) { return null; }
  if (d.type !== "yousdam-donnees") return null;
  const avant = new Set(JSON.parse(localStorage.getItem("photos") || "[]"));
  await STOCK.importerDonnees(new File([texte], "donnees-yousdam.json"));
  localStorage.setItem("pc_version", v || "");
  return {nouveau: true, pc: true, cree: d.cree, photos: JSON.parse(localStorage.getItem("photos") || "[]").filter(n => !avant.has(n)).length};
}
async function synchroniser() {
  const p = await synchroniserPC(); if (p) return p;
  if (NATIF && NATIF.aOneDrive()) return synchroniserOneDrive();
  const lien = (localStorage.getItem("sync_lien") || "").trim(), cle = localStorage.getItem("sync_cle");
  if (!lien) throw new Error("Colle d'abord le lien de partage dans Réglages > Synchronisation.");
  if (!cle) throw new Error("Importe une fois « donnees-yousdam » pour donner la clé à ce téléphone.");
  let rep;
  try { rep = await fetch(`https://api.onedrive.com/v1.0/shares/u!${b64url(lien)}/root/content`, {cache: "no-store"}); }
  catch (e) { throw new Error("Pas de connexion à OneDrive. Vérifie internet et réessaie."); }
  if (!rep.ok) throw new Error(rep.status === 404 || rep.status === 403 ? "Le lien OneDrive ne marche plus. Recrée-le et colle-le dans Réglages." : "OneDrive ne répond pas (" + rep.status + ").");
  const b = new Uint8Array(await rep.arrayBuffer());
  if (String.fromCharCode(...b.slice(0, 4)) !== "YSD1") throw new Error("Ce lien ne pointe pas vers « synchro-yousdam.chiffre ».");
  const k = await crypto.subtle.importKey("raw", Uint8Array.from(atob(cle), c => c.charCodeAt(0)), "AES-GCM", false, ["decrypt"]);
  let clair;
  try { clair = await crypto.subtle.decrypt({name: "AES-GCM", iv: b.slice(4, 16), additionalData: b.slice(0, 4)}, k, b.slice(16)); }
  catch (e) { throw new Error("La clé ne correspond pas. Réimporte « donnees-yousdam » une fois."); }
  const texte = await new Response(new Blob([clair]).stream().pipeThrough(new DecompressionStream("gzip"))).text();
  const d = JSON.parse(texte);
  if (d.cree && d.cree === localStorage.getItem("sync_date")) return {nouveau: false, cree: d.cree};
  const avant = new Set(JSON.parse(localStorage.getItem("photos") || "[]"));
  await STOCK.importerDonnees(new File([texte], "donnees-yousdam.json"));
  const apres = JSON.parse(localStorage.getItem("photos") || "[]");
  localStorage.setItem("sync_vu", new Date().toISOString());
  return {nouveau: true, cree: d.cree, photos: apres.filter(n => !avant.has(n)).length};
}

/* l'appli locale n'a pas d'agent qui lui répond : une livraison envoyée au PC est considérée comme écrite
   dès qu'on la retrouve dans l'Excel réimporté (même client, palettes, client final ou chantier, ± 3 jours) */
async function relierEnvoisRetrouves() {
  const v0 = CACHE.classeur.ventes, cmds = CACHE.appli.commandes;
  const prises = new Set(cmds.map(c => c.excel_row).filter(Boolean));
  const liens = [];
  for (const c of cmds) {
    if (c.statut !== "livree" || !c.excel_demande || c.excel_row) continue;
    const L = c.livraison, m = dansExcel(v0, prises, c.client, L.palettes, L.client_final, L.chantier, L.date, 0, 0);   // le PC écrit la date exacte
    if (m) { liens.push([c.id, m.row]); prises.add(m.row); }
  }
  if (liens.length) await majAppli(d => liens.forEach(([id, row]) => { const c = d.commandes.find(x => x.id === id); if (c) { c.excel_row = row; delete c.excel_demande; } }));
  return liens.length;
}

/* fichier d'envoi vers le PC (à enregistrer dans OneDrive > YOUSDAM-appli) */
function fichierEnvoi() {
  const a_envoyer = CACHE.appli.commandes.filter(c => c.statut === "livree" && c.excel_demande && !c.excel_row && !c.excel_envoye);
  const mods = (CACHE.appli.modifs || []).filter(m => !m.fait && !m.refus && !m.envoye);   // lignes de PRINCIPAL à modifier (aperçu confirmé)
  if (!a_envoyer.length && !mods.length) return null;
  const d = new Date(), t = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, "0")}${String(d.getDate()).padStart(2, "0")}-${String(d.getHours()).padStart(2, "0")}${String(d.getMinutes()).padStart(2, "0")}${String(d.getSeconds()).padStart(2, "0")}`;
  const contenu = JSON.stringify({type: "yousdam-envoi", cree: d.toISOString(), commandes: a_envoyer, modifications: mods}, null, 1);
  return {ids: a_envoyer.map(c => c.id).concat(mods.map(m => m.id)), nb: a_envoyer.length + mods.length, fichier: new File([contenu], `envoi_${t}.json`, {type: "application/json"})};
}
