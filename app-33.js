/* © 2026 SAS BELM DEVELOPPEMENT. Tous droits réservés. Jeu 33 : écrans JOUEUR et TDC. Les règles communes sont dans le moteur (règle 41). */
(function () {
  'use strict';
  const L = AC.LIVRABLES, EX = window.JeuxLiveExport, SIG = AC.SIG, APER = AC.APERCU, ENV = AC.ENVELOPPE, SE = AC.SEANCE, TF = AC.TEST, BI = AC.BILAN;
  const el = id => document.getElementById(id), dire = (id, t) => { el(id).textContent = t; };
  const CFG = window.CONFIG_SEANCE || {}, JEU = '33', TITRE = 'Cybersécurité, PowerPoint MDS';
  const h = AC.hash(), sid = (h.sid || '').replace(/[^a-zA-Z0-9]/g, '');
  const JOUR = AC.QUESTIONS[sid] || { titre: '', pages: {}, qs: [] };
  const QS = new Map(JOUR.qs.map(q => [q.num, q]));
  const LET = 'ABCDEF', lettresBonnes = c => c.bs ? c.bs.join('') : c.b;          // plusieurs réponses : la clé est la liste des lettres (règle 26)
  const estMulti = q => !!(QS.get(q) && QS.get(q).multi);

  // Tour : elle ne s'ouvre qu'avec le code secret, porté par le lien du document enseignant (règles 35 et 42).
  // Le code est retiré de l'adresse affichée (projection) et gardé pour cet onglet seulement.
  const APERCU = APER.estApercu(location.hash);
  let codeTour = APERCU ? '' : (h.c || '');
  if (codeTour) { sessionStorage.setItem('c33', codeTour); history.replaceState(null, '', location.pathname + '#sid=' + sid + '&role=tdc'); }
  else if (h.role === 'tdc' && !APERCU) codeTour = sessionStorage.getItem('c33') || '';
  const TDC = !APERCU && (h.role === 'tdc' || !!codeTour);
  const PUB = ENV.clesPubliques(AC.CLES.pub);
  let PRIVE = null, CLE = null;                                            // clé privée et corrigés : seulement avec le code
  const relay = sid.length >= 6 ? new AC.Relay(undefined, sid) : null;
  const tF = f => 'ac' + sid + 'f' + f;                                    // un sujet de relais par fichier livré
  const ACK_MS = 30000, DEPART = Date.now();
  const maintenant = () => { const d = new Date(), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())} ${z(d.getHours())}:${z(d.getMinutes())}`; };
  const jourISO = () => maintenant().slice(0, 10);
  // Identifiant public d'un joueur : le vrai identifiant reste secret, il ne circule que chiffré.
  const publics = new Map();
  async function public_(pid) {
    if (!publics.has(pid)) publics.set(pid, crypto.subtle.digest('SHA-256', new TextEncoder().encode('33' + pid)).then(b => [...new Uint8Array(b)].slice(0, 6).map(x => x.toString(16).padStart(2, '0')).join('')));
    return publics.get(pid);
  }
  function telecharger(donnees, type, nom) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([donnees], { type })); a.download = nom; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  const cellules = (tr, t) => t.forEach(v => { const td = document.createElement('td'); if (v instanceof Node) td.appendChild(v); else td.textContent = v; tr.appendChild(td); });
  const bouton = (t, f, second) => { const b = document.createElement('button'); b.className = 'action' + (second ? ' second' : ''); b.textContent = t; b.onclick = f; return b; };

  // Livrables Word : un par séance, à déclarer ici quand leur modèle et leurs pages existent (étiquettes « exL1 » : consigne, « exL1:r » : remise).
  const LIVRABLES_TOUS = [
    { id: 'exL1', exercice: 1, titre: 'La carte de ce qu\'il faut protéger', consigne: 'Exercices 1 et 2, puis votre cinquième élément. Un document par personne, en-tête complet.', chapitre: 'Sécurité de l\'information et cybercriminalité', item: 'Acteurs de la cybersécurité', rappel: 'Quatre besoins : D disponibilité, I intégrité, C confidentialité, P preuve. Gravité : 1 gênant, 2 sérieux, 3 vital.', modeleUrl: 'modeles/33-livrable-1-carte-a-proteger.docx', nomFichier: '33-livrable-1-carte-a-proteger.docx' },
    { id: 'exL2', exercice: 2, titre: 'Les accès remis en ordre', consigne: 'Exercices 3 et 4, puis votre sixième accès. Un document par personne, en-tête complet. Aucun vrai mot de passe.', chapitre: 'Bonnes pratiques pour l\'authentification', item: 'Notion de cryptographie', rappel: 'Pour chaque accès : ce qui peut arriver, une mesure, un seul responsable, un délai (aujourd\'hui, cette semaine, ce mois-ci).', modeleUrl: 'modeles/33-livrable-2-acces-remis-en-ordre.docx', nomFichier: '33-livrable-2-acces-remis-en-ordre.docx' },
    { id: 'exL3', exercice: 3, titre: 'La revue du site', consigne: 'Exercices 5 et 6, puis votre relevé personnel. Un document par personne, en-tête complet. On regarde seulement ce qui est public.', chapitre: 'Les règles d\'or de la sécurité web', item: 'Navigation web et messagerie électronique', rappel: 'Trois verdicts : faiblesse, incident possible, rassurant. Garder la preuve avant de corriger. Six heures au plus.', modeleUrl: 'modeles/33-livrable-3-revue-du-site.docx', nomFichier: '33-livrable-3-revue-du-site.docx' },
  ];
  const LIVRABLES = L.declarer(LIVRABLES_TOUS.filter(l => Object.values(JOUR.pages).includes(l.id)));
  if (JOUR.doc) { el('doc-seance').hidden = false; el('lien-doc').href = JOUR.doc.url; el('lien-doc').setAttribute('download', JOUR.doc.nom); }
  // Règles 33 et 44 : le nom n'est projeté que dans les séances dont le PowerPoint l'annonce (JOUR.noms).
  dire('info-noms', JOUR.noms ? 'Votre nom et votre prénom voyagent chiffrés vers votre enseignant. Ils peuvent être projetés en classe, pour voir qui a répondu, jamais votre réponse. Le classement montre seulement votre pseudo et votre avatar.' : 'Votre nom et votre prénom sont chiffrés : seul votre enseignant les lit. Votre pseudo et votre avatar sont affichés dans le classement.');
  if (!LIVRABLES.size) ['zone-livrable-secours', 'onglet-fichiers', 'boutons-livrables'].forEach(i => { el(i).hidden = true; });

  // ================= Diapositive en cours (complément PowerPoint ou plan B) =================
  // g : « QJ1-5 » (énoncé), « QJ1-5:c » (correction), « ex1 » (livrable), vide sinon.
  let diapo = null, vue = null;                                            // vue : dernière page utile { g, n, q, c, ex }
  let gen = 0;                                                             // partie en cours, fixée par la tour (Nouvelle partie)
  function lire(g) {
    if (g === 'TEST' || g === 'TEST:c') return { test: true, c: g !== 'TEST' };
    const m = /^Q(.+?)(:c)?$/.exec(g || '');
    if (m && QS.has(m[1])) return { q: m[1], c: !!m[2] };
    const x = /^(.+?)(:r)?$/.exec(g || '');
    return x && LIVRABLES.has(x[1]) ? { ex: x[1], r: !!x[2] } : null;
  }
  function signalDiapo(o, meta) {
    if (!o || o.k !== 'S') return;
    const t = meta && meta.time ? meta.time * 1000 : Date.now();
    if (Date.now() - t > 3 * 3600e3 || t < gen - 300000 || (diapo && t < diapo.t - 2000)) return;   // page d'une séance passée, ou message en retard
    diapo = { n: +o.n || 0, g: o.g || '', t };
    const v = lire(diapo.g);
    if (v && !v.test) vue = Object.assign({ n: diapo.n, t }, v);
    if (TDC) tourDiapo(v); else afficher();
  }

  // ================= Stockage de la tour (IndexedDB) : tout est écrit AVANT d'être confirmé =================
  let db = null;
  const ouvrirBase = () => new Promise((ok, ko) => {
    const r = indexedDB.open('livrables-33-' + sid, 1);
    r.onupgradeneeded = () => r.result.createObjectStore('enregistrements', { keyPath: 'cle' });
    r.onsuccess = () => { db = r.result; ok(); }; r.onerror = () => ko(r.error);
  });
  const ecrire = f => new Promise((ok, ko) => {
    const tx = db.transaction('enregistrements', 'readwrite'); f(tx.objectStore('enregistrements'));
    tx.oncomplete = () => ok(); tx.onerror = tx.onabort = () => ko(tx.error);
  });
  const enregistrer = rec => ecrire(s => s.put(rec));
  const tout = () => new Promise((ok, ko) => { const r = db.transaction('enregistrements').objectStore('enregistrements').getAll(); r.onsuccess = () => ok(r.result); r.onerror = () => ko(r.error); });

  // =====================================================================================
  //                                       JOUEUR
  // =====================================================================================
  const CLE_J = 'j33' + sid;
  let moi = { pid: AC.rid(14), gen: 0, nom: '', prenom: '', pseudo: '', av: '', inscrit: false, confirme: false, rep: {}, envoyes: [], test: null };
  if (!APERCU && !TDC) { try { moi = Object.assign(moi, JSON.parse(sessionStorage.getItem(CLE_J) || '{}')); } catch (e) { /* identité à ressaisir */ } gen = moi.gen; }
  const garder = () => { if (!APERCU && !TDC) sessionStorage.setItem(CLE_J, JSON.stringify(moi)); };
  let etatTour = null, scores = null, scoresTest = null, monPublic = '';
  // Tout ce que le joueur envoie à la tour est scellé : illisible sur le relais.
  const versTour = async o => relay ? relay.post(relay.tP, { k: 'x', e: await ENV.sceller(await PUB, Object.assign({ sid, gen: moi.gen, pid: moi.pid, env: Date.now() }, o)) }) : false;

  // ---- inscription ----
  function dessinerAvatars() {
    el('avatars').replaceChildren(...AC.CLASSEMENT.AVATARS.map((a, i) => {
      const b = document.createElement('button'); b.type = 'button'; b.setAttribute('aria-pressed', moi.av === a); b.setAttribute('aria-label', 'Avatar ' + (i + 1));
      b.append(a); const s = document.createElement('span'); s.textContent = moi.av === a ? '✓ choisi' : ''; b.append(s);
      b.onclick = () => { moi.av = a; dessinerAvatars(); }; return b;
    }));
  }
  el('btn-entrer').onclick = () => {
    if (APERCU) return;
    for (const k of ['nom', 'prenom', 'pseudo']) moi[k] = el(k).value.trim();
    const manque = ['nom', 'prenom', 'pseudo', 'av'].filter(k => !moi[k]).map(k => ({ nom: 'le nom', prenom: 'le prénom', pseudo: 'le pseudo', av: 'l\'avatar' }[k]));
    if (manque.length) { dire('statut-accueil', '✗ Il manque ' + manque.join(', ') + '.'); return; }
    if (moi.nom.length > 3 && moi.pseudo.toLowerCase().includes(moi.nom.toLowerCase())) { dire('statut-accueil', '✗ Votre pseudo est projeté : choisissez-en un sans votre nom.'); return; }
    moi.inscrit = true; moi.confirme = false; garder(); relancer(true); afficher();
  };
  // Relance : inscription non confirmée et réponses non reçues, de plus en plus espacée.
  let attenteMs = 5000, minuterie = 0;
  function relancer(vite) {
    if (APERCU || TDC || !moi.inscrit) return;
    if (vite) attenteMs = 5000;
    clearTimeout(minuterie);
    if (!moi.confirme) versTour({ k: 'ins', nom: moi.nom, prenom: moi.prenom, pseudo: moi.pseudo, av: moi.av });
    for (const [q, r] of Object.entries(moi.rep)) if (!r.recu && !(etatTour && etatTour.clos[q])) versTour({ k: 'rep', q, r: r.r, ts: r.ts });
    const te = moi.test; if (te && te.ts && !te.recu) versTour({ k: te.valide ? 'tv' : 'te', g: te.g, rep: te.rep, ts: te.ts });
    minuterie = setTimeout(() => { attenteMs = Math.min(60000, attenteMs * 1.6); if (!moi.confirme || Object.values(moi.rep).some(r => !r.recu) || (moi.test && moi.test.ts && !moi.test.recu)) relancer(); }, attenteMs);
  }

  // ---- affichage : une seule chose à la fois ----
  function afficher() {
    if (TDC) return;
    const dedans = moi.inscrit || APERCU;
    el('accueil').hidden = dedans; el('direct').hidden = !dedans;
    const enTest = testVisible();
    dire('bandeau-q', enTest ? 'Test final' : !vue ? (JOUR.titre || 'Bienvenue') : vue.q ? `Question ${vue.q} · page ${QS.get(vue.q).p}` : `Livrable ${LIVRABLES.get(vue.ex).exercice} · page ${vue.n || '—'}`);
    if (!dedans) { dire('statut-accueil', vue ? '● La séance a commencé : inscrivez-vous pour répondre.' : ''); return; }
    dire('statut-inscription', APERCU ? '' : moi.confirme ? `${moi.av} ${moi.pseudo} · ✓ inscription reçue` : '● Inscription envoyée, en attente de la tour de l\'enseignant.');
    el('p-test').hidden = !enTest; el('p-attente').hidden = enTest || !!vue; el('p-question').hidden = enTest || !(vue && vue.q); el('p-livrable').hidden = enTest || !(vue && vue.ex);
    majRappel(enTest);
    if (enTest) { afficherTest(); return; }
    if (vue && vue.q) afficherQuestion(vue.q, vue.c);
    if (vue && vue.ex) afficherLivrable(vue.ex, vue.r);
    afficherScore();
  }
  // ---- Rappel (règle 21) : énoncé et notion de la dernière Question, ou repères du livrable ; masqué pendant le test ----
  let derniereQ = '';
  function majRappel(enTest) {
    const id = AC.RAPPEL.questionCourante({ cur: vue && vue.q ? { qid: vue.q } : null }, { lq: derniereQ }); derniereQ = id;
    const d = QS.get(id), l = vue && vue.ex ? LIVRABLES.get(vue.ex) : null;
    el('btn-rappel').hidden = enTest; if (enTest) el('zone-rappel').hidden = true;
    dire('rappel-titre', l ? `Rappel · livrable ${l.exercice}` : d ? `Rappel · Question ${id}` : 'Rappel');
    dire('rappel-enonce', l ? l.titre : d ? d.q : 'Aucune Question pour le moment. Le rappel se remplira tout seul.');
    dire('rappel-texte', l ? l.rappel : AC.RAPPEL.texteRappel(d) || '');
  }
  el('btn-rappel').onclick = () => { const z = el('zone-rappel'); z.hidden = !z.hidden; el('btn-rappel').setAttribute('aria-expanded', !z.hidden); };
  function afficherQuestion(q, correction) {
    const d = QS.get(q), bonne = etatTour && etatTour.clos[q], r = moi.rep[q], ferme = !!bonne || correction;
    dire('enonce', d.q);
    el('choix').replaceChildren(...d.o.map((t, i) => {
      const b = document.createElement('button'), a = document.createElement('span'), m = document.createElement('span'), x = document.createElement('span');
      const mien = r && (Array.isArray(r.r) ? r.r.includes(i) : r.r === i), juste = !!bonne && bonne.includes(LET[i]);
      a.className = 'lettre'; a.textContent = LET[i]; m.textContent = t; x.className = 'marque';
      x.textContent = juste ? (mien ? '✓ Bonne réponse, la vôtre' : '✓ Bonne réponse') : mien ? (bonne ? '✗ Votre réponse' : '● Votre réponse') : '';
      b.append(a, m, x); b.className = juste ? 'bonne' : mien ? (bonne ? 'fausse' : 'choisi') : ''; b.setAttribute('aria-pressed', !!mien);
      b.disabled = ferme || APERCU; b.onclick = () => repondre(q, i); return b;
    }));
    let s;
    const lib = bonne && (bonne.length > 1 ? `Les bonnes réponses sont ${bonne.split('').join(', ')}` : `La bonne réponse est ${bonne}`);
    if (bonne) {
      const mesL = r ? [].concat(r.r).map(i => LET[i]) : [], pts = mesL.filter(l => bonne.includes(l)).length;
      s = !r ? `– Pas de réponse envoyée. ${lib}.` : r.tard ? `▲ Réponse arrivée après la clôture : non comptée. ${lib}.`
        : bonne.length > 1 ? `■ ${pts} point${pts > 1 ? 's' : ''} sur ${bonne.length} (un point par réponse exacte). ${lib}.`
        : LET[r.r] === bonne ? '✓ Juste : 1 point.' : `✗ Ce n'est pas la bonne réponse. ${lib}.`;
    }
    else if (correction) s = '■ Réponses closes. Regardez la correction projetée.';
    else if (!r) s = estMulti(q) ? '● Cochez toutes les bonnes réponses : un point par réponse exacte. Vous pourrez changer jusqu\'à la clôture.' : '● Cliquez sur votre réponse. Vous pourrez la changer jusqu\'à la clôture.';
    else s = r.recu ? '✓ Réponse reçue. Vous pouvez encore la changer.' : '● Réponse envoyée, en attente de confirmation.';
    if (bonne) s += ' L\'explication est sur la page projetée.';
    dire('statut-reponse', APERCU ? 'Lecture seule.' : s);
  }
  let envoiDiffere = 0;
  function repondre(q, i) {
    if (APERCU) return;
    if (estMulti(q)) {                                                      // plusieurs réponses : on coche et on décoche
      const cur = moi.rep[q] && Array.isArray(moi.rep[q].r) ? moi.rep[q].r : [];
      const nv = cur.includes(i) ? cur.filter(x => x !== i) : cur.concat(i).sort((a, b) => a - b);
      moi.rep[q] = { r: nv, ts: Math.max(Date.now(), ((moi.rep[q] || {}).ts || 0) + 1), recu: false }; garder(); afficher();
      clearTimeout(envoiDiffere); envoiDiffere = setTimeout(() => relancer(true), 250); return;
    }
    if (moi.rep[q] && moi.rep[q].r === i) return;
    moi.rep[q] = { r: i, ts: Math.max(Date.now(), ((moi.rep[q] || {}).ts || 0) + 1), recu: false }; garder(); afficher();
    clearTimeout(envoiDiffere); envoiDiffere = setTimeout(() => relancer(true), 250);
  }
  function afficherScore() {
    const x = scores && scores.j.find(l => l[0] === monPublic);
    dire('mon-score', x && scores.max ? `${x[3]} / ${scores.max} pt${scores.max > 1 ? 's' : ''} · rang ${x[4]} sur ${scores.j.length}` : '');
  }

  // ---- test final (règle 33) : à son rythme, retour possible, validation définitive ----
  let banque = null, choixTest = null, numTest = 0, chargement = null;
  const testVisible = () => !!(etatTour && etatTour.test && (etatTour.test.e === 'ouvert' || (moi.test && moi.test.g === etatTour.test.g)) && !(etatTour.test.e === 'clos' && vue && vue.t > etatTour.test.t));
  const chargerBanque = () => chargement = chargement || fetch('banque-33.json?v=5').then(r => { if (!r.ok) throw 0; return r.json(); }).then(b => banque = TF.depaqueter(b)).catch(() => { chargement = null; });
  function afficherTest() {
    const T = etatTour.test, id = APERCU ? 'apercu' : monPublic, msg = t => dire('test-message', t);
    const vide = t => { dire('test-etat', t); dire('test-enonce', ''); msg(''); el('test-grille').replaceChildren(); el('test-choix').replaceChildren(); ['test-prec', 'test-suiv', 'test-valider'].forEach(i => { el(i).hidden = true; }); };
    if (!moi.test || moi.test.g !== T.g) { moi.test = { g: T.g, rep: {}, valide: false, ts: 0, recu: true }; choixTest = null; numTest = 0; garder(); }
    const M = moi.test;
    if (M.valide) { const n = scoresTest && scoresTest.j.find(x => x[0] === monPublic); return vide((M.recu ? '✓ Test validé et reçu par votre enseignant.' : '● Test validé, envoi en cours. Ne fermez pas cette page.') + (n ? ` Votre note : ${String(n[3]).replace('.', ',')} / 20.` : '')); }
    if (T.e === 'clos') return vide('■ Le test est clos. Vos dernières réponses reçues sont prises en compte.');
    if (!id) return vide('● Inscription en cours de confirmation. Le test va s\'afficher.');
    if (!banque) { vide('● Chargement du test…'); chargerBanque().then(() => banque ? afficher() : vide('✗ Le test ne se charge pas. Actualisez la page.')); return; }
    if (!choixTest) choixTest = TF.choixEtudiant(TF.tirer(banque, T.g), T.g + '|' + id);
    const c = choixTest[numTest], faits = choixTest.filter(x => M.rep[x.num] !== undefined).length;
    ['test-prec', 'test-suiv', 'test-valider'].forEach(i => { el(i).hidden = false; });
    dire('bandeau-q', `Test final · question ${numTest + 1} sur ${choixTest.length}`); dire('mon-score', '');
    dire('test-etat', `${faits} réponse${faits > 1 ? 's' : ''} sur ${choixTest.length}. Bonne réponse : + 1. Mauvaise : − 1/3. « Je ne sais pas » : 0.`);
    el('test-grille').replaceChildren(...choixTest.map((x, i) => { const b = document.createElement('button'), f = M.rep[x.num] !== undefined; b.textContent = (i + 1) + (f ? ' ✓' : ''); b.className = f ? 'fait' : ''; if (i === numTest) b.setAttribute('aria-current', 'true'); b.setAttribute('aria-label', `Question ${i + 1}, ${f ? 'répondue' : 'sans réponse'}`); b.onclick = () => { numTest = i; afficherTest(); }; return b; }));
    dire('test-enonce', c.enonce);
    el('test-choix').replaceChildren(...[0, 1, 2, 3, 'nsp'].map(v => {
      const b = document.createElement('button'), a = document.createElement('span'), m = document.createElement('span'), x = document.createElement('span'), mien = M.rep[c.num] === v;
      a.className = 'lettre'; a.textContent = v === 'nsp' ? '?' : 'ABCD'[v]; m.textContent = v === 'nsp' ? 'Je ne sais pas' : c.propositions[c.perm[v]]; x.className = 'marque'; x.textContent = mien ? '● Votre réponse' : '';
      b.append(a, m, x); b.className = mien ? 'choisi' : ''; b.setAttribute('aria-pressed', mien); b.disabled = APERCU;
      b.onclick = () => { M.rep[c.num] = v; M.ts = Math.max(Date.now(), M.ts + 1); M.recu = false; garder(); afficherTest(); clearTimeout(envoiDiffere); envoiDiffere = setTimeout(() => relancer(true), 1500); };
      return b;
    }));
    el('test-prec').disabled = !numTest; el('test-suiv').disabled = numTest === choixTest.length - 1; el('test-valider').disabled = APERCU;
    msg(APERCU ? 'Lecture seule.' : !M.ts ? 'Vous pouvez revenir sur vos réponses jusqu\'à la validation.' : M.recu ? '✓ Réponses sauvegardées.' : '● Sauvegarde en cours…');
  }
  el('test-prec').onclick = () => { numTest--; afficherTest(); };
  el('test-suiv').onclick = () => { numTest++; afficherTest(); };
  el('test-valider').onclick = () => {
    if (APERCU) return;
    const r = choixTest.filter(x => moi.test.rep[x.num] === undefined).length;
    if (!window.confirm((r ? `Il reste ${r} question${r > 1 ? 's' : ''} sans réponse (0 point).\n\n` : '') + 'Valider le test ? C\'est définitif : vous ne pourrez plus rien modifier.')) return;
    moi.test.valide = true; moi.test.recu = false; moi.test.ts = Math.max(Date.now(), moi.test.ts + 1); garder(); relancer(true); afficher();
  };

  // ---- livrable ----
  let livrableCourant = null; const attente = new Map();
  function afficherLivrable(id, remise) {
    const l = LIVRABLES.get(id);
    if (!l) return;
    const recu = moi.envoyes.includes(id);
    if (!(livrableCourant && livrableCourant.id === id)) {                  // même page rejouée : ne rien effacer
      livrableCourant = l; el('choix-livrable').value = id; el('fichier').value = '';
      dire('titre-livrable', `Livrable ${l.exercice} : ${l.titre}`); dire('consigne-livrable', `${l.consigne} ${l.chapitre} · ${l.item}.`);
      const a = el('lien-modele'); a.href = l.modeleUrl; a.setAttribute('download', l.nomFichier);
      dire('statut-modele', ''); dire('nom-final', ''); dire('statut-envoi', ''); el('btn-envoyer').disabled = true; el('repli').hidden = true;
    }
    // L'envoi est définitif : il ne s'ouvre qu'à la page de remise (ou avec la liste de secours).
    el('zone-envoi').hidden = !remise && !recu; el('envoi-plus-tard').hidden = remise || recu;
    if (recu) dire('statut-envoi', '✓ Livrable reçu par votre enseignant. Envoi définitif.');
    el('fichier').disabled = recu || APERCU;
  }
  el('lien-modele').onclick = e => {
    if (APERCU) { e.preventDefault(); return; }
    if (livrableCourant) versTour({ k: 'dl', id: livrableCourant.id });
    dire('statut-modele', '✓ Modèle téléchargé');
  };
  const nomFinal = f => L.nomFichierEnvoi({ nom: moi.nom, prenom: moi.prenom, jeu: JEU, livrable: livrableCourant.id, date: maintenant(), nomOriginal: f.name });
  el('fichier').onchange = e => {
    const f = e.target.files[0], l = livrableCourant;
    dire('nom-final', f && l ? 'Nom envoyé : ' + nomFinal(f) : '');
    el('btn-envoyer').disabled = !(f && l && !moi.envoyes.includes(l.id));
  };
  el('btn-envoyer').onclick = async () => {
    const l = livrableCourant, f = el('fichier').files[0];
    if (APERCU || !l || !f || moi.envoyes.includes(l.id)) return;
    if (!L.enteteComplete(moi)) { dire('statut-envoi', '✗ Nom et prénom requis avant l\'envoi.'); return; }
    const nom = nomFinal(f);
    if (!window.confirm(`Envoyer le livrable ${l.exercice} ?\n\n${nom}\n\nL'envoi est définitif.`)) return;
    el('btn-envoyer').disabled = true; dire('statut-envoi', '● Envoi en cours…');
    const scelle = await ENV.chiffrer(new Uint8Array(await f.arrayBuffer()));   // la clé du fichier part dans l'en-tête scellé
    const fid = AC.rid(12), morceaux = L.decouper(scelle.ct, AC.CH);
    attente.set(fid, l);
    let parti = await versTour({ k: 'lvh', cle: scelle.cle, iv: scelle.iv, fid, id: l.id, pseudo: moi.pseudo, nom: moi.nom, prenom: moi.prenom, nomFichier: nom, date: maintenant(), n: morceaux.length });
    for (let i = 0; i < morceaux.length && parti; i++) parti = await relay.post(tF(fid), { fid, i, n: morceaux.length, d: morceaux[i] });
    setTimeout(() => {
      if (!attente.delete(fid)) return;                                      // accusé reçu entre-temps
      dire('statut-envoi', '✗ Envoi non confirmé par la tour.'); el('repli').hidden = false; el('btn-envoyer').disabled = false;
      if (CFG.mailRepli) el('lien-repli').href = `mailto:${CFG.mailRepli}?subject=${encodeURIComponent('Livrable ' + nom)}&body=${encodeURIComponent('Joindre le fichier « ' + f.name + ' » à ce message.')}`;
      else dire('repli', '▲ Envoi non confirmé. Réessayez une fois. Si cela échoue encore, gardez votre fichier et remettez-le à votre enseignant, par exemple sur une clé USB.');
    }, parti ? ACK_MS : 0);
  };
  function accuse(o) {
    const l = attente.get(o.fid); if (!l) return;
    attente.delete(o.fid);
    if (o.ok) { moi.envoyes.push(l.id); garder(); el('repli').hidden = true; el('fichier').disabled = true; }
    if (livrableCourant !== l) return;
    dire('statut-envoi', o.ok ? '✓ Livrable reçu par votre enseignant. Envoi définitif.' : '✗ Refusé : ' + o.raison);
    el('btn-envoyer').disabled = !!o.ok;
  }

  // ---- signaler (règle 11) : non anonyme, « à approuver » à la création, gardé hors ligne puis renvoyé ----
  SIG.TYPES_JOUEUR.forEach(t => el('signal-type').add(new Option(t, t)));
  const CLE_SIG = 'signalements33-' + sid;
  const enCours = () => !TDC && testVisible() && choixTest && !moi.test.valide ? 'B' + choixTest[numTest].num : vue ? (vue.q || vue.ex) : '';
  const viderFile = () => SIG.envoyerFile(localStorage, CLE_SIG, rec => versTour({ k: 'sig', rec }));
  el('btn-signaler').onclick = () => {
    const txt = el('signal-texte').value.trim();
    if (APERCU) return;
    if (!txt) { dire('statut-signal', '✗ Décrivez le problème avant d\'envoyer.'); return; }
    const rec = Object.assign(SIG.signalementJoueur({ id: AC.rid(16), pid: '', qid: enCours(), page: diapo ? diapo.n : 0, type: el('signal-type').value, txt, ts: Date.now() }), { n: `${moi.nom} ${moi.prenom} (${moi.pseudo})` });
    SIG.ecrireFile(localStorage, CLE_SIG, SIG.lireFile(localStorage, CLE_SIG).concat([rec]));
    viderFile(); el('signal-texte').value = ''; dire('statut-signal', '✓ Signalement transmis à l\'enseignant (à approuver).');
  };
  if (!APERCU && !TDC) setInterval(viderFile, 15000);

  // ---- ordres et état reçus de la tour : signés, sinon ignorés ----
  function nouvellePartie(g) {                                              // règle 23 : retour à l'accueil, réponses locales effacées
    const change = moi.connu;                                               // déjà inscrit auprès de la tour dans une autre partie
    gen = g; moi.gen = g;
    if (change) {
      moi = { pid: AC.rid(14), gen: g, nom: '', prenom: '', pseudo: '', av: '', inscrit: false, confirme: false, rep: {}, envoyes: [], test: null };
      ['nom', 'prenom', 'pseudo', 'fichier', 'signal-texte'].forEach(i => { el(i).value = ''; });
      attente.clear(); livrableCourant = null; scores = scoresTest = null; choixTest = null; numTest = 0; monPublic = ''; dessinerAvatars();
    } else moi.confirme = false;
    if (vue && vue.t < g) vue = null;
    garder(); relancer(true);
  }
  async function ordreRecu(o) {
    if (!o || o.k !== 't') return;
    const m = await ENV.verifier(await PUB, o);
    if (!m || m.sid !== sid) return;                                        // signature fausse ou autre séance
    if (TDC) { if (m.k === 'etat' && (!etatTour || m.ts > etatTour.ts)) etatTour = m; return; }
    if (m.k === 'etat') {
      if (etatTour && m.ts <= etatTour.ts) return;
      etatTour = m;
      if (m.gen !== moi.gen) nouvellePartie(m.gen);
      return afficher();
    }
    if (m.gen !== moi.gen) return;
    if (m.k === 'cl') { if (!scores || m.ts > scores.ts) { scores = m; afficherScore(); } return; }
    if (m.k === 'clt') { scoresTest = m; return afficher(); }
    if (APERCU || m.pp !== await public_(moi.pid)) return;
    if (m.k === 'ack') return accuse(m);
    if (m.k === 'insok') { moi.confirme = moi.connu = true; moi.pseudo = m.pseudo; monPublic = m.moi; garder(); return afficher(); }
    if (m.k === 'tack') { const T = moi.test; if (T && T.g === m.g && T.ts === m.ts) { T.recu = true; garder(); if (testVisible()) afficherTest(); } return; }
    if (m.k === 'rack') {
      if (m.e === 'inconnu') { moi.confirme = false; return relancer(true); }
      const r = moi.rep[m.q]; if (r && r.ts === m.ts) { r.recu = true; r.tard = m.e === 'close'; garder(); afficher(); }
    }
  }
  const ouvrirMoi = id => { if (!APERCU && id) { vue = { ex: id, r: true, n: +(Object.keys(JOUR.pages).find(k => JOUR.pages[k] === id) || 0), t: Date.now() }; afficher(); } };
  for (const l of LIVRABLES.values()) el('choix-livrable').add(new Option(`Livrable ${l.exercice} · ${l.titre}`, l.id));
  el('choix-livrable').onchange = e => ouvrirMoi(e.target.value);

  // =====================================================================================
  //                                         TDC
  // =====================================================================================
  const S = SE.creer(JOUR.qs.map(q => ({ num: q.num, n: q.o.length, multi: !!q.multi })));
  const suivi = new Map(), notes = new Map(), fichiers = new Map(), livraisons = new Map();
  let signalements = [], exporte = true, pret = false;

  // Ordres de la tour : signés, avec la séance, la partie et l'heure, pour ne pouvoir être ni imités ni rejoués.
  let horloge = 0;
  const ordre = async o => { if (relay && PRIVE) return relay.post(relay.tA, Object.assign({ k: 't' }, await ENV.signer(PRIVE, Object.assign({ sid, gen, ts: horloge = Math.max(Date.now(), horloge + 1) }, o)))); };
  const groupe = (f, ms) => { let t = 0; const g = vite => { if (vite) { clearTimeout(t); t = 0; return f(); } if (!t) t = setTimeout(() => { t = 0; f(); }, ms); }; return g; };
  const qCourante = () => vue && vue.q || '';
  const publierEtat = groupe(() => {
    const clos = {}; for (const q of SE.closes(S)) clos[q] = lettresBonnes(CLE[q]);
    const q = qCourante(), e = { k: 'etat', clos, q, n: q ? SE.nbReponses(S, q) : 0, t: S.joueurs.size };
    if (clos[q]) e.rp = SE.repartition(S, q);
    if (T) { e.test = { g: T.g, e: T.e, t: T.t }; e.tn = [...T.rep.values()].filter(x => x.v).length; }
    ordre(e);
  }, 1500);
  const publierScores = groupe(async () => {
    const j = []; for (const x of SE.classement(S, CLE)) j.push([await public_(x.pid), x.n, x.av, x.pts, x.rang]);
    ordre({ k: 'cl', max: SE.maximum(S, CLE), j });
  }, 2500);
  const garderEtat = () => enregistrer({ cle: 'etat', type: 'etat', gen, etats: [...S.etats].map(([q, x]) => [q, x.e]) });

  function tourDiapo(v) {
    if (pret && v && v.test) { if (!v.c) ouvrirTest(); else if (T && T.e === 'ouvert') { if (S.joueurs.size && [...S.joueurs.keys()].every(p => (T.rep.get(p) || {}).v)) cloreTest(); else el('onglet-test').click(); } }
    if (pret && v && v.q) {
      if (!v.c) { if (SE.ouvrir(S, v.q)) garderEtat(); publierEtat(true); }
      else setTimeout(() => clore(v.q), 1200);                              // les dernières réponses ont le temps d'arriver
    }
    majTour();
  }
  async function clore(q) {
    if (!SE.clore(S, q)) { publierEtat(); return false; }
    exporte = false; await garderEtat(); await publierEtat(true); await publierScores(true); majTour(); return true;
  }
  async function rouvrir(q) {
    if (!window.confirm(`Rejouer la Question ${q} ? Les réponses déjà données sont effacées, chez la tour et dans le classement.`)) return;
    SE.rouvrir(S, q); await garderEtat(); for (const [p, r] of S.rep) await enregistrer({ cle: 'rep|' + p, type: 'rep', pid: p, r });
    piloter(QS.get(q).p, 'Q' + q); publierScores(true);
  }

  // ---- messages des joueurs, dans l'ordre d'arrivée ----
  let file = Promise.resolve();
  function tdcMessage(x) {
    if (!x || x.k !== 'x') return;                                          // un message en clair n'est jamais accepté
    file = file.then(async () => { const o = await ENV.desceller(PRIVE, x.e); if (o && o.sid === sid && o.pid) await traiter(o); }).catch(e => console.warn(e));
  }
  async function traiter(o) {
    if ((o.gen || 0) !== gen) { if (o.env > DEPART - 120000) publierEtat(); return; }   // autre partie : on rappelle la partie en cours
    const pp = await public_(o.pid), frais = o.env > DEPART - 120000;       // un vieux message rejoué par le relais n'est pas confirmé deux fois
    if (o.k === 'sig') return traiterSignalement(o.rec);
    if (o.k === 'ins') {
      const avant = JSON.stringify([...S.joueurs.values()]), j = SE.inscrire(S, o); if (!j) return;
      const neuf = avant !== JSON.stringify([...S.joueurs.values()]);
      if (neuf || o.pid !== j.pid) { await enregistrer(Object.assign({ cle: 'j|' + j.pid, type: 'j' }, j)); if (o.pid !== j.pid) await enregistrer({ cle: 'alias|' + o.pid, type: 'alias', pid: o.pid, de: j.pid }); }
      if (neuf) { exporte = false; publierEtat(); publierScores(); majTour(); majFichiers(); }
      if (neuf || frais) await ordre({ k: 'insok', pp, moi: await public_(j.pid), pseudo: j.pseudo });
      return;
    }
    const pid = SE.canon(S, o.pid);
    if (!S.joueurs.has(pid)) { if (frais) await ordre({ k: 'rack', pp, e: 'inconnu' }); return; }
    if (o.k === 'rep') {
      const deja = (S.rep.get(pid) || {})[o.q], connu = deja && deja.ts === o.ts, e = SE.repondre(S, o);
      if (e === 'ok' && !connu) { await enregistrer({ cle: 'rep|' + pid, type: 'rep', pid, r: S.rep.get(pid) }); exporte = false; publierEtat(); majTour(); }
      if ((e === 'ok' || e === 'close') && (frais || !connu)) await ordre({ k: 'rack', pp, q: o.q, ts: o.ts, e });
      return;
    }
    if (o.k === 'te' || o.k === 'tv') {
      const rep = BI.nettoyer(o.rep); if (!T || o.g !== T.g || !rep) return;
      const d = T.rep.get(pid), connu = d && d.ts === o.ts && d.v === (o.k === 'tv');
      if (!connu && T.e === 'ouvert' && !(d && d.v) && !(d && d.ts > o.ts)) { T.rep.set(pid, { rep, ts: o.ts, v: o.k === 'tv' }); await enregistrer({ cle: 'test|' + pid, type: 'trep', pid, r: T.rep.get(pid) }); exporte = false; publierEtat(); majTest(); }
      const x = T.rep.get(pid); if (frais || !connu) if (x && (x.ts === o.ts || x.v || T.e === 'clos')) await ordre({ k: 'tack', pp, g: T.g, ts: o.ts });
      return;
    }
    if (o.k === 'dl' && LIVRABLES.has(o.id)) { L.telechargement(suivi, pid, o.id); return enregistrer({ cle: 'dl|' + pid + '|' + o.id, type: 'dl', pid, id: o.id }); }
    if (o.k === 'lvh' && LIVRABLES.has(o.id)) return ouvrirLivraison(Object.assign(o, { pid, pp }));
  }

  // ---- test final côté tour (règle 33) : tirage au hasard à l'ouverture, correction avec la clé déchiffrée ----
  let T = null, cleTest = null, tirage = [];
  const garderTest = () => enregistrer({ cle: 'test', type: 'test', t: { g: T.g, e: T.e, t: T.t, neu: T.neu } });
  async function preparerTest() {                                           // banque publique et clé chiffrée : chargées seulement si besoin
    if (cleTest) return true;
    try {
      await chargerBanque();
      await new Promise((ok, ko) => { const s = document.createElement('script'); s.src = 'banque-33-cles.js?v=5'; s.onload = ok; s.onerror = ko; document.head.append(s); });
      cleTest = await AC.CHIFFREMENT.dechiffrer(codeTour, AC.ENC_TEST); return !!banque;
    } catch (e) { cleTest = null; return false; }
  }
  let ouverture = false;
  async function ouvrirTest(force) {
    if (!JOUR.pages || !Object.values(JOUR.pages).includes('TEST') || ouverture || (T && (T.e === 'ouvert' || !force))) return;
    ouverture = true; dire('t-etat', '● Ouverture du test…');
    if (!await preparerTest()) { ouverture = false; dire('t-etat', '✗ La banque ne se charge pas : vérifiez la connexion, puis recommencez.'); return; }
    if (T) T.e = 'ouvert'; else T = { g: AC.rid(12), e: 'ouvert', t: Date.now(), neu: [], rep: new Map() };
    tirage = TF.tirer(banque, T.g); exporte = false; await garderTest(); await publierEtat(true); ouverture = false; el('onglet-test').click(); majTest();
  }
  async function cloreTest() { if (!T || T.e !== 'ouvert') return; T.e = 'clos'; T.t = Date.now(); await garderTest(); await publierEtat(true); majTest(); }
  const choixDe = async pid => TF.choixEtudiant(tirage, T.g + '|' + await public_(pid));
  async function corrigerTous() {                                           // pid -> { choix, r : { note, bonnes, mauvaises, blanches }, lignes, erreurs }
    const out = new Map();
    for (const p of S.joueurs.keys()) { const x = T.rep.get(p), choix = await choixDe(p); out.set(p, Object.assign({ choix, x }, BI.corrigerEtudiant({ rep: x ? x.rep : {}, tirage: choix, cle: cleTest, banque, neutralisees: T.neu }))); }
    return out;
  }
  async function majTest() {
    if (!pret) return;
    const j = [...S.joueurs.values()], ouvert = T && T.e === 'ouvert', clos = T && T.e === 'clos';
    el('t-ouvrir').disabled = !!ouvert; dire('t-ouvrir', clos ? 'Rouvrir le test' : 'Ouvrir le test'); el('t-clore').disabled = !ouvert; el('t-projeter').disabled = !clos; el('t-carte-questions').hidden = !T || !cleTest;
    if (!T || !cleTest) { if (!T) dire('t-etat', '– Test non ouvert.'); el('t-joueurs').replaceChildren(); return; }
    const C = await corrigerTous(), fini = j.filter(p => (T.rep.get(p.pid) || {}).v).length;
    dire('t-etat', `${ouvert ? '● Test ouvert' : '■ Test clos'} · ${fini} terminé${fini > 1 ? 's' : ''} sur ${j.length}` + (T.neu.length ? ` · ${T.neu.length} question${T.neu.length > 1 ? 's' : ''} neutralisée${T.neu.length > 1 ? 's' : ''}` : ''));
    el('t-joueurs').replaceChildren(...j.map(p => { const c = C.get(p.pid), x = c.x, tr = document.createElement('tr'); cellules(tr, [`${p.av} ${p.pseudo}`, `${p.nom} ${p.prenom}`, x && x.v ? '✓ terminé' : clos ? (x ? '■ clos, dernières réponses reçues' : '■ clos, rien reçu') : '● en cours', x ? Object.keys(x.rep).length + ' / ' + tirage.length : '0', clos && c.r ? c.r.note + (c.r.reussite ? ' ✓ Réussi' : ' ✗ Non réussi') : '—']); return tr; }));
    el('t-questions').replaceChildren(...tirage.slice().sort((a, b) => a.num - b.num).map(q => {
      let n = 0, ok = 0; for (const c of C.values()) { const l = c.lignes.find(y => y.num === q.num); if (c.x && c.x.rep[q.num] !== undefined) { n++; if (l && l.reponse === l.bonne) ok++; } }
      const tr = document.createElement('tr'), a = document.createElement('span'), z = document.createElement('div'), k = cleTest[q.num], neu = T.neu.includes(q.num); z.hidden = true; z.className = 'avis';
      z.textContent = `Bonne réponse : ${q.propositions[k[0]]}. ${k[1]} (${k[3]}) Source : ${k[2]}`;
      a.append(bouton('Correction', () => { z.hidden = !z.hidden; }, true), bouton(neu ? 'Rétablir' : 'Neutraliser', async () => { T.neu = neu ? T.neu.filter(y => y !== q.num) : T.neu.concat([q.num]); exporte = false; await garderTest(); majTest(); }, true));
      const e = document.createElement('div'); e.append(q.enonce, z); cellules(tr, [q.num + (neu ? ' ⊘ neutralisée' : ''), q.theme, e, clos && n ? `${ok} / ${n}` : '—', a]); return tr;
    }));
  }
  el('t-ouvrir').onclick = () => ouvrirTest(true);
  el('t-clore').onclick = () => { const r = [...S.joueurs.keys()].filter(p => !(T.rep.get(p) || {}).v).length; if (window.confirm(r ? `${r} étudiant${r > 1 ? 's n\'ont' : ' n\'a'} pas validé. Leurs dernières réponses reçues seront notées. Clore quand même ?` : 'Clore le test ?')) cloreTest(); };
  el('t-projeter').onclick = async () => {
    if (!window.confirm('Afficher les notes du test, par pseudo, sur l\'écran PROJECTION et chez les étudiants ?')) return;
    const C = await corrigerTous(), l = []; for (const p of S.joueurs.values()) { const c = C.get(p.pid); if (c.x && c.r) l.push([await public_(p.pid), p.pseudo, p.av, c.r.note]); }
    await ordre({ k: 'clt', j: l.sort((a, b) => b[3] - a[3]) }); dire('t-etat', '✓ Classement du test projeté.');
  };

  // ---- réception d'un fichier : validation, écriture sur disque, puis accusé ----
  function ouvrirLivraison(meta) {
    if (livraisons.has(meta.fid)) return;
    const e = { r: L.reassembleur(), fini: false }; livraisons.set(meta.fid, e);
    relay.sub(tF(meta.fid), 0, o => {
      if (!o || o.fid !== meta.fid || e.fini) return;
      const contenu = e.r.recevoir(o); if (contenu == null) return;
      e.fini = true;
      ENV.dechiffrerOctets({ cle: meta.cle, iv: meta.iv, ct: contenu }).then(u => finaliser(meta, ENV.b64(u)), () => finaliser(meta, ''));
    }, voyant);
  }
  async function finaliser(meta, contenu) {
    const cle = meta.pid + '|' + meta.id, j = S.joueurs.get(meta.pid) || meta;
    const ack = (ok, raison) => ordre({ k: 'ack', pp: meta.pp, fid: meta.fid, ok, raison: raison || '' });
    if (fichiers.has(cle)) return ack(true);                                // rejeu d'un envoi déjà reçu
    if (!L.enteteComplete(j) || !contenu) return ack(false, 'nom, prénom ou fichier manquant');
    const nomFichier = L.nomFichierEnvoi({ nom: j.nom, prenom: j.prenom, jeu: JEU, livrable: meta.id, date: meta.date, nomOriginal: meta.nomFichier });   // recalculé par la tour
    const rec = { cle, type: 'fic', pid: meta.pid, id: meta.id, pseudo: j.pseudo, nom: j.nom, prenom: j.prenom, nomFichier, date: meta.date, contenu };
    try { await enregistrer(rec); } catch (e) { return ack(false, 'écriture impossible sur la tour, renvoyez'); }
    const r = L.envoyer(suivi, meta.pid, meta.id, rec); if (!r.ok) return ack(false, r.raison);
    fichiers.set(cle, rec); exporte = false; ack(true);
    dire('rec-etat', '✓ Dernier fichier reçu : ' + nomFichier); majFichiers();
  }

  // ---- signalements ----
  const sauverSignalements = () => enregistrer({ cle: 'sig-liste', type: 'sig', liste: signalements }).catch(() => {});
  async function traiterSignalement(rec) {
    const n = signalements.length; signalements = SIG.ajouterSignalement(signalements, rec);
    if (signalements.length !== n) { exporte = false; await sauverSignalements(); majSignalements(); }
  }
  const libelleQ = q => QS.has(q) ? 'Question ' + q : /^B\d+$/.test(q) ? 'Test, question ' + q.slice(1) + ' de la banque' : LIVRABLES.has(q) ? 'Livrable ' + LIVRABLES.get(q).exercice : q;
  function majSignalements() {
    const n = SIG.aApprouver(signalements); dire('nb-signal', n ? `(${n} à approuver)` : '');
    el('corps-signalements').replaceChildren(...signalements.map(r => {
      const tr = document.createElement('tr'), a = document.createElement('span');
      if (r.st === 'à approuver') for (const [t, st] of [['✓ Approuver', 'approuvé'], ['✗ Rejeter', 'rejeté']]) a.append(bouton(t, () => { signalements = SIG.changerStatut(signalements, r.id, st); sauverSignalements(); majSignalements(); }, true));
      cellules(tr, [new Date(r.ts).toLocaleString('fr-FR'), r.n, [libelleQ(r.qid), r.page ? 'page ' + r.page : ''].filter(Boolean).join(' · '), r.type, r.txt, r.st, a]); return tr;
    }));
  }
  el('btn-signal-prof').onclick = () => {
    const txt = el('signal-prof').value.trim(); if (!txt) return;
    traiterSignalement(Object.assign(SIG.signalementJoueur({ id: AC.rid(16), n: 'Enseignant', qid: enCours(), page: diapo ? diapo.n : 0, type: 'Signalé par l’enseignant', txt, ts: Date.now() }), { from: 'enseignant' }));
    el('signal-prof').value = '';
  };
  el('btn-backlog').onclick = () => {
    const lis = (signalements.length ? signalements.map(r => `${new Date(r.ts).toLocaleString('fr-FR')} · ${r.n} · ${libelleQ(r.qid)} · ${r.type} · ${r.txt} · ${r.st}`) : ['Aucun signalement.']).map(t => { const li = document.createElement('li'); li.textContent = t; return li; });
    el('liste-backlog').replaceChildren(...lis);
    const a = el('lien-backlog-csv'); a.href = URL.createObjectURL(new Blob(['\ufeff' + SIG.lignesCsv(signalements, libelleQ)], { type: 'text/csv' })); a.download = `33-signalements-${jourISO()}.csv`;
    el('backlog').hidden = false;
  };

  // ---- écran « En direct » ----
  function majTour() {
    if (!TDC || !pret) return;
    majTest();
    const q = qCourante(), d = QS.get(q), n = q ? SE.nbReponses(S, q) : 0, t = S.joueurs.size, close = q && SE.etat(S, q) === 'close';
    dire('nb-inscrits', `${t} inscrit${t > 1 ? 's' : ''}`);
    dire('diapo-courante', diapo ? `Diapositive courante : ${diapo.n || '—'}` : 'Diapositive courante : aucun signal reçu');
    dire('bandeau-q', q ? `Question ${q} · page ${d.p}` : vue && vue.ex ? libelleQ(vue.ex) : JOUR.titre);
    dire('q-texte', q ? d.q : 'La Question s\'ouvre toute seule quand vous affichez sa page. La page de correction la clôt.');
    dire('q-compte', q ? `${close ? '■ Close' : '● Ouverte'} · ${n} réponse${n > 1 ? 's' : ''} sur ${t}` : '');
    majSuivi(q, close);
    el('btn-clore').disabled = !q || close || !n; el('btn-detail').disabled = !q;
    el('corps-questions').replaceChildren(...JOUR.qs.map(x => {
      const tr = document.createElement('tr'), e = SE.etat(S, x.num), nb = SE.nbReponses(S, x.num), a = document.createElement('span');
      const bon = e === 'close' ? (CLE[x.num].bs ? SE.repartition(S, x.num).reduce((s, v, i) => s + (CLE[x.num].bs.includes(LET[i]) ? v : 0), 0) / CLE[x.num].bs.length : SE.repartition(S, x.num)[LET.indexOf(CLE[x.num].b)]) : 0;
      a.append(bouton('Afficher', () => piloter(x.p, 'Q' + x.num), true));
      if (e !== 'close' && nb) a.append(bouton('Clore', () => clore(x.num), true));
      if (e === 'close') a.append(bouton('Rejouer', () => rouvrir(x.num), true));
      a.append(bouton('Correction', () => detailler(x.num, true), true));
      cellules(tr, [x.num, x.p, x.q, { 'non posée': '– non posée', ouverte: '● ouverte', close: '■ close' }[e], nb ? nb + (e === 'close' ? ` · ${Math.round(100 * bon / nb)} % justes` : '') : '', a]); return tr;
    }));
    const max = SE.maximum(S, CLE);
    el('corps-classement').replaceChildren(...SE.classement(S, CLE).map(x => {
      const tr = document.createElement('tr'), j = S.joueurs.get(x.pid), b = document.createElement('div'), i = document.createElement('i'); b.className = 'barre'; i.style.width = x.pct + '%'; b.append(i);
      cellules(tr, [max ? x.rang : '—', `${x.av} ${x.n}`, `${j.nom} ${j.prenom}`, `${x.pts} / ${max}`, b]); return tr;
    }));
  }
  // Suivi élève par élève (règle 44) : à la tour, et en projection par le canal interne du navigateur.
  let canal = null;
  function majSuivi(q, close) {
    const SV = AC.SUIVI, j = [...S.joueurs.values()], enTest = !!(T && T.e === 'ouvert'), liv = !enTest && !q && vue && vue.ex && vue.r ? vue.ex : '';
    let type = '', l = [], titre = '';
    if (enTest) { type = 'test'; titre = 'Test final'; l = SV.lignes(j, p => (T.rep.get(p) || {}).v, type); }
    else if (q && !close) { const abs = new Set(SE.sansReponse(S, q).map(x => x.pid)); type = 'question'; titre = 'Question ' + q; l = SV.lignes(j, p => !abs.has(p), type); }
    else if (liv) { type = 'livrable'; titre = libelleQ(liv); l = SV.lignes(j, p => fichiers.has(p + '|' + liv), type); }
    el('suivi').hidden = !l.length; dire('suivi-titre', l.length ? `${titre} · ${SV.total(l, type)}` : ''); SV.dessiner(el('suivi-eleves'), SV.attenteDabord(l));
    if (JOUR.noms) { canal = canal || SV.emetteur(sid); canal.envoyer({ type: l.length ? type : '', q, titre, total: l.length ? SV.total(l, type) : '', l: SV.pourProjection(l) }); }
  }
  // Correction très détaillée (règle 27) : lue dans les corrigés déchiffrés, jamais envoyée.
  let detailQ = '';
  function detailler(q, force) {
    const z = el('detail'); if (!force && !z.hidden && detailQ === q) { z.hidden = true; return; }
    const d = QS.get(q), c = CLE[q], rp = SE.repartition(S, q), n = SE.nbReponses(S, q); detailQ = q;
    const P = (b, t) => { const p = document.createElement('p'), g = document.createElement('strong'); g.textContent = b + ' '; p.append(g, t); return p; };
    z.replaceChildren(P('Question ' + q + '.', d.q), P(c.bs ? 'Bonnes réponses :' : 'Bonne réponse :', lettresBonnes(c).split('').map(l => l + '. ' + d.o[LET.indexOf(l)]).join(' · ')), P('Démarche :', c.det.d),
      ...d.o.map((o, i) => P(`${LET[i]} ${lettresBonnes(c).includes(LET[i]) ? '✓' : '✗'}${n ? ' · ' + rp[i] + ' réponse' + (rp[i] > 1 ? 's' : '') : ''} · ${o}`, '— ' + c.e[i])),
      P('Le piège :', c.det.p), ...(c.det.x ? [P(c.det.x.split(' : ')[0] + ' :', c.det.x.split(' : ').slice(1).join(' : '))] : []), ...(c.det.r ? [P('Relance :', c.det.r)] : []), P('À retenir :', c.ret), P('Rôle en cybersécurité :', c.role), P('Source :', c.src), bouton('Masquer', () => { z.hidden = true; }, true));
    z.hidden = false; if (force) z.scrollIntoView({ block: 'nearest' });
  }
  el('btn-detail').onclick = () => detailler(qCourante());
  el('btn-clore').onclick = () => clore(qCourante());

  // ---- plan B : même message que le complément PowerPoint, sur le même sujet ----
  async function piloter(n, g) {
    dire('statut-plan-b', '● Envoi en cours…');
    const ok = await relay.post(relay.tS, { k: 'S', n, g }); signalDiapo({ k: 'S', n, g });
    const v = lire(g);
    dire('statut-plan-b', v && v.test ? (v.c ? `✓ Page ${n} : fin du test, voir l'onglet « Test final ».` : `✓ Page ${n} : test final ouvert chez les étudiants.`) : !ok ? '✗ Envoi impossible : relais injoignable.' : v ? `✓ Page ${n} : ${v.q ? (v.c ? 'correction de la Question ' : 'Question ') + v.q : libelleQ(v.ex)} affichée chez les étudiants.` : `▲ Page ${n} : pas de Question sur cette page.`);
  }
  el('btn-plan-b').onclick = () => { const n = +el('plan-b').value; if (n) piloter(n, JOUR.pages[n] || ''); };
  for (const l of LIVRABLES.values()) for (const [t, g] of [['consigne', l.id], ['remise', l.id + ':r']]) el('boutons-livrables').append(bouton(`Livrable ${l.exercice} · ${t}`, () => piloter(+(Object.keys(JOUR.pages).find(k => JOUR.pages[k] === g) || 0), g), true));
  for (const b of ['btn-resync', 'btn-resync-joueur']) el(b).onclick = () => { if (relay) relay.resync(); relancer(true); voyant(); };

  // ---- écran « Livrables » ----
  const reception = () => L.suiviReception([...S.joueurs.values()], suivi, LIVRABLES);
  const noteDe = (pid, id) => { const c = notes.get(pid + '|' + id); return c ? L.noteLivrable(c) : null; };
  function majFichiers() {
    if (!pret) return;
    if (vue && vue.ex) majSuivi('', false);
    const l = reception(), b = L.bilanReception(l);
    dire('rec-bilan', b.length ? b.map(x => `Livrable ${x.exercice} : ${x.recus} / ${x.attendus} reçu${x.recus > 1 ? 's' : ''}`).join(' · ') : 'Aucun joueur inscrit pour le moment.');
    el('corps-suivi').replaceChildren(...l.map(x => { const tr = document.createElement('tr'), n = noteDe(x.pid, x.livrable); cellules(tr, [x.pseudo, x.nom, x.prenom, 'Livrable ' + x.exercice, x.reception, x.nomFichier, x.date, n === null ? '● non noté' : n + ' / 20']); return tr; }));
    const s = el('notation-joueur'), v = s.value; s.replaceChildren(...[...S.joueurs.values()].map(j => new Option(`${j.nom} ${j.prenom}`, j.pid))); if (v) s.value = v;
  }
  for (const l of LIVRABLES.values()) el('notation-livrable').add(new Option(`Livrable ${l.exercice}`, l.id));
  el('btn-noter').onclick = () => {
    const cle = el('notation-joueur').value + '|' + el('notation-livrable').value, c = ['c1', 'c2', 'c3'].map(k => +el(k).value);
    if (!el('notation-joueur').value) return;
    notes.set(cle, c); exporte = false; enregistrer({ cle: 'note|' + cle, type: 'note', c }).catch(() => alert('Note non enregistrée : écriture impossible.')); majFichiers();
  };
  const octets = b => Uint8Array.from(atob(b), c => c.charCodeAt(0));
  const feuille = (nom, rows, widths, dec) => EX.xlsxBuild([{ name: nom, rows: rows.concat([[], [EX.COPIE]]), widths, dec, filter: true, last: rows.length }]);
  const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const feuilleReception = () => feuille('Réception', [['Pseudo', 'Nom', 'Prénom', 'Livrable', 'Réception', 'Nom du fichier', 'Date', 'Pertinence', 'Méthode', 'Qualité', 'Note /20']].concat(reception().map(x => {
    const c = notes.get(x.pid + '|' + x.livrable) || ['', '', '']; const n = noteDe(x.pid, x.livrable);
    return [x.pseudo, x.nom, x.prenom, `Livrable ${x.exercice} · ${x.titre}`, x.reception, x.nomFichier, x.date, ...c, n === null ? '● en attente' : n]; })), [16, 18, 18, 46, 14, 52, 18, 12, 12, 12, 14], [10]);
  const contenus = d => [...fichiers.values()].map(r => ({ name: d + r.nomFichier, data: octets(r.contenu) }));
  el('rec-xlsx').onclick = () => { telecharger(feuilleReception(), XLSX, `33-reception-fichiers-${jourISO()}.xlsx`); dire('rec-etat', '✓ Liste téléchargée.'); };
  el('rec-zip').onclick = () => {
    if (!fichiers.size) { dire('rec-etat', 'Aucun fichier reçu pour le moment.'); return; }
    telecharger(EX.zipStore(contenus('')), 'application/zip', `33-fichiers-recus-${jourISO()}.zip`); dire('rec-etat', `✓ ${fichiers.size} fichier${fichiers.size > 1 ? 's' : ''} dans le ZIP.`);
  };

  // ---- export de la séance (règle 34) ----
  el('btn-exporter').onclick = async () => {
    const textes = q => ({ serie: QS.get(q).q, page: QS.get(q).p, o: QS.get(q).o, expl: lettresBonnes(CLE[q]).split('').map(l => CLE[q].e[LET.indexOf(l)]).join(' ') + ' À retenir : ' + CLE[q].ret });
    const p = EX.exporterCours({ numero: JEU, titre: TITRE, date: jourISO(), seance: `${JOUR.titre} (${sid})` }, {
      joueurs: [...S.joueurs.values()], cours: { n: SE.maximum(S, CLE), lignes: j => SE.lignes(S, CLE, j.pid, textes) },
      livrables: { items: [...LIVRABLES.values()].map(l => ({ id: 'Livrable ' + l.exercice, titre: l.titre, l: l.id })), noteDe: (j, id) => noteDe(j.pid, [...LIVRABLES.values()].find(l => 'Livrable ' + l.exercice === id).id) } });
    const sig = [['Date', 'Auteur', 'Origine', 'Question ou livrable', 'Page', 'Type', 'Problème', 'Statut']].concat(signalements.map(r => [new Date(r.ts).toLocaleString('fr-FR'), r.n, r.from, libelleQ(r.qid), r.page || '', r.type, r.txt, r.st]));
    let test = [];
    if (T && cleTest) {
      if (T.e === 'ouvert' && !window.confirm('Le test final est encore ouvert. Exporter les réponses reçues jusqu\'ici ?')) return;
      const C = await corrigerTous(), clos = T.e === 'clos';
      const k = EX.paquetTestFinal({ numero: JEU, titre: TITRE, date: jourISO(), seuil: TF.SEUIL, qs: tirage, banque, cle: cleTest, neutralisees: T.neu,
        joueurs: [...S.joueurs.values()].map(j => { const x = T.rep.get(j.pid); return { pid: j.pid, n: j.pseudo, nom: j.nom, prenom: j.prenom, statut: x && (x.v || clos) ? 'terminé' : 'en cours', rep: x ? x.rep : {} }; }),
        tirageDe: pid => C.get(pid).choix, corriger: j => { const c = C.get(j.pid); return { score: c.r && { note: c.r.note, b: c.r.bonnes, m: c.r.mauvaises, s: c.r.blanches }, erreurs: c.erreurs }; } });
      if (k.erreur) { dire('statut-tdc', '✗ ' + k.erreur); return; }
      test = k.fichiers.map(f => ({ name: 'Test_final/' + f.name, data: f.data }));
    }
    telecharger(EX.zipStore([...p.fichiers, ...test, ...(LIVRABLES.size ? [{ name: '33_Livrables.xlsx', data: feuilleReception() }] : []), { name: '33_Signalements.xlsx', data: feuille('Signalements', sig, [18, 30, 12, 20, 8, 30, 70, 16]) }, ...contenus('Livrables/')]), 'application/zip', p.nomZip);
    exporte = true; dire('statut-tdc', '✓ Export téléchargé : ' + p.nomZip);
  };

  // ---- Nouvelle partie (règle 23) ----
  el('btn-reset').onclick = async () => {
    if (!exporte && !window.confirm('Cette séance n\'a pas été exportée : réponses, notes et fichiers seront effacés. Continuer quand même ?')) return;
    if (!window.confirm('Nouvelle partie : tout est remis à zéro sur tous les écrans. Confirmer ?')) return;
    await ecrire(s => s.clear());
    for (const m of [S.joueurs, S.alias, S.rep, S.etats, suivi, notes, fichiers, livraisons]) m.clear();
    signalements = []; T = null; tirage = []; vue = diapo = null; gen = Date.now(); exporte = true; el('detail').hidden = true;
    await garderEtat(); await publierEtat(true); await publierScores(true); majTour(); majFichiers(); majSignalements();
    dire('statut-tdc', '✓ Nouvelle partie : les étudiants reviennent à l\'accueil.');
  };

  // ---- test de transfert et aperçu ----
  el('btn-test').onclick = async () => {
    const st = t => dire('statut-test', t), o = new Uint8Array(300 * 1024).map((_, i) => i % 251), contenu = ENV.b64(o);
    const fid = 'test' + AC.rid(8), morceaux = L.decouper(contenu, AC.CH), r = L.reassembleur(), t0 = Date.now();
    relay.sub(tF(fid), 0, x => {
      const recu = x && x.fid === fid ? r.recevoir(x) : null; if (recu == null) return;
      st(recu === contenu ? `✓ Test réussi : 300 Ko intacts en ${((Date.now() - t0) / 1000).toFixed(1)} s.` : '✗ Test échoué : contenu reçu différent. Ne pas utiliser la tour en séance.');
    }, voyant);
    st('● Test en cours…');
    for (let i = 0; i < morceaux.length; i++) await relay.post(tF(fid), { fid, i, n: morceaux.length, d: morceaux[i] });
  };
  el('btn-apercu').onclick = () => { const d = el('cadre-apercu'); el('iframe-apercu').src = d.hidden ? location.pathname + APER.urlApercu('#sid=' + sid) : 'about:blank'; d.hidden = !d.hidden; };

  // ---- relecture au chargement ----
  async function charger() {
    const recs = await tout(), de = t => recs.filter(r => r.type === t); let trouve = false;
    for (const r of de('etat')) { trouve = true; gen = r.gen; r.etats.forEach(([q, e]) => S.etats.set(q, { e })); }
    for (const r of de('j')) S.joueurs.set(r.pid, { pid: r.pid, nom: r.nom, prenom: r.prenom, pseudo: r.pseudo, av: r.av });
    for (const r of de('alias')) S.alias.set(r.pid, r.de);
    for (const r of de('rep')) S.rep.set(r.pid, r.r);
    for (const r of de('fic')) { if (!S.joueurs.has(r.pid)) SE.inscrire(S, Object.assign({}, r, { pseudo: r.pseudo || r.prenom })); fichiers.set(r.cle, r); L.envoyer(suivi, r.pid, r.id, r); }
    for (const r of de('dl')) L.telechargement(suivi, r.pid, r.id);
    for (const r of de('note')) notes.set(r.cle.slice(5), r.c);
    for (const r of de('sig')) signalements = r.liste || [];
    for (const r of de('test')) T = Object.assign(r.t, { rep: new Map() });
    for (const r of de('trep')) if (T) T.rep.set(r.pid, r.r);
    if (T && await preparerTest()) tirage = TF.tirer(banque, T.g);
    exporte = !S.joueurs.size && !fichiers.size;
    return trouve;
  }

  // ================= Voyant de synchro (règle 10) =================
  let liaison = 'retry';
  function voyant(e) {
    if (e) liaison = e;
    const l = !relay ? '' : relay.wsUp() ? 'WebSocket' : liaison === 'ok' ? 'ntfy' : '';
    dire('voyant', (TDC ? 'Relais : ' : 'Synchro : ') + AC.VOYANT.libelleVoyant(AC.VOYANT.etatVoyant(l)) + (TDC && l === 'WebSocket' ? ' (WebSocket)' : ''));
  }
  setInterval(voyant, 5000);

  // ================= Démarrage =================
  document.querySelectorAll('nav button').forEach(b => { b.onclick = () => {
    document.querySelectorAll('nav button').forEach(x => x.setAttribute('aria-pressed', x === b));
    document.querySelectorAll('[data-vue]').forEach(x => { x.hidden = x.dataset.vue !== b.dataset.onglet; });
    document.title = 'TDC · ' + b.firstChild.textContent.trim() + ' · Jeu 33 Cybersécurité';
  }; });
  async function demarrer() {
    if (!relay) { dire('voyant', '✗ Séance absente'); dire('statut-accueil', '✗ Séance absente : revenez à l\'accueil du jeu et choisissez la séance.'); el('btn-entrer').disabled = true; return; }
    if (!TDC) {
      if (APERCU) {
        document.body.classList.add('apercu'); el('bandeau-apercu').hidden = false; dire('bandeau-apercu', '■ ' + APER.BANDEAU); document.title = APER.TITRE_ONGLET;
        ['fichier', 'btn-signaler', 'signal-texte', 'choix-livrable'].forEach(i => { el(i).disabled = true; });
      }
      ['nom', 'prenom', 'pseudo'].forEach(k => { el(k).value = moi[k]; }); dessinerAvatars(); moi.confirme = false;
      relay.sub(relay.tA, 0, ordreRecu, voyant); relay.sub(relay.tS, 0, signalDiapo, voyant); afficher(); relancer(true); return;
    }
    el('vue-joueur').hidden = true; el('vue-tdc').hidden = false; document.title = 'TDC · Jeu 33 Cybersécurité'; dire('bandeau-q', JOUR.titre);
    try { if (!codeTour) throw 0; [PRIVE, CLE] = await Promise.all([ENV.clesPrivees(codeTour, AC.CLES.ENC, AC.CHIFFREMENT.dechiffrer), AC.CHIFFREMENT.dechiffrer(codeTour, AC.ENC)]); }
    catch (e) { sessionStorage.removeItem('c33'); PRIVE = null; return; }     // code absent ou faux : la tour reste fermée
    el('tour-fermee').hidden = true; el('tour-ouverte').hidden = false; el('onglets').hidden = false; el('onglet-test').hidden = !Object.values(JOUR.pages).includes('TEST'); dire('code-seance', sid); el('lien-projection').href = 'projection.html#sid=' + sid;
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist();
    await ouvrirBase(); const trouve = await charger();
    relay.sub(relay.tA, 0, ordreRecu, voyant);
    let aClore = [];
    if (!trouve) {                                                          // autre navigateur : on reprend la partie annoncée par la tour précédente
      await AC.sleep(2000);
      if (etatTour) {
        gen = etatTour.gen; aClore = Object.keys(etatTour.clos);
        if (etatTour.test) { T = Object.assign({ neu: [], rep: new Map() }, etatTour.test, { e: 'ouvert' }); if (etatTour.test.e === 'clos') aClore.push('TEST'); if (await preparerTest()) tirage = TF.tirer(banque, T.g); await garderTest(); }
      } await garderEtat();
    }
    pret = true; horloge = etatTour ? etatTour.ts : 0;
    majTour(); majFichiers(); majSignalements();
    relay.sub(relay.tP, 0, tdcMessage, voyant); relay.sub(relay.tS, 0, signalDiapo, voyant);
    setTimeout(async () => { await file; for (const q of aClore) await (q === 'TEST' ? cloreTest() : clore(q)); publierEtat(true); publierScores(true); }, 2500);
  }
  demarrer();
})();
