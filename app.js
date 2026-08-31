/* ==========================================================
   Cabinet Vétérinaire EL KASTALI
   Générateur de rapports de sérologie
   ----------------------------------------------------------
   Fonctionnement entièrement local : le reçu PDF est lu dans
   le navigateur, les données sont vérifiées par l'utilisateur,
   puis le rapport Word est produit sur le poste. Aucun envoi
   sur internet, aucun enregistrement serveur.
   ========================================================== */

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "assets/lib/pdf.worker.min.js";

const $ = (s) => document.querySelector(s);

/* état de l'application */
const ETAT = {
  puits: [],          // lignes du tableau des puits
  graphique: null,    // image du graphique en dataURL
  graphW: 0,
  graphH: 0,
  nomSource: ""
};

/* ==========================================================
   1. OUTILS DE LECTURE
   ========================================================== */

/* convertit "1 234,5" en nombre ; renvoie null si impossible */
function nombre(txt) {
  if (txt === undefined || txt === null) return null;
  const t = String(txt).replace(/\s/g, "").replace(",", ".");
  const n = parseFloat(t);
  return isNaN(n) ? null : n;
}

/* reconstitue les lignes de texte d'une page PDF à partir des
   positions des fragments : on regroupe par ordonnée, puis on
   trie de gauche à droite. */
function lignesDePage(contenu) {
  const groupes = new Map();
  contenu.items.forEach((it) => {
    if (!it.str || !it.str.trim()) return;
    const y = Math.round(it.transform[5] / 3) * 3;   // tolérance verticale
    if (!groupes.has(y)) groupes.set(y, []);
    groupes.get(y).push({ x: it.transform[4], t: it.str });
  });
  return [...groupes.entries()]
    .sort((a, b) => b[0] - a[0])                      // haut vers bas
    .map(([, frags]) =>
      frags.sort((a, b) => a.x - b.x).map((f) => f.t).join(" ")
           .replace(/\s+/g, " ").trim()
    );
}

/* cherche la valeur qui suit une étiquette sur la même ligne */
function apresEtiquette(lignes, etiquette) {
  const re = new RegExp("^" + etiquette + "\\s+(.+)$", "i");
  for (const l of lignes) {
    const m = l.match(re);
    if (m) return m[1].trim();
  }
  return "";
}

/* ==========================================================
   2. EXTRACTION DU GRAPHIQUE EN HAUTE DÉFINITION
   ----------------------------------------------------------
   L'histogramme est une image intégrée au PDF. On repère sa
   position exacte en parcourant la liste d'opérations de la
   page, puis on découpe cette zone dans un rendu haute
   résolution. On conserve ainsi le graphique d'origine, sans
   le redessiner.
   ========================================================== */

function multiplier(a, b) {
  return [
    a[0] * b[0] + a[2] * b[1],
    a[1] * b[0] + a[3] * b[1],
    a[0] * b[2] + a[2] * b[3],
    a[1] * b[2] + a[3] * b[3],
    a[0] * b[4] + a[2] * b[5] + a[4],
    a[1] * b[4] + a[3] * b[5] + a[5]
  ];
}

async function localiserGraphique(page) {
  const ops = await page.getOperatorList();
  const OPS = pdfjsLib.OPS;
  let ctm = [1, 0, 0, 1, 0, 0];
  const pile = [];
  let meilleur = null;

  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i];
    const args = ops.argsArray[i];
    if (fn === OPS.save) pile.push(ctm.slice());
    else if (fn === OPS.restore) ctm = pile.pop() || ctm;
    else if (fn === OPS.transform) ctm = multiplier(ctm, args);
    else if (fn === OPS.paintImageXObject || fn === OPS.paintJpegXObject ||
             fn === OPS.paintInlineImageXObject) {
      const l = Math.hypot(ctm[0], ctm[1]);
      const h = Math.hypot(ctm[2], ctm[3]);
      // on ne retient que les images de taille significative
      if (l > 120 && h > 60 && (!meilleur || l * h > meilleur.l * meilleur.h)) {
        meilleur = { x: ctm[4], y: ctm[5], l: l, h: h };
      }
    }
  }
  return meilleur;
}

async function extraireGraphique(page) {
  const ECHELLE = 4;                          // ~290 ppp : qualité d'impression
  const vue = page.getViewport({ scale: ECHELLE });
  const toile = document.createElement("canvas");
  toile.width = Math.ceil(vue.width);
  toile.height = Math.ceil(vue.height);
  await page.render({ canvasContext: toile.getContext("2d"), viewport: vue }).promise;

  const zone = await localiserGraphique(page);
  let x, y, l, h;

  if (zone) {
    // coin supérieur gauche de l'image dans le repère de la page rendue
    const pt = vue.convertToViewportPoint(zone.x, zone.y + zone.h);
    const marge = 4 * ECHELLE;
    x = Math.max(0, pt[0] - marge);
    y = Math.max(0, pt[1] - marge);
    l = Math.min(toile.width - x, zone.l * ECHELLE + marge * 2);
    h = Math.min(toile.height - y, zone.h * ECHELLE + marge * 2);
  } else {
    // repli : proportions constatées sur le modèle de l'automate
    x = toile.width * 0.02;
    y = toile.height * 0.09;
    l = toile.width * 0.78;
    h = toile.height * 0.32;
  }

  const coupe = document.createElement("canvas");
  coupe.width = Math.round(l);
  coupe.height = Math.round(h);
  coupe.getContext("2d").drawImage(toile, x, y, l, h, 0, 0, coupe.width, coupe.height);

  ETAT.graphW = coupe.width;
  ETAT.graphH = coupe.height;
  return { image: coupe.toDataURL("image/png"), trouve: !!zone };
}

/* ==========================================================
   3. ANALYSE DU REÇU
   ========================================================== */

async function analyserRecu(fichier) {
  const donnees = new Uint8Array(await fichier.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data: donnees }).promise;

  let lignes = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    lignes = lignes.concat(lignesDePage(await page.getTextContent()));
  }

  const r = {
    reference: "", analyse: "", batiment: "", dateAnalyse: "", age: "",
    commentaire: "", nb: "", moyenne: "", cv: "", sd: "", gmean: "",
    min: "", max: "", tech: "", puits: []
  };

  /* --- identifiant composé : F1110526-AI-B4-AI with Titers --- */
  for (const l of lignes) {
    const m = l.match(/^([A-Z]?\d{5,}[A-Z0-9]*)-([A-Z]{2,4})-B?(\w+)\s*-?\s*(.*)$/i);
    if (m) {
      r.reference = m[1];
      r.analyse = "ELISA " + m[2].toUpperCase();
      r.batiment = m[3].replace(/^B/i, "");
      break;
    }
  }

  /* --- bloc statistique --- */
  r.nb      = apresEtiquette(lignes, "Compteu?r?");
  r.gmean   = apresEtiquette(lignes, "GMean");
  r.moyenne = apresEtiquette(lignes, "Moyenne");
  r.sd      = apresEtiquette(lignes, "SD");
  r.cv      = apresEtiquette(lignes, "%\\s*CV");
  r.min     = apresEtiquette(lignes, "Min");
  r.max     = apresEtiquette(lignes, "Max");
  r.tech    = apresEtiquette(lignes, "Tech");

  // les valeurs peuvent contenir plusieurs colonnes : on garde la première
  ["nb", "gmean", "moyenne", "sd", "cv", "min", "max"].forEach((k) => {
    if (r[k]) r[k] = r[k].split(" ")[0];
  });

  /* --- date d'analyse : première date différente de la date d'impression --- */
  const dates = [];
  lignes.forEach((l) => {
    const m = l.match(/\b(\d{2}\/\d{2}\/\d{4})\b/g);
    if (m) m.forEach((d) => dates.push(d));
  });
  const dateEtiq = apresEtiquette(lignes, "Date");
  const mDate = dateEtiq.match(/\d{2}\/\d{2}\/\d{4}/);
  r.dateAnalyse = mDate ? mDate[0] : (dates[1] || dates[0] || "");

  /* --- ligne « Groupes de titres » : âge et commentaire éventuels --- */
  for (const l of lignes) {
    const m = l.match(/^(.+?)\s+(\d{2}\/\d{2}\/\d{4})\s+(\d+)\s+([\d.,]+)\s+([\d.,]+)\s*(.*)$/);
    if (m && /titers|titre/i.test(m[1])) {
      const reste = m[6].trim().split(/\s{2,}|\s(?=[A-Z]\d)/);
      if (reste.length && /^\d+/.test(reste[0])) r.age = reste[0];
      break;
    }
  }

  /* --- tableau des puits --- */
  lignes.forEach((l) => {
    // contrôle : Nég D1 0,109
    let m = l.match(/^(N[ée]g|Pos)\s+([A-H]\d{1,2})\s+([-\d.,]+)$/i);
    if (m) {
      r.puits.push({ n: m[1], puits: m[2], od: m[3], sp: "", titre: "", groupe: "", res: "" });
      return;
    }
    // échantillon : 1 D3 0,229 0,689 1526 2 Pos
    m = l.match(/^(\d{1,3})\s+([A-H]\d{1,2})\s+([-\d.,]+)\s+([-\d.,]+)\s+(-?\d+)\s+(\d+)\s+(N[ée]g|Pos)$/i);
    if (m) {
      r.puits.push({
        n: m[1], puits: m[2], od: m[3], sp: m[4],
        titre: m[5], groupe: m[6], res: m[7]
      });
    }
  });

  return r;
}

/* ==========================================================
   4. AFFICHAGE DU FORMULAIRE
   ========================================================== */

function remplirFormulaire(r) {
  $("#fRef").value        = r.reference;
  $("#fAnalyse").value    = r.analyse;
  $("#fBatiment").value   = r.batiment;
  $("#fAge").value        = r.age;
  $("#fCommentaire").value = r.commentaire || ("Titres d'anticorps " +
      (r.analyse.replace("ELISA ", "") || ""));
  $("#fNb").value         = r.nb;
  $("#fMoyenne").value    = r.moyenne;
  $("#fCV").value         = r.cv;
  $("#fSD").value         = r.sd;
  $("#fGMean").value      = r.gmean;
  $("#fMin").value        = r.min;
  $("#fMax").value        = r.max;
  $("#fTech").value       = r.tech;

  /* la date reste à saisir : on propose seulement la date d'analyse en aide */
  $("#fDate").value = "";
  $("#aideDate").textContent = r.dateAnalyse
    ? "Date d'analyse relevée sur le reçu : " + r.dateAnalyse + " — champ à renseigner par vos soins."
    : "Aucune date détectée sur le reçu.";

  ETAT.puits = r.puits;
  dessinerPuits();
  majVerdictCV();
}

function dessinerPuits() {
  const corps = $("#tabPuits tbody");
  corps.innerHTML = "";
  ETAT.puits.forEach((p, i) => {
    const tr = document.createElement("tr");
    if (/^(n[ée]g|pos)$/i.test(p.n)) tr.className = "ctrl";
    const champs = ["n", "puits", "od", "sp", "titre", "groupe", "res"];
    champs.forEach((c) => {
      const td = document.createElement("td");
      const inp = document.createElement("input");
      inp.type = "text";
      inp.value = p[c] || "";
      if (c === "res") inp.className = /pos/i.test(p.res) ? "pos" : (p.res ? "neg" : "");
      inp.addEventListener("input", (e) => {
        ETAT.puits[i][c] = e.target.value;
        if (c === "res") {
          e.target.className = /pos/i.test(e.target.value) ? "pos" :
                               (e.target.value ? "neg" : "");
        }
      });
      td.appendChild(inp);
      tr.appendChild(td);
    });
    const tdS = document.createElement("td");
    const bs = document.createElement("button");
    bs.className = "supp"; bs.textContent = "×"; bs.title = "Supprimer la ligne";
    bs.onclick = () => { ETAT.puits.splice(i, 1); dessinerPuits(); };
    tdS.appendChild(bs); tr.appendChild(tdS);
    corps.appendChild(tr);
  });
}

/* interprétation automatique de l'homogénéité, et d'elle seule */
function majVerdictCV() {
  const cv = nombre($("#fCV").value);
  const z = $("#verdictCV");
  if (cv === null) {
    z.className = "verdictCV";
    z.innerHTML = "<b>Coefficient de variation non renseigné</b>" +
      "Saisissez le coefficient de variation pour obtenir la conclusion d'homogénéité.";
    return;
  }
  if (cv > 50) {
    z.className = "verdictCV hetero";
    z.innerHTML = "<b>Population hétérogène</b>Coefficient de variation de " +
      $("#fCV").value + " %, supérieur au seuil de 50 %. La distribution des titres " +
      "n'est pas homogène au sein du lot.";
  } else {
    z.className = "verdictCV homo";
    z.innerHTML = "<b>Population homogène</b>Coefficient de variation de " +
      $("#fCV").value + " %, inférieur ou égal au seuil de 50 %. La distribution " +
      "des titres est homogène au sein du lot.";
  }
}

function texteHomogeneite() {
  const cv = nombre($("#fCV").value);
  if (cv === null) return "";
  return cv > 50
    ? "Population hétérogène : coefficient de variation de " + $("#fCV").value +
      " %, supérieur au seuil de 50 %."
    : "Population homogène : coefficient de variation de " + $("#fCV").value +
      " %, inférieur ou égal au seuil de 50 %.";
}

/* ==========================================================
   5. GÉNÉRATION DU RAPPORT WORD
   ========================================================== */

const BLEU_F = "1F6FB2";
const CIEL   = "4FC3F7";
const NOIR   = "1B2B33";
const ROUGE  = "C0392B";
const VERT   = "2E7D32";
const GRIS   = "5C6B70";

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, BorderStyle, AlignmentType, ImageRun, Header, Footer,
  VerticalAlign, HeadingLevel, PageBreak
} = docx;

const LARGEUR = 9638;          // largeur utile en twips (A4, marges 2 cm)

function txt(t, o) {
  o = o || {};
  return new TextRun({
    text: t === undefined || t === null ? "" : String(t),
    font: o.font || "Calibri",
    size: o.size || 20,                    // demi-points : 20 = 10 pt
    bold: !!o.bold,
    italics: !!o.italics,
    color: o.color || NOIR
  });
}

function par(t, o) {
  o = o || {};
  return new Paragraph({
    alignment: o.align || AlignmentType.LEFT,
    spacing: { before: o.before || 0, after: o.after === undefined ? 40 : o.after },
    children: Array.isArray(t) ? t : [txt(t, o)]
  });
}

function cellule(contenu, o) {
  o = o || {};
  return new TableCell({
    width: { size: o.w || 50, type: WidthType.PERCENTAGE },
    columnSpan: o.span || 1,
    shading: o.fond ? { fill: o.fond } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 110, right: 110 },
    children: Array.isArray(contenu) ? contenu : [par(contenu, o)]
  });
}

function bordures() {
  const b = { style: BorderStyle.SINGLE, size: 4, color: "7FA8BF" };
  return { top: b, bottom: b, left: b, right: b,
           insideHorizontal: b, insideVertical: b };
}

function ligneTitre(texte) {
  return new TableRow({ cantSplit: true,
    children: [cellule(texte, { w: 100, span: 2, fond: CIEL,
      bold: true, align: AlignmentType.CENTER, color: BLEU_F })]
  });
}

function ligneDouble(gauche, droite, gras) {
  return new TableRow({ cantSplit: true,
    children: [
      cellule(gauche, { w: 45, bold: gras !== false }),
      cellule(droite, { w: 55 })
    ]
  });
}

async function chargerLogo() {
  const rep = await fetch("assets/logo.png");
  return new Uint8Array(await rep.arrayBuffer());
}

function dataURLversOctets(d) {
  const b64 = d.split(",")[1];
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function genererWord() {
  const logo = await chargerLogo();
  const v = (id) => $(id).value.trim();

  /* ---------- en-tête de page ---------- */
  const entete = new Header({
    children: [
      new Table({
        width: { size: LARGEUR, type: WidthType.DXA },
        borders: {
          top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE },
          left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE },
          insideHorizontal: { style: BorderStyle.NONE },
          insideVertical: { style: BorderStyle.NONE }
        },
        rows: [new TableRow({ cantSplit: true,
          children: [
            new TableCell({
              width: { size: 40, type: WidthType.PERCENTAGE },
              margins: { top: 0, bottom: 0, left: 0, right: 0 },
              children: [new Paragraph({
                spacing: { after: 0 },
                children: [new ImageRun({
                  data: logo, transformation: { width: 105, height: 105 }
                })]
              })]
            }),
            new TableCell({
              width: { size: 60, type: WidthType.PERCENTAGE },
              verticalAlign: VerticalAlign.TOP,
              margins: { top: 0, bottom: 0, left: 0, right: 0 },
              children: [new Paragraph({
                alignment: AlignmentType.RIGHT,
                spacing: { after: 0 },
                children: [txt("▌BACTÉRIOLOGIE · SÉROLOGIE · PCR",
                  { bold: true, size: 20, color: BLEU_F })]
              })]
            })
          ]
        })]
      }),
      par("", { after: 0 })
    ]
  });

  /* ---------- pied de page ---------- */
  const pied = new Footer({
    children: [new Table({
      width: { size: LARGEUR, type: WidthType.DXA },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: CIEL },
        bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE },
        right: { style: BorderStyle.NONE },
        insideHorizontal: { style: BorderStyle.NONE },
        insideVertical: { style: BorderStyle.NONE }
      },
      rows: [new TableRow({ cantSplit: true,
        children: [
          new TableCell({
            width: { size: 65, type: WidthType.PERCENTAGE },
            margins: { top: 80, bottom: 0, left: 0, right: 0 },
            children: [
              par([txt("Tél. : ", { bold: true, size: 14, color: BLEU_F }),
                   txt("05.23.35.38.64", { size: 14, color: GRIS })], { after: 0 }),
              par([txt("E-mail : ", { bold: true, size: 14, color: BLEU_F }),
                   txt("elkastali@laboratoireveterinaire.com", { size: 14, color: GRIS })], { after: 0 }),
              par([txt("Adresse : ", { bold: true, size: 14, color: BLEU_F }),
                   txt("Avenue Mohammed VI, Imm. J5, RDC, EL JADIDA", { size: 14, color: GRIS })], { after: 0 })
            ]
          }),
          new TableCell({
            width: { size: 35, type: WidthType.PERCENTAGE },
            margins: { top: 80, bottom: 0, left: 0, right: 0 },
            children: [
              par("IF : 40251402", { align: AlignmentType.RIGHT, size: 14, color: BLEU_F, after: 0 }),
              par("ICE : 003290222000001", { align: AlignmentType.RIGHT, size: 14, color: BLEU_F, after: 0 })
            ]
          })
        ]
      })]
    })]
  });

  /* ---------- corps ---------- */
  const corps = [];

  corps.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 90, after: 60 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BLEU_F, space: 8 } },
    children: [txt("RESULTAT DE SEROLOGIE",
      { bold: true, italics: true, size: 30, color: BLEU_F })]
  }));

  corps.push(par("Date : " + v("#fDate"),
    { align: AlignmentType.RIGHT, bold: true, size: 20, before: 140, after: 20 }));
  corps.push(par("Type d'analyse : " + v("#fAnalyse"),
    { align: AlignmentType.RIGHT, bold: true, size: 20, after: 20 }));
  corps.push(par("Référence : " + v("#fRef"),
    { align: AlignmentType.RIGHT, bold: true, size: 20, after: 110 }));

  /* tableau élevage */
  corps.push(new Table({
    width: { size: LARGEUR, type: WidthType.DXA }, borders: bordures(),
    rows: [
      new TableRow({ cantSplit: true, children: [
        cellule("Nom de l'élevage : " + v("#fElevage"), { w: 50, bold: true }),
        cellule("Adresse de l'élevage : " + v("#fAdresse"), { w: 50, bold: true })
      ]}),
      new TableRow({ cantSplit: true, children: [
        cellule("Eleveur : " + v("#fEleveur"), { w: 50, bold: true }),
        cellule("", { w: 50 })
      ]}),
      ligneTitre("Données de l'élevage"),
      new TableRow({ cantSplit: true, children: [
        cellule("Type de production : " + v("#fProduction"), { w: 50, bold: true }),
        cellule("Effectif : " + v("#fEffectif"), { w: 50, bold: true })
      ]})
    ]
  }));
  corps.push(par("", { after: 50 }));

  /* tableau échantillon */
  corps.push(new Table({
    width: { size: LARGEUR, type: WidthType.DXA }, borders: bordures(),
    rows: [
      ligneTitre("Données de l'échantillon"),
      ligneDouble("Référence", v("#fRef")),
      ligneDouble("Bâtiment", v("#fBatiment")),
      ligneDouble("Lot", v("#fLot")),
      ligneDouble("Age", v("#fAge"))
    ]
  }));
  corps.push(par("", { after: 50 }));

  /* tableau résultat */
  corps.push(new Table({
    width: { size: LARGEUR, type: WidthType.DXA }, borders: bordures(),
    rows: [
      ligneTitre("Résultat"),
      ligneDouble("Nombre de sérums", v("#fNb")),
      ligneDouble("Moyenne des titres", v("#fMoyenne")),
      ligneDouble("Coefficient de variation (%)", v("#fCV")),
      ligneDouble("Ecart type", v("#fSD"))
    ]
  }));
  corps.push(par("", { after: 50 }));

  /* graphique */
  if (ETAT.graphique) {
    const largeurMax = 425;                        // pixels a 96 ppp — taille tenant sur la page 1
    const ratio = ETAT.graphH / ETAT.graphW;
    corps.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 40, after: 90 },
      children: [new ImageRun({
        data: dataURLversOctets(ETAT.graphique),
        transformation: { width: largeurMax, height: Math.round(largeurMax * ratio) }
      })]
    }));
  }

  /* commentaire */
  corps.push(new Table({
    width: { size: 5200, type: WidthType.DXA }, borders: bordures(),
    rows: [
      new TableRow({ cantSplit: true, children: [cellule("Commentaire",
        { w: 100, fond: CIEL, bold: true, color: BLEU_F })] }),
      new TableRow({ cantSplit: true, children: [cellule(v("#fCommentaire"), { w: 100 })] })
    ]
  }));

  /* ---------- page 2 : interprétation et détail des puits ---------- */
  corps.push(new Paragraph({
    spacing: { before: 0, after: 0, line: 20, lineRule: "exact" },
    children: [new PageBreak()]
  }));
  /* interprétation */
  const interp = v("#fInterpretation");
  corps.push(new Table({
    width: { size: LARGEUR, type: WidthType.DXA }, borders: bordures(),
    rows: [
      new TableRow({ cantSplit: true, children: [cellule("Interprétation",
        { w: 100, fond: CIEL, bold: true, color: BLEU_F })] }),
      new TableRow({ cantSplit: true, children: [cellule(texteHomogeneite(), { w: 100 })] }),
      new TableRow({ cantSplit: true, children: [cellule(interp || " ", { w: 100 })] })
    ]
  }));

  corps.push(par("Titres d'anticorps — détail par puits",
    { bold: true, size: 22, color: BLEU_F, before: 260, after: 140 }));

  const enTetes = ["Puits", "O.D.", "S/P", "Titre", "Groupe", "Résultat"];
  const lignesTab = [new TableRow({ cantSplit: true,
    tableHeader: true,
    children: [cellule("N°", { w: 10, fond: CIEL, bold: true, color: BLEU_F })]
      .concat(enTetes.map((h) => cellule(h, { w: 15, fond: CIEL, bold: true, color: BLEU_F })))
  })];

  ETAT.puits.forEach((p) => {
    const estCtrl = /^(n[ée]g|pos)$/i.test(p.n);
    const coul = /pos/i.test(p.res) ? ROUGE : (p.res ? VERT : NOIR);
    lignesTab.push(new TableRow({ cantSplit: true,
      children: [
        cellule(p.n,      { w: 10, bold: estCtrl, color: estCtrl ? BLEU_F : NOIR }),
        cellule(p.puits,  { w: 15, bold: true }),
        cellule(p.od,     { w: 15, align: AlignmentType.RIGHT }),
        cellule(p.sp,     { w: 15, align: AlignmentType.RIGHT }),
        cellule(p.titre,  { w: 15, align: AlignmentType.RIGHT }),
        cellule(p.groupe, { w: 15, align: AlignmentType.CENTER }),
        cellule(p.res,    { w: 15, align: AlignmentType.CENTER, bold: true, color: coul })
      ]
    }));
  });

  corps.push(new Table({
    width: { size: LARGEUR, type: WidthType.DXA },
    borders: bordures(),
    rows: lignesTab
  }));

  /* ---------- assemblage ---------- */
  const doc = new Document({
    creator: "Cabinet Vétérinaire EL KASTALI",
    title: "Résultat de sérologie " + v("#fRef"),
    styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },              // A4
          margin: { top: 1700, right: 1134, bottom: 1400, left: 1134 }
        }
      },
      headers: { default: entete },
      footers: { default: pied },
      children: corps
    }]
  });

  const blob = await Packer.toBlob(doc);
  const nom = "Resultat_de_serologie_" + (v("#fRef") || "sans_reference") + ".docx";
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = nom;
  a.click();
  URL.revokeObjectURL(a.href);
  return nom;
}

/* ==========================================================
   6. NAVIGATION ET ÉVÉNEMENTS
   ========================================================== */

function allerVue(n) {
  [1, 2, 3].forEach((i) => { $("#vue" + i).hidden = (i !== n); });
  document.querySelectorAll(".et").forEach((e) => {
    const k = +e.dataset.et;
    e.classList.toggle("actif", k === n);
    e.classList.toggle("fait", k < n);
  });
  window.scrollTo({ top: 0, behavior: "smooth" });
}

async function traiterFichier(f) {
  const etat = $("#etatImport");
  if (!f) return;
  if (!/\.pdf$/i.test(f.name)) {
    etat.className = "dEtat err";
    etat.textContent = "Format non reconnu : déposez le PDF produit par l'automate.";
    return;
  }
  etat.className = "dEtat";
  etat.textContent = "Lecture du reçu en cours…";
  ETAT.nomSource = f.name;

  try {
    const r = await analyserRecu(f);

    // graphique en haute définition, depuis la première page
    const donnees = new Uint8Array(await f.arrayBuffer());
    const pdf = await pdfjsLib.getDocument({ data: donnees }).promise;
    const g = await extraireGraphique(await pdf.getPage(1));
    ETAT.graphique = g.image;
    $("#apercuGraph").innerHTML = '<img src="' + g.image + '" alt="Histogramme des groupes de titres">';
    $("#aideGraph").textContent = g.trouve
      ? "Graphique repéré et découpé dans le reçu à environ 290 points par pouce."
      : "Position exacte non détectée : découpe approximative. Vérifiez l'aperçu ci-dessus.";

    remplirFormulaire(r);

    const manque = [];
    if (!r.puits.length) manque.push("aucune ligne de puits n'a été reconnue");
    if (!r.reference) manque.push("la référence n'a pas été identifiée");
    if (!r.cv) manque.push("le coefficient de variation est absent");
    const band = $("#bandAlerte");
    if (manque.length) {
      band.hidden = false;
      band.innerHTML = "<b>Extraction partielle.</b> " + manque.join(", ") +
        ". Complétez ou corrigez les champs concernés avant de générer le rapport.";
    } else {
      band.hidden = true;
    }

    etat.className = "dEtat ok";
    etat.textContent = "Reçu lu : " + r.puits.length + " lignes de puits extraites.";
    allerVue(2);
  } catch (e) {
    console.error(e);
    etat.className = "dEtat err";
    etat.textContent = "Lecture impossible : " + e.message;
  }
}

/* --- zone de dépôt --- */
const depot = $("#depot");
["dragenter", "dragover"].forEach((ev) =>
  depot.addEventListener(ev, (e) => { e.preventDefault(); depot.classList.add("survol"); }));
["dragleave", "drop"].forEach((ev) =>
  depot.addEventListener(ev, (e) => { e.preventDefault(); depot.classList.remove("survol"); }));
depot.addEventListener("drop", (e) => traiterFichier(e.dataTransfer.files[0]));
depot.addEventListener("click", (e) => { if (e.target === depot) $("#fichier").click(); });
$("#btnParcourir").addEventListener("click", () => $("#fichier").click());
$("#fichier").addEventListener("change", (e) => traiterFichier(e.target.files[0]));

/* --- recalcul du verdict à la saisie --- */
$("#fCV").addEventListener("input", majVerdictCV);

/* --- ajout de ligne --- */
$("#btnLigne").addEventListener("click", () => {
  ETAT.puits.push({ n: "", puits: "", od: "", sp: "", titre: "", groupe: "", res: "" });
  dessinerPuits();
});

/* --- navigation --- */
$("#btnRetour").addEventListener("click", () => allerVue(1));
$("#btnRevoir").addEventListener("click", () => allerVue(2));
$("#btnNouveau").addEventListener("click", () => {
  $("#fichier").value = "";
  $("#etatImport").textContent = "";
  allerVue(1);
});

/* --- génération --- */
$("#btnGenerer").addEventListener("click", async () => {
  const b = $("#btnGenerer");
  b.disabled = true;
  b.textContent = "Génération en cours…";
  try {
    const nom = await genererWord();
    $("#nomFichier").textContent = nom;
    allerVue(3);
  } catch (e) {
    console.error(e);
    alert("La génération a échoué : " + e.message);
  } finally {
    b.disabled = false;
    b.textContent = "Générer le rapport Word";
  }
});
