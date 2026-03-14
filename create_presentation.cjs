const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");

function imgToBase64(imgPath) {
  if (!fs.existsSync(imgPath)) {
    console.log(`Warning: ${imgPath} not found`);
    return null;
  }
  const ext = path.extname(imgPath).toLowerCase().replace('.', '');
  const mime = ext === 'jpg' || ext === 'jpeg' ? 'jpeg' : ext;
  const data = fs.readFileSync(imgPath);
  return `image/${mime};base64,${data.toString('base64')}`;
}

const C = {
  navy: "0D1B2A",
  teal: "1B8A8F",
  tealLight: "2BBFC5",
  accent: "F4A261",
  white: "FFFFFF",
  offWhite: "F5F7FA",
  lightGray: "E8ECF0",
  darkGray: "4A5568",
  midGray: "718096",
  textDark: "1A202C",
};

const pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.title = 'Mélange Granulaire dans les Tambours Rotatifs';

const baseImgPath = '/kaggle/working/doc_DEM/images';

// SLIDE 1 — Title
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.transition = { type: "fade", duration: 0.5 };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.teal }, line: { color: C.teal } });
  
  s.addShape(pres.shapes.OVAL, {
    x: 7.2, y: -1.2, w: 4.5, h: 4.5,
    fill: { color: C.teal, transparency: 85 }, line: { color: C.teal, transparency: 85 }
  });

  const imgs = [
    imgToBase64(path.join(baseImgPath, 'mellmann/mellmann_p15_15.png')),
    imgToBase64(path.join(baseImgPath, 'doucet/doucet_p3_3.jpeg')),
    imgToBase64(path.join(baseImgPath, 'tjakra/tjakra_p3_3.jpeg')),
    imgToBase64(path.join(baseImgPath, 'zhou/zhou_p3_4.jpeg')),
  ];
  const imgW = 2.1, imgH = 1.35;
  imgs.forEach((img, i) => {
    if (img) {
      s.addImage({ data: img, x: 0.3 + i * 2.4, y: 3.95, w: imgW, h: imgH, sizing: { type: 'cover', w: imgW, h: imgH } });
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0.3 + i * 2.4, y: 3.95, w: imgW, h: imgH,
        fill: { color: C.navy, transparency: 40 }, line: { color: C.navy, transparency: 40 }
      });
    }
  });

  const title = s.addText("Mélange Granulaire dans\nles Tambours Rotatifs", {
    x: 0.35, y: 0.55, w: 7.8, h: 1.9,
    fontSize: 34, bold: true, color: C.white, fontFace: "Calibri", valign: "top", align: "left", margin: 0
  });
  title.animate = { "fade-in": { delay: 0.3, duration: 0.8 } };

  const subtitle = s.addText("Revue de quatre articles scientifiques : régimes d'écoulement,\nmodèles de Markov et méthodes de prédiction", {
    x: 0.35, y: 2.5, w: 8.5, h: 0.9,
    fontSize: 14, color: C.tealLight, fontFace: "Calibri", valign: "top", align: "left", margin: 0
  });
  subtitle.animate = { "fade-in": { delay: 0.8, duration: 0.8 } };

  const authors = s.addText("Mellmann (2001)  ·  Doucet et al. (2008)  ·  Tjakra et al. (2013)  ·  Zhou (2023)", {
    x: 0.35, y: 3.55, w: 9, h: 0.35,
    fontSize: 10, color: C.accent, fontFace: "Calibri", valign: "middle", align: "left", margin: 0
  });
  authors.animate = { "fade-in": { delay: 1.2, duration: 0.8 } };
}

// SLIDE 2 — Plan
{
  const s = pres.addSlide();
  s.background = { color: C.offWhite };
  s.transition = { type: "push", duration: 0.5, direction: "left" };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy }, line: { color: C.navy } });
  s.addText("Plan de la présentation", {
    x: 0.4, y: 0, w: 9, h: 0.75,
    fontSize: 22, bold: true, color: C.white, fontFace: "Calibri", valign: "middle", margin: 0
  });

  const cards = [
    { n: "01", title: "Mellmann (2001)", sub: "Régimes de mouvement transversal" },
    { n: "02", title: "Doucet et al. (2008)", sub: "Modélisation DEM–Markov stationnaire" },
    { n: "03", title: "Tjakra et al. (2013)", sub: "Dynamique collective & analyse spectrale" },
    { n: "04", title: "Zhou (2023)", sub: "Interpolation HI-MCM & prédiction rapide" },
  ];

  cards.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.4 + col * 4.6;
    const y = 1.0 + row * 2.1;

    const card = s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.2, h: 1.75,
      fill: { color: C.white }, line: { color: C.lightGray, pt: 1 },
      shadow: { type: "outer", color: "000000", blur: 8, offset: 2, angle: 135, opacity: 0.08 }
    });
    card.animate = { "wipe": { delay: 0.2 + i * 0.15, duration: 0.5, direction: "left" } };
    
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.12, h: 1.75, fill: { color: C.teal }, line: { color: C.teal } });
    
    const n = s.addText(c.n, { x: x + 0.2, y: y + 0.2, w: 0.55, h: 0.6, fontSize: 28, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
    n.animate = { "fade-in": { delay: 0.4 + i * 0.15, duration: 0.5 } };
    
    const t = s.addText(c.title, { x: x + 0.22, y: y + 0.72, w: 3.85, h: 0.42, fontSize: 13, bold: true, color: C.textDark, fontFace: "Calibri", margin: 0 });
    t.animate = { "fade-in": { delay: 0.5 + i * 0.15, duration: 0.5 } };
    
    const sub = s.addText(c.sub, { x: x + 0.22, y: y + 1.15, w: 3.85, h: 0.45, fontSize: 10.5, color: C.midGray, fontFace: "Calibri", margin: 0 });
    sub.animate = { "fade-in": { delay: 0.6 + i * 0.15, duration: 0.5 } };
  });

  const footer = s.addText("Fil conducteur : du comportement physique vers la prédiction computationnelle efficace", {
    x: 0.4, y: 5.05, w: 9.2, h: 0.35, fontSize: 10, italic: true,
    color: C.midGray, fontFace: "Calibri", align: "center", margin: 0
  });
  footer.animate = { "fade-in": { delay: 1.2, duration: 0.8 } };
}

// SLIDE 3 — Mellmann intro
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.transition = { type: "push", duration: 0.5, direction: "right" };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.teal }, line: { color: C.teal } });

  const n = s.addText("01", { x: 0.35, y: 0.6, w: 1.2, h: 1, fontSize: 56, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
  n.animate = { "fly-in": { delay: 0.2, duration: 0.6, direction: "left" } };

  const title = s.addText("Mellmann (2001)", { x: 0.35, y: 1.55, w: 9, h: 0.55, fontSize: 28, bold: true, color: C.white, fontFace: "Calibri", margin: 0 });
  title.animate = { "fade-in": { delay: 0.4, duration: 0.6 } };

  const sub = s.addText("Régimes de mouvement transversal des solides\ndans les cylindres rotatifs", {
    x: 0.35, y: 2.15, w: 8.5, h: 0.85, fontSize: 15, color: C.tealLight, fontFace: "Calibri", margin: 0
  });
  sub.animate = { "fade-in": { delay: 0.6, duration: 0.6 } };

  const ref = s.addText("Powder Technology, 118 (2001) 251–270", {
    x: 0.35, y: 3.1, w: 8, h: 0.35, fontSize: 11, italic: true, color: C.midGray, fontFace: "Calibri", margin: 0
  });
  ref.animate = { "fade-in": { delay: 0.8, duration: 0.6 } };

  const img = imgToBase64(path.join(baseImgPath, 'mellmann/mellmann_p15_15.png'));
  if (img) {
    const image = s.addImage({ data: img, x: 5.8, y: 0.8, w: 3.9, h: 4.3, sizing: { type: 'contain', w: 3.9, h: 4.3 } });
    image.animate = { "fly-in": { delay: 0.5, duration: 0.8, direction: "right" } };
  }
}

// SLIDE 4 — Mellmann content
{
  const s = pres.addSlide();
  s.background = { color: C.offWhite };
  s.transition = { type: "fade", duration: 0.5 };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy }, line: { color: C.navy } });
  const header = s.addText("Mellmann (2001) — Formes de mouvement et transitions", {
    x: 0.35, y: 0, w: 9.3, h: 0.75, fontSize: 18, bold: true, color: C.white, fontFace: "Calibri", valign: "middle", margin: 0
  });
  header.animate = { "fade-in": { delay: 0.1, duration: 0.4 } };

  const points = [
    { h: "Contexte & Objectif", t: "La conception des fours rotatifs nécessite de prédire le mouvement transversal des solides. L'article propose des modèles mathématiques pour identifier les transitions entre 7 régimes." },
    { h: "7 Régimes de mouvement", t: "Glissement, poussée, effondrement, roulement, cascading, cataracting, centrifugation. Classés en 3 familles : glissement, cascading et cataracting." },
    { h: "Paramètres clés", t: "Nombre de Froude (Fr), taux de remplissage (f), coefficient de frottement mural (μw), rapport d/D, angles de repos statique et dynamique." },
    { h: "Résultat principal", t: "Le Diagramme de Comportement du Lit (Bed Behavior Diagram) permet d'estimer le régime à partir des caractéristiques mesurées des particules." },
  ];

  points.forEach((p, i) => {
    const y = 0.95 + i * 1.12;
    const box = s.addShape(pres.shapes.RECTANGLE, {
      x: 0.35, y, w: 5.5, h: 1.0,
      fill: { color: C.white }, line: { color: C.lightGray, pt: 1 },
      shadow: { type: "outer", color: "000000", blur: 5, offset: 1, angle: 135, opacity: 0.06 }
    });
    box.animate = { "wipe": { delay: 0.2 + i * 0.2, duration: 0.5, direction: "left" } };
    
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 0.1, h: 1.0, fill: { color: C.teal }, line: { color: C.teal } });
    
    const h = s.addText(p.h, { x: 0.55, y: y + 0.06, w: 5.15, h: 0.28, fontSize: 11, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
    h.animate = { "fade-in": { delay: 0.4 + i * 0.2, duration: 0.4 } };
    
    const t = s.addText(p.t, { x: 0.55, y: y + 0.35, w: 5.15, h: 0.6, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", margin: 0 });
    t.animate = { "fade-in": { delay: 0.5 + i * 0.2, duration: 0.4 } };
  });

  const img = imgToBase64(path.join(baseImgPath, 'mellmann/mellmann_p9_7.png'));
  if (img) {
    const image = s.addImage({ data: img, x: 6.15, y: 0.9, w: 3.5, h: 4.4, sizing: { type: 'contain', w: 3.5, h: 4.4 } });
    image.animate = { "fly-in": { delay: 0.3, duration: 0.6, direction: "right" } };
  }
  const fig = s.addText("Fig. Transition rolling–cascading", {
    x: 6.15, y: 5.2, w: 3.5, h: 0.3, fontSize: 7.5, italic: true, color: C.midGray, fontFace: "Calibri", align: "center", margin: 0
  });
  fig.animate = { "fade-in": { delay: 1.0, duration: 0.5 } };
}

// SLIDE 5 — Doucet intro
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.transition = { type: "push", duration: 0.5, direction: "right" };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.teal }, line: { color: C.teal } });

  const n = s.addText("02", { x: 0.35, y: 0.6, w: 1.2, h: 1, fontSize: 56, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
  n.animate = { "fly-in": { delay: 0.2, duration: 0.6, direction: "left" } };

  const title = s.addText("Doucet et al. (2008)", { x: 0.35, y: 1.55, w: 9, h: 0.55, fontSize: 28, bold: true, color: C.white, fontFace: "Calibri", margin: 0 });
  title.animate = { "fade-in": { delay: 0.4, duration: 0.6 } };

  const sub = s.addText("Modélisation du mélange de particules monodisperses\npar un processus de Markov stationnaire basé sur DEM", {
    x: 0.35, y: 2.15, w: 8.5, h: 0.85, fontSize: 15, color: C.tealLight, fontFace: "Calibri", margin: 0
  });
  sub.animate = { "fade-in": { delay: 0.6, duration: 0.6 } };

  const ref = s.addText("Computers and Chemical Engineering, 32 (2008) 1342–1349", {
    x: 0.35, y: 3.1, w: 8, h: 0.35, fontSize: 11, italic: true, color: C.midGray, fontFace: "Calibri", margin: 0
  });
  ref.animate = { "fade-in": { delay: 0.8, duration: 0.6 } };

  const img = imgToBase64(path.join(baseImgPath, 'doucet/doucet_p3_3.jpeg'));
  if (img) {
    const image = s.addImage({ data: img, x: 5.8, y: 0.8, w: 3.9, h: 4.3, sizing: { type: 'contain', w: 3.9, h: 4.3 } });
    image.animate = { "fly-in": { delay: 0.5, duration: 0.8, direction: "right" } };
  }
}

// SLIDE 6 — Doucet content
{
  const s = pres.addSlide();
  s.background = { color: C.offWhite };
  s.transition = { type: "fade", duration: 0.5 };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy }, line: { color: C.navy } });
  const header = s.addText("Doucet et al. (2008) — DEM-MPM : une approche multidimensionnelle", {
    x: 0.35, y: 0, w: 9.3, h: 0.75, fontSize: 18, bold: true, color: C.white, fontFace: "Calibri", valign: "middle", margin: 0
  });
  header.animate = { "fade-in": { delay: 0.1, duration: 0.4 } };

  const points = [
    { h: "Problème adjoint", t: "Les simulations DEM sont précises mais très coûteuses en calcul pour des systèmes industriels réalistes. L'article propose une alternative légère." },
    { h: "Méthode DEM–MPM", t: "Un modèle de Markov stationnaire multidimensionnel est construit directement à partir des données DEM (maillage tétraédrique non-structuré, N états)." },
    { h: "Validité stationnaire", t: "Si les mesures de l'état du système sont précises, le processus peut être considéré comme stationnaire et l'opérateur de Markov donne une bonne approximation de la dynamique." },
    { h: "Performance", t: "DEM-MPM simule 48 000 particules en 1–10 min (vs ~1h pour DEM). La courbe RSD prédite suit fidèlement les données DEM." },
  ];

  points.forEach((p, i) => {
    const y = 0.95 + i * 1.12;
    const box = s.addShape(pres.shapes.RECTANGLE, {
      x: 0.35, y, w: 5.5, h: 1.0,
      fill: { color: C.white }, line: { color: C.lightGray, pt: 1 },
      shadow: { type: "outer", color: "000000", blur: 5, offset: 1, angle: 135, opacity: 0.06 }
    });
    box.animate = { "wipe": { delay: 0.2 + i * 0.2, duration: 0.5, direction: "left" } };
    
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 0.1, h: 1.0, fill: { color: C.teal }, line: { color: C.teal } });
    
    const h = s.addText(p.h, { x: 0.55, y: y + 0.06, w: 5.15, h: 0.28, fontSize: 11, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
    h.animate = { "fade-in": { delay: 0.4 + i * 0.2, duration: 0.4 } };
    
    const t = s.addText(p.t, { x: 0.55, y: y + 0.35, w: 5.15, h: 0.6, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", margin: 0 });
    t.animate = { "fade-in": { delay: 0.5 + i * 0.2, duration: 0.4 } };
  });

  const img = imgToBase64(path.join(baseImgPath, 'doucet/doucet_p5_6.jpeg'));
  if (img) {
    const image = s.addImage({ data: img, x: 6.15, y: 0.9, w: 3.5, h: 4.4, sizing: { type: 'contain', w: 3.5, h: 4.4 } });
    image.animate = { "fly-in": { delay: 0.3, duration: 0.6, direction: "right" } };
  }
  const fig = s.addText("Fig. Courbes RSD comparant DEM et DEM-MPM", {
    x: 6.15, y: 5.2, w: 3.5, h: 0.3, fontSize: 7.5, italic: true, color: C.midGray, fontFace: "Calibri", align: "center", margin: 0
  });
  fig.animate = { "fade-in": { delay: 1.0, duration: 0.5 } };
}

// SLIDE 7 — Tjakra intro
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.transition = { type: "push", duration: 0.5, direction: "right" };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.teal }, line: { color: C.teal } });

  const n = s.addText("03", { x: 0.35, y: 0.6, w: 1.2, h: 1, fontSize: 56, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
  n.animate = { "fly-in": { delay: 0.2, duration: 0.6, direction: "left" } };

  const title = s.addText("Tjakra et al. (2013)", { x: 0.35, y: 1.55, w: 9, h: 0.55, fontSize: 28, bold: true, color: C.white, fontFace: "Calibri", margin: 0 });
  title.animate = { "fade-in": { delay: 0.4, duration: 0.6 } };

  const sub = s.addText("Analyse de la dynamique collective des systèmes particulaires\nmodélisés par chaînes de Markov", {
    x: 0.35, y: 2.15, w: 8.5, h: 0.85, fontSize: 15, color: C.tealLight, fontFace: "Calibri", margin: 0
  });
  sub.animate = { "fade-in": { delay: 0.6, duration: 0.6 } };

  const ref = s.addText("Powder Technology, 235 (2013) 228–237", {
    x: 0.35, y: 3.1, w: 8, h: 0.35, fontSize: 11, italic: true, color: C.midGray, fontFace: "Calibri", margin: 0
  });
  ref.animate = { "fade-in": { delay: 0.8, duration: 0.6 } };

  const img = imgToBase64(path.join(baseImgPath, 'tjakra/tjakra_p3_3.jpeg'));
  if (img) {
    const image = s.addImage({ data: img, x: 5.8, y: 0.8, w: 3.9, h: 4.3, sizing: { type: 'contain', w: 3.9, h: 4.3 } });
    image.animate = { "fly-in": { delay: 0.5, duration: 0.8, direction: "right" } };
  }
}

// SLIDE 8 — Tjakra content
{
  const s = pres.addSlide();
  s.background = { color: C.offWhite };
  s.transition = { type: "fade", duration: 0.5 };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy }, line: { color: C.navy } });
  const header = s.addText("Tjakra et al. (2013) — Eigenvaleurs, SVD et modes dynamiques", {
    x: 0.35, y: 0, w: 9.3, h: 0.75, fontSize: 18, bold: true, color: C.white, fontFace: "Calibri", valign: "middle", margin: 0
  });
  header.animate = { "fade-in": { delay: 0.1, duration: 0.4 } };

  const points = [
    { h: "Objectif", t: "Développer des mesures quantitatives de la dynamique collective à partir de l'opérateur de chaîne de Markov, construit via DEM sur un tambour rotatif horizontal." },
    { h: "Analyse des valeurs propres", t: "Les modes dynamiques (oscillations, fréquences) sont extraits. Un CDI (Collective Dynamics Index) quantifie le comportement oscillatoire global." },
    { h: "SVD", t: "La SVD de (P–I) révèle la distribution spatiale des mouvements dominants. Les vecteurs singuliers identifient les zones d'activité maximale." },
    { h: "Lien régimes", t: "Les CDIs obtenus sont en accord avec la classification qualitative des régimes (roulement, cascading, cataracting, centrifugation)." },
  ];

  points.forEach((p, i) => {
    const y = 0.95 + i * 1.12;
    const box = s.addShape(pres.shapes.RECTANGLE, {
      x: 0.35, y, w: 5.5, h: 1.0,
      fill: { color: C.white }, line: { color: C.lightGray, pt: 1 },
      shadow: { type: "outer", color: "000000", blur: 5, offset: 1, angle: 135, opacity: 0.06 }
    });
    box.animate = { "wipe": { delay: 0.2 + i * 0.2, duration: 0.5, direction: "left" } };
    
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 0.1, h: 1.0, fill: { color: C.teal }, line: { color: C.teal } });
    
    const h = s.addText(p.h, { x: 0.55, y: y + 0.06, w: 5.15, h: 0.28, fontSize: 11, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
    h.animate = { "fade-in": { delay: 0.4 + i * 0.2, duration: 0.4 } };
    
    const t = s.addText(p.t, { x: 0.55, y: y + 0.35, w: 5.15, h: 0.6, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", margin: 0 });
    t.animate = { "fade-in": { delay: 0.5 + i * 0.2, duration: 0.4 } };
  });

  const img = imgToBase64(path.join(baseImgPath, 'tjakra/tjakra_p9_4.jpeg'));
  if (img) {
    const image = s.addImage({ data: img, x: 6.15, y: 0.9, w: 3.5, h: 4.4, sizing: { type: 'contain', w: 3.5, h: 4.4 } });
    image.animate = { "fly-in": { delay: 0.3, duration: 0.6, direction: "right" } };
  }
  const fig = s.addText("Fig. Distribution des valeurs propres", {
    x: 6.15, y: 5.2, w: 3.5, h: 0.3, fontSize: 7.5, italic: true, color: C.midGray, fontFace: "Calibri", align: "center", margin: 0
  });
  fig.animate = { "fade-in": { delay: 1.0, duration: 0.5 } };
}

// SLIDE 9 — Zhou intro
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.transition = { type: "push", duration: 0.5, direction: "right" };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.teal }, line: { color: C.teal } });

  const n = s.addText("04", { x: 0.35, y: 0.6, w: 1.2, h: 1, fontSize: 56, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
  n.animate = { "fly-in": { delay: 0.2, duration: 0.6, direction: "left" } };

  const title = s.addText("Zhou (2023)", { x: 0.35, y: 1.55, w: 9, h: 0.55, fontSize: 28, bold: true, color: C.white, fontFace: "Calibri", margin: 0 });
  title.animate = { "fade-in": { delay: 0.4, duration: 0.6 } };

  const sub = s.addText("Méthode HI-MCM : prédiction rapide du mélange granulaire\nsous différentes vitesses de rotation", {
    x: 0.35, y: 2.15, w: 8.5, h: 0.85, fontSize: 15, color: C.tealLight, fontFace: "Calibri", margin: 0
  });
  sub.animate = { "fade-in": { delay: 0.6, duration: 0.6 } };

  const ref = s.addText("Powder Technology, 386 (2023) 40–50", {
    x: 0.35, y: 3.1, w: 8, h: 0.35, fontSize: 11, italic: true, color: C.midGray, fontFace: "Calibri", margin: 0
  });
  ref.animate = { "fade-in": { delay: 0.8, duration: 0.6 } };

  const img = imgToBase64(path.join(baseImgPath, 'zhou/zhou_p3_4.jpeg'));
  if (img) {
    const image = s.addImage({ data: img, x: 5.8, y: 0.8, w: 3.9, h: 4.3, sizing: { type: 'contain', w: 3.9, h: 4.3 } });
    image.animate = { "fly-in": { delay: 0.5, duration: 0.8, direction: "right" } };
  }
}

// SLIDE 10 — Zhou content
{
  const s = pres.addSlide();
  s.background = { color: C.offWhite };
  s.transition = { type: "fade", duration: 0.5 };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy }, line: { color: C.navy } });
  const header = s.addText("Zhou (2023) — Interpolation de Hermite appliquée aux opérateurs de Markov", {
    x: 0.35, y: 0, w: 9.3, h: 0.75, fontSize: 18, bold: true, color: C.white, fontFace: "Calibri", valign: "middle", margin: 0
  });
  header.animate = { "fade-in": { delay: 0.1, duration: 0.4 } };

  const points = [
    { h: "Problème adjoint", t: "Les modèles DEM et Markov existants ne peuvent prédire le mélange qu'aux vitesses de rotation déjà simulées. Tout changement nécessite une nouvelle simulation coûteuse." },
    { h: "Méthode HI-MCM", t: "L'interpolation de Hermite est appliquée sur les opérateurs de Markov construits pour 6 vitesses connues, permettant de déduire l'opérateur pour toute vitesse intermédiaire." },
    { h: "Précision", t: "Les distributions spatiales et courbes RSD prédites par HI-MCM s'accordent bien avec DEM. La méthode est robuste aux variations du paramètre learning time step." },
    { h: "Gain computationnel", t: "Pour n = 12,34 rpm : DEM = 553 min, DEM-MCM = 182 min, HI-MCM = 88 s. Soit moins de 1% du temps de DEM." },
  ];

  points.forEach((p, i) => {
    const y = 0.95 + i * 1.12;
    const box = s.addShape(pres.shapes.RECTANGLE, {
      x: 0.35, y, w: 5.5, h: 1.0,
      fill: { color: C.white }, line: { color: C.lightGray, pt: 1 },
      shadow: { type: "outer", color: "000000", blur: 5, offset: 1, angle: 135, opacity: 0.06 }
    });
    box.animate = { "wipe": { delay: 0.2 + i * 0.2, duration: 0.5, direction: "left" } };
    
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 0.1, h: 1.0, fill: { color: C.teal }, line: { color: C.teal } });
    
    const h = s.addText(p.h, { x: 0.55, y: y + 0.06, w: 5.15, h: 0.28, fontSize: 11, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
    h.animate = { "fade-in": { delay: 0.4 + i * 0.2, duration: 0.4 } };
    
    const t = s.addText(p.t, { x: 0.55, y: y + 0.35, w: 5.15, h: 0.6, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", margin: 0 });
    t.animate = { "fade-in": { delay: 0.5 + i * 0.2, duration: 0.4 } };
  });

  const img = imgToBase64(path.join(baseImgPath, 'zhou/zhou_p6_9.jpeg'));
  if (img) {
    const image = s.addImage({ data: img, x: 6.15, y: 0.9, w: 3.5, h: 4.4, sizing: { type: 'contain', w: 3.5, h: 4.4 } });
    image.animate = { "fly-in": { delay: 0.3, duration: 0.6, direction: "right" } };
  }
  const fig = s.addText("Fig. Schéma de la méthode HI-MCM", {
    x: 6.15, y: 5.2, w: 3.5, h: 0.3, fontSize: 7.5, italic: true, color: C.midGray, fontFace: "Calibri", align: "center", margin: 0
  });
  fig.animate = { "fade-in": { delay: 1.0, duration: 0.5 } };
}

// SLIDE 11 — Synthèse comparative
{
  const s = pres.addSlide();
  s.background = { color: C.offWhite };
  s.transition = { type: "push", duration: 0.5, direction: "left" };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy }, line: { color: C.navy } });
  const header = s.addText("Synthèse comparative des quatre articles", {
    x: 0.35, y: 0, w: 9.3, h: 0.75, fontSize: 22, bold: true, color: C.white, fontFace: "Calibri", valign: "middle", margin: 0
  });
  header.animate = { "fade-in": { delay: 0.1, duration: 0.5 } };

  const headers = ["Article", "Approche", "Outil principal", "Contribution clé"];
  const colW = [2.0, 2.2, 2.1, 3.5];
  const colX = [0.1, 2.12, 4.34, 6.46];
  const headerH = 0.45;
  const headerY = 0.9;

  colX.forEach((x, i) => {
    const h = s.addShape(pres.shapes.RECTANGLE, { x, y: headerY, w: colW[i], h: headerH, fill: { color: C.navy }, line: { color: C.navy } });
    h.animate = { "wipe": { delay: 0.2 + i * 0.1, duration: 0.4, direction: "left" } };
    s.addText(headers[i], { x, y: headerY, w: colW[i], h: headerH, fontSize: 10, bold: true, color: C.white, fontFace: "Calibri", align: "center", valign: "middle", margin: 0 });
  });

  const rows = [
    { cells: ["Mellmann (2001)", "Analytique / expérimentale", "Modèles physiques", "Bed Behavior Diagram — 7 régimes de mouvement classifiés"] },
    { cells: ["Doucet et al. (2008)", "Stochastique stationnaire", "DEM + Markov", "DEM-MPM : 48k particules simulées 60× plus vite que DEM"] },
    { cells: ["Tjakra et al. (2013)", "Spectrale / algébrique", "Eigenvaleurs & SVD", "CDI quantifie dynamique collective ; lien régimes ↔ spectre"] },
    { cells: ["Zhou (2023)", "Interpolation & prédiction", "DEM + Markov + Hermite", "HI-MCM : prédiction à < 1% du coût DEM, vitesses variables"] },
  ];

  rows.forEach((row, ri) => {
    const y = headerY + headerH + ri * 0.98;
    const bg = ri % 2 === 0 ? C.white : "F0F4F8";
    colX.forEach((x, ci) => {
      const cell = s.addShape(pres.shapes.RECTANGLE, { x, y, w: colW[ci], h: 0.95, fill: { color: bg }, line: { color: C.lightGray, pt: 0.5 } });
      cell.animate = { "fade-in": { delay: 0.6 + ri * 0.15, duration: 0.3 } };
      if (ci === 0) {
        s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h: 0.95, fill: { color: C.teal }, line: { color: C.teal } });
      }
      s.addText(row.cells[ci], {
        x: ci === 0 ? x + 0.12 : x + 0.08, y, w: ci === 0 ? colW[ci] - 0.12 : colW[ci] - 0.08, h: 0.95,
        fontSize: ci === 0 ? 9.5 : 8.5, bold: ci === 0, color: ci === 0 ? C.teal : C.darkGray,
        fontFace: "Calibri", valign: "middle", margin: 0
      });
    });
  });

  const footer = s.addText("Évolution chronologique : physique → stochastique → spectral → interpolation prédictive", {
    x: 0.35, y: 5.1, w: 9.3, h: 0.35, fontSize: 9.5, italic: true, color: C.midGray, fontFace: "Calibri", align: "center", margin: 0
  });
  footer.animate = { "fade-in": { delay: 1.4, duration: 0.6 } };
}

// SLIDE 12 — Conclusion
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.transition = { type: "fade", duration: 0.8 };
  
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.teal }, line: { color: C.teal } });

  const title = s.addText("Conclusion", {
    x: 0.35, y: 0.35, w: 9, h: 0.65, fontSize: 30, bold: true, color: C.white, fontFace: "Calibri", margin: 0
  });
  title.animate = { "fade-in": { delay: 0.2, duration: 0.6 } };

  const takeaways = [
    { icon: "①", text: "Mellmann (2001) pose les fondations physiques : 7 régimes de mouvement, modèles de transition et le Bed Behavior Diagram restent une référence." },
    { icon: "②", text: "Doucet et al. (2008) franchit le cap vers la modélisation stochastique : DEM–MPM réduit dramatiquement le coût de simulation." },
    { icon: "③", text: "Tjakra et al. (2013) va plus loin en quantifiant la dynamique collective : eigenvaleurs et SVD permettent une classification automatique des régimes." },
    { icon: "④", text: "Zhou (2023) apporte la solution industrielle : HI-MCM prédit le mélange à toute vitesse en moins de 2 minutes, ouvrant la voie au contrôle en ligne." },
  ];

  takeaways.forEach((t, i) => {
    const y = 1.15 + i * 1.05;
    const icon = s.addText(t.icon, { x: 0.35, y, w: 0.5, h: 0.85, fontSize: 22, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
    icon.animate = { "fly-in": { delay: 0.3 + i * 0.2, duration: 0.5, direction: "left" } };
    
    const text = s.addText(t.text, { x: 0.85, y: y + 0.05, w: 8.8, h: 0.8, fontSize: 12, color: "D0DFF0", fontFace: "Calibri", margin: 0 });
    text.animate = { "fade-in": { delay: 0.4 + i * 0.2, duration: 0.5 } };
  });

  const footerBox = s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.25, w: 10, h: 0.375, fill: { color: C.teal }, line: { color: C.teal } });
  footerBox.animate = { "wipe": { delay: 1.2, duration: 0.5, direction: "left" } };
  
  const footer = s.addText("De la physique à la prédiction — une progression cohérente vers l'efficacité computationnelle", {
    x: 0.35, y: 5.25, w: 9.3, h: 0.375, fontSize: 10, italic: true, color: C.white, fontFace: "Calibri", valign: "middle", align: "center", margin: 0
  });
  footer.animate = { "fade-in": { delay: 1.4, duration: 0.6 } };
}

// Write file
pres.writeFile({ fileName: "/kaggle/working/DEM_Presentation/presentation.pptx" }).then(() => {
  console.log("Done: /kaggle/working/DEM_Presentation/presentation.pptx");
}).catch(err => { console.error(err); process.exit(1); });
