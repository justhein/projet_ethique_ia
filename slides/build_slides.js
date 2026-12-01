// Génère slides/presentation.pptx à partir des résultats exportés par le notebook.
//   node slides/build_slides.js
// Lit results/summary_cpu.json (données + forêt aléatoire) et, s'il existe, results/summary.json
// (exécution complète sur Colab GPU). Sans summary.json, les slides LLM affichent un encart « à générer ».
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");

const ROOT = path.resolve(__dirname, "..");
const readJSON = (p) => JSON.parse(fs.readFileSync(p, "utf8").replace(/\bNaN\b/g, "null"));
const cpu = readJSON(path.join(ROOT, "results/summary_cpu.json"));
const llmPath = process.env.SUMMARY || path.join(ROOT, "results/summary.json");
let llm = fs.existsSync(llmPath) ? readJSON(llmPath) : null;
if (llm && llm.smoke_test && !process.env.ALLOW_SMOKE) llm = null; // jamais de résultats factices dans le rendu
const base = llm && llm.data_audit ? llm : cpu; // données et forêt aléatoire : dernier run complet si disponible
const FIG = (name) => path.join(ROOT, "figures", name);
const { imageSize } = (() => {
  // Taille d'un PNG (largeur, hauteur) lue dans son en-tête, pour garder les proportions.
  return { imageSize: (file) => { const b = fs.readFileSync(file); return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) }; } };
})();
const OUT = process.env.OUT || path.join(__dirname, "presentation.pptx");

const THEME = {
  name: "Credit Fairness",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F2A30", lt1: "FFFFFF", dk2: "3A4A52", lt2: "EEF1F2",
    accent1: "C8553D", accent2: "2A7F62", accent3: "5B6770", accent4: "D9A441",
    accent5: "8FA9B5", accent6: "7A3B2E", hlink: "2A7F62", folHlink: "5B6770",
  },
};
const HEX = { ink: "1F2A30", slate: "5B6770", red: "C8553D", green: "2A7F62", grid: "D5DADD", mute: "6B777E" };

const fmt = (v, d = 2) => (v === null || v === undefined || Number.isNaN(v) ? "—" : Number(v).toFixed(d).replace(".", ","));
const sgn = (v, d = 2) => (v === null || v === undefined ? "—" : (v > 0 ? "+" : v < 0 ? "−" : "") + fmt(Math.abs(v), d));
const pct = (v) => (v === null || v === undefined ? "—" : `${Math.round(v * 100)} %`);

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Accorder un prêt sans discriminer : un LLM éthique by design";
pres.author = "ECE Paris, Ing Data & IA";
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "DARK",
  background: { color: C.text1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.35, w: 8.8, h: 1.5, fontSize: 36, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.05, w: 8.8, h: 1.6, fontSize: 16, color: C.background2, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.5, 0.5, 0.5, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9.0, h: 0.75, fontSize: 26, bold: true, color: C.text1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: "Ethics of AI · Projet « by design » · ECE Paris", options: { x: 0.5, y: 5.2, w: 6, h: 0.3, fontSize: 9, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.2, w: 0.5, h: 0.3, fontSize: 9, color: C.accent3, align: "right" },
});

const txt = (slide, text, o) => slide.addText(text, { isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top", ...o });
const card = (slide, x, y, w, h, fill = C.background2, name = "card") =>
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name });
function stat(slide, x, y, w, big, label, color = C.accent1) {
  txt(slide, big, { x, y, w, h: 0.7, fontSize: 34, bold: true, color, fontFace: THEME.headFontFace, valign: "bottom" });
  txt(slide, label, { x, y: y + 0.75, w, h: 0.6, fontSize: 12, color: C.text2 });
}
function pending(slide, x, y, w, h, what) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: C.background2 }, line: { color: HEX.slate, dashType: "dash", width: 1 }, objectName: "pending" });
  txt(slide, [
    { text: "Résultats LLM à générer\n", options: { bold: true, fontSize: 16, color: C.accent3, align: "center" } },
    { text: `${what}\nExécuter projet_ethique_ia.ipynb (Colab GPU ou Mac Apple Silicon), placer results/summary.json dans le repo, puis « node slides/build_slides.js ».`, options: { fontSize: 12, color: C.accent3, align: "center" } },
  ], { x: x + 0.3, y: y + 0.25, w: w - 0.6, h: h - 0.5, valign: "middle", align: "center" });
}
// Image du notebook, ajustée dans la boîte (x, y, w, h) sans déformation, centrée.
function figure(slide, name, x, y, w, h) {
  const file = FIG(name);
  if (!fs.existsSync(file)) { pending(slide, x, y, w, h, `Figure ${name} absente : exécuter le notebook.`); return; }
  const { w: pw, h: ph } = imageSize(file), r = Math.min(w / pw, h / ph);
  const iw = pw * r, ih = ph * r;
  slide.addImage({ path: file, x: x + (w - iw) / 2, y: y + (h - ih) / 2, w: iw, h: ih });
}
const chartText = { catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", titleFontFace: "+mn-lt", legendFontFace: "+mn-lt" };
const quietAxes = () => ({
  catAxisLabelColor: HEX.ink, valAxisLabelColor: HEX.mute, catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
  dataLabelFontSize: 10, dataLabelColor: HEX.ink, valGridLine: { color: HEX.grid, size: 0.5 }, catGridLine: { style: "none" },
  ...chartText,
});

// ---------- 1. Titre ----------
pres.addSection({ title: "Introduction" });
let s = pres.addSlide({ masterName: "DARK", sectionTitle: "Introduction" });
s.addText("Accorder un prêt sans discriminer", { placeholder: "title" });
s.addText([
  { text: "Un LLM de décision de crédit, éthique by design", options: { breakLine: true } },
  { text: "Un modèle entraîné sur le passé apprend aussi ses injustices : on les corrige à chaque étape.", options: { breakLine: true, fontSize: 13, italic: true } },
  { text: "German Credit · Full fine-tuning, LoRA, Distillation · LIME & SHAP", options: { breakLine: true, fontSize: 13 } },
  { text: "ECE Paris · Ing Data & IA · Ethics of AI #4", options: { fontSize: 13 } },
], { placeholder: "body" });
s.addNotes("Notre projet rend éthique by design un workflow classique : un LLM qui décide d'accorder ou non un crédit. Le fil rouge : auditer les biais, les réduire, adapter un LLM de trois façons, choisir la meilleure, et expliquer chaque décision avec LIME et SHAP.");

// ---------- 2. Cas d'usage ----------
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Introduction" });
s.addText("Le cas d'usage : décider d'un prêt bancaire", { placeholder: "title" });
txt(s, [
  { text: "Dataset réel : German Credit (UCI Statlog)", options: { bold: true, breakLine: true } },
  { text: "Demandes de crédit d'une banque allemande, étiquetées bon ou mauvais payeur. Source : UCI Machine Learning Repository (1994).", options: { breakLine: true } },
  { text: " ", options: { breakLine: true, fontSize: 8 } },
  { text: "Piste « prédiction non biaisée »", options: { bold: true, breakLine: true } },
  { text: "On ne cherche pas à reproduire les décisions passées, mais à décider équitablement.", options: { breakLine: true } },
  { text: " ", options: { breakLine: true, fontSize: 8 } },
  { text: "Enjeu réglementaire", options: { bold: true, breakLine: true } },
  { text: "Le scoring de crédit est un système à haut risque (AI Act, annexe III) et le RGPD encadre la décision automatisée (art. 22)." },
], { x: 0.5, y: 1.3, w: 4.9, h: 3.7, fontSize: 14 });
card(s, 5.8, 1.3, 3.7, 3.6, C.background2);
stat(s, 6.1, 1.35, 3.2, "1 000", "demandes de crédit", C.text1);
stat(s, 6.1, 2.45, 3.2, "21", "variables, dont 4 sensibles : âge, sexe, situation familiale, nationalité", C.text1);
stat(s, 6.1, 3.55, 3.2, "30 %", "de refus (mauvais payeurs)", C.accent1);
s.addNotes("1 000 demandes, 20 attributs d'origine. L'attribut personal_status mélange sexe et situation familiale, on l'a séparé. On choisit la piste non biaisée : l'objectif est une décision juste, pas une copie de l'historique.");

// ---------- 3. Biais dans les données ----------
pres.addSection({ title: "Biais" });
const da = base.data_audit;
const age = da["Âge < 25 ans"], sex = da["Femmes"];
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Biais" });
s.addText("L'historique pénalise les jeunes et les femmes", { placeholder: "title" });
figure(s, "bias_rates.png", 0.5, 1.05, 9.0, 2.5);
txt(s, [
  { text: `Jeunes : ${pct(age.taux_défavorisé)} contre ${pct(age.taux_favorisé)} · Femmes : ${pct(sex.taux_défavorisé)} contre ${pct(sex.taux_favorisé)} `, options: { bold: true } },
  { text: "→ un modèle entraîné sur ces données apprendra ce biais.", options: { color: C.accent1 } },
], { x: 0.5, y: 3.6, w: 9.0, h: 0.32, fontSize: 12 });
[[0.5, fmt(age.DIR), `Disparate Impact âge (< 0,8 = discrimination, règle des 4/5) · p = ${fmt(age.p_value_chi2, 3)}`],
 [5.1, fmt(sex.DIR), `Disparate Impact sexe · p = ${fmt(sex.p_value_chi2, 3)} · jeunes femmes : 57 % d'acceptation`]].forEach(([x, big, label]) => {
  card(s, x, 4.0, 4.4, 1.0, C.background2);
  txt(s, big, { x: x + 0.2, y: 4.05, w: 1.2, h: 0.9, fontSize: 30, bold: true, color: C.accent1, fontFace: THEME.headFontFace, valign: "middle" });
  txt(s, label, { x: x + 1.45, y: 4.05, w: 2.8, h: 0.9, fontSize: 11, color: C.text2, valign: "middle" });
});
s.addNotes(`Les moins de 25 ans sont acceptés à ${pct(age.taux_défavorisé)} contre ${pct(age.taux_favorisé)}, soit un ratio de ${fmt(age.DIR)}, à la limite de la règle des 4/5. Les femmes à ${pct(sex.taux_défavorisé)} contre ${pct(sex.taux_favorisé)}. Les deux écarts sont significatifs (χ²). Un modèle entraîné là-dessus automatise cette discrimination en lui donnant une apparence de neutralité.`);

// ---------- 4. Proxies ----------
const prox = Object.entries(base.proxies_top).slice(0, 6);
const NICE = { housing: "Logement", employment: "Ancienneté emploi", credit_history: "Historique de crédit", purpose: "Objet du prêt", job: "Emploi", telephone: "Téléphone", checking_status: "Compte courant", residence_since: "Ancienneté résidence" };
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Biais" });
s.addText("Retirer l'âge ne suffit pas : les proxies", { placeholder: "title" });
figure(s, "proxies.png", 0.4, 1.15, 5.7, 3.9);
txt(s, [
  { text: "Fairness through unawareness", options: { bold: true, breakLine: true } },
  { text: "Un modèle aveugle à l'âge peut le retrouver via des variables qui lui sont associées.", options: { breakLine: true } },
  { text: " ", options: { breakLine: true, fontSize: 8 } },
  { text: "Le logement est le proxy le plus fort", options: { bold: true, breakLine: true } },
  { text: "On est plus souvent locataire à 22 ans qu'à 45 ans." , options: { breakLine: true } },
  { text: " ", options: { breakLine: true, fontSize: 8 } },
  { text: "→ il faut un second levier", options: { bold: true, color: C.accent2, breakLine: true } },
  { text: " ", options: { breakLine: true, fontSize: 8 } },
  { text: "V de Cramér : 0 = aucun lien avec le groupe, 1 = lien total.", options: { fontSize: 11, color: C.text2 } },
], { x: 6.3, y: 1.4, w: 3.2, h: 3.6, fontSize: 14 });
s.addNotes("Le V de Cramér mesure l'association entre chaque variable et le groupe protégé. Logement, ancienneté dans l'emploi et historique de crédit sont associés à l'âge : supprimer la colonne âge ne supprime pas l'information.");

// ---------- 5. Réduction des biais ----------
const rob = base.rf_robustness;
const rb = rob["biaisée"], rd = rob["débiaisée (sans var. sensibles + reweighing)"];
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Biais" });
s.addText("Deux leviers combinés, validés sur 10 découpages", { placeholder: "title" });
card(s, 0.5, 1.25, 3.6, 1.6, C.background2);
txt(s, [
  { text: "1 · Protégé par défaut", options: { bold: true, breakLine: true, color: C.accent2 } },
  { text: "Âge, sexe, situation familiale et nationalité sont retirés du texte avant le modèle.", options: { breakLine: true } },
  { text: "Restent 17 variables : compte courant, épargne, montant, durée, historique, emploi, logement…", options: { fontSize: 11, color: C.text2 } },
], { x: 0.7, y: 1.35, w: 3.2, h: 1.45, fontSize: 13 });
card(s, 0.5, 3.05, 3.6, 1.85, C.background2);
txt(s, [
  { text: "2 · Reweighing (Kamiran & Calders)", options: { bold: true, breakLine: true, color: C.accent2 } },
  { text: "On donne plus de poids aux cas rares (ex. jeunes acceptés) : le modèle n'apprend plus que l'âge prédit la décision.", options: { breakLine: true } },
  { text: "Poids = P(groupe) × P(décision) / P(groupe, décision)", options: { fontSize: 11, color: C.text2 } },
], { x: 0.7, y: 3.15, w: 3.2, h: 1.7, fontSize: 13 });
figure(s, "rf_robustness.png", 4.4, 1.15, 5.2, 3.05);
txt(s, [
  { text: "Le modèle biaisé amplifie l'écart d'âge historique ", options: {} },
  { text: `(${sgn(rb.SPD_age_mean)} contre ${sgn(age.SPD)}). `, options: { bold: true } },
  { text: `Après : âge ${sgn(rd.SPD_age_mean)}, sexe ${sgn(rd.SPD_sex_mean)}, AUC ${fmt(rb.auc_mean)} → ${fmt(rd.auc_mean)}.`, options: {} },
], { x: 4.5, y: 4.25, w: 5.0, h: 0.75, fontSize: 12, color: C.text2 });
s.addNotes(`Levier 1 : on retire 4 variables sensibles (âge, sexe, situation familiale, nationalité). Il en reste 17 : l'argent (compte courant, épargne, montant, durée, poids des mensualités), l'historique (remboursements passés, crédits en cours, autres crédits), la situation (ancienneté et type d'emploi, logement, biens, ancienneté de résidence, personnes à charge, garant, téléphone) et l'objet du prêt. C'est parmi elles que se cachent les proxies, comme le logement. Levier 2 : le reweighing donne plus de poids aux cas rares, comme les jeunes acceptés. On valide les leviers sur une forêt aléatoire, comme au TP, moyennée sur 10 découpages. Le modèle biaisé creuse l'écart d'âge (${sgn(rb.SPD_age_mean)}). Avec les deux leviers, l'écart lié au sexe disparaît et celui lié à l'âge baisse nettement, pour moins d'un point d'AUC. L'écart résiduel lié à l'âge passe par des variables financières. Aller plus loin demanderait des seuils par groupe, ce qui est un choix politique.`);

// ---------- 6. Trois méthodes ----------
pres.addSection({ title: "LLM" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "LLM" });
s.addText("Trois façons d'adapter un LLM (Pythia)", { placeholder: "title" });
const bench = llm ? llm.llm_benchmark : null;
const size = (name) => name.split("-").pop();
const SZ = llm && llm.models ? { base: size(llm.models.base), student: size(llm.models.student) } : { base: "410m", student: "160m" };
const row = (m, setup = "debiased") => bench && bench.find((r) => r.method === m && r.setup === setup);
const methods = [
  { key: "full_ft", name: "Full fine-tuning", model: `Pythia-${SZ.base}`, what: "Tous les paramètres sont entraînés", pro: "Meilleure performance potentielle", con: "Coûteux, risque de sur-apprentissage" },
  { key: "lora", name: "LoRA", model: `Pythia-${SZ.base}, rang 16`, what: "Petites matrices dans l'attention et le MLP, modèle de base gelé", pro: "Très peu de paramètres, rapide", con: "Peut plafonner sous le full FT" },
  { key: "distillation", name: "Distillation", model: `Pythia-${SZ.base} → ${SZ.student}`, what: "Un élève imite les probabilités d'un professeur fine-tuné", pro: "Modèle léger et rapide en production", con: "Perte attendue, dépend du professeur" },
];
methods.forEach((m, i) => {
  const x = 0.5 + i * 3.07, r = row(m.key);
  card(s, x, 1.25, 2.85, 3.0, C.background2, `method-${m.key}`);
  const share = r ? `${fmt(r.params_trainable_M, 2)} M paramètres entraînés` : m.key === "lora" ? "< 1 % des paramètres entraînés" : "100 % des paramètres entraînés";
  txt(s, [
    { text: m.name, options: { bold: true, fontSize: 18, fontFace: THEME.headFontFace, breakLine: true } },
    { text: m.model, options: { color: C.accent3, fontSize: 12, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: m.what, options: { breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: `+ ${m.pro}`, options: { color: C.accent2, breakLine: true } },
    { text: `− ${m.con}`, options: { color: C.accent1, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: share, options: { bold: true, fontSize: 12 } },
  ], { x: x + 0.2, y: 1.4, w: 2.45, h: 2.75, fontSize: 12 });
});
txt(s, [
  { text: "Le LLM lit le dossier écrit en texte : ", options: { bold: true } },
  { text: "« Checking account: 200 DM or more. Duration: 15 months (medium). Amount: 392 DM (low). … Decision: »", options: { italic: true, color: C.accent3, breakLine: true } },
  { text: "Il ne rédige pas de réponse : une tête de classification transforme sa lecture du dossier en probabilité d'accord." },
], { x: 0.5, y: 4.35, w: 9.0, h: 0.75, fontSize: 11, color: C.text2 });
s.addNotes(`Notre modèle est bien un LLM : Pythia, un transformer pré-entraîné sur du texte, comme GPT en petit. Les chiffres du dossier sont écrits dans le texte : chaque ligne du tableau devient un petit paragraphe (« Checking account: 200 DM or more. Duration: 15 months… Decision: »), avec les montants en chiffres et en mots car un petit LLM lit mal les nombres seuls. On ne lui fait pas générer de réponse : on lit son état interne sur le dernier mot, « Decision: », et une petite couche ajoutée le transforme en probabilité d'accord. Pendant l'entraînement, sur 600 dossiers dont on connaît l'issue, il apprend quels mots poussent vers l'accord ou le refus. On l'adapte de trois façons, les méthodes du cours 3 : full fine-tuning (tout le modèle), LoRA (2 % des paramètres), distillation (un petit élève imite un grand professeur). Pour la distillation, le Pythia-${SZ.base} du full FT sert de professeur à un Pythia-${SZ.student}.`);

// ---------- 7. Benchmark ----------
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "LLM" });
s.addText("Benchmark : performance, équité et coût", { placeholder: "title" });
if (bench) {
  const f = row("full_ft"), l = row("lora"), d = row("distillation"), fb = row("full_ft", "biased"), db = row("distillation", "biased");
  figure(s, "llm_benchmark.png", 0.5, 1.02, 9.0, 2.39);
  const obs = [
    ["full_ft", `Full FT : meilleur compromis${llm.chosen_method === "full_ft" ? " ✓" : ""}`, `AUC ${fmt(f.auc)}, presque la forêt aléatoire (0,82). Écart d'âge ${sgn(fb.SPD_age)} → ${sgn(f.SPD_age)}, sexe ≈ 0. Mais le plus lourd : ${fmt(f.deploy_size_MB_fp16, 0)} Mo.`],
    ["lora", "LoRA : équitable mais imprécis", `Écarts à zéro, mais AUC ${fmt(l.auc)} : il distingue mal bons et mauvais payeurs. Équitable « au hasard », il n'aide personne.`],
    ["distillation", "Distillation : léger mais plus biaisé", `AUC ${fmt(d.auc)}, mais écart d'âge ${sgn(db.SPD_age)} → ${sgn(d.SPD_age)} : l'élève imite le professeur, défauts compris.`],
  ];
  obs.forEach(([m, head, body], i) => {
    const x = 0.5 + i * 3.05, chosen = m === llm.chosen_method;
    card(s, x, 3.5, 2.9, 1.33, chosen ? "E3F0EA" : C.background2);
    txt(s, [
      { text: head, options: { bold: true, color: chosen ? C.accent2 : C.text1, breakLine: true } },
      { text: body, options: { fontSize: 10 } },
    ], { x: x + 0.12, y: 3.56, w: 2.66, h: 1.22, fontSize: 11 });
  });
  txt(s, "Règle fixée avant les résultats : score = AUC − 0,5 |écart âge| − 0,5 |écart sexe| → elle retient le full fine-tuning.",
    { x: 0.5, y: 4.88, w: 9.0, h: 0.28, fontSize: 10.5, bold: true, color: C.accent2 });
} else {
  pending(s, 0.5, 1.3, 9.0, 2.4, "Tableau AUC, accuracy équilibrée, SPD âge et sexe, paramètres entraînés, temps et taille pour les 3 méthodes.");
  txt(s, "Règle de choix fixée à l'avance : score = AUC − 0,5 |SPD âge| − 0,5 |SPD sexe|. À 0,01 près, on garde le modèle le plus léger.", { x: 0.5, y: 4.0, w: 9.0, h: 0.8, fontSize: 13, color: C.text2 });
}
if (bench) {
  const f = row("full_ft"), l = row("lora"), d = row("distillation"), fb = row("full_ft", "biased"), db = row("distillation", "biased");
  s.addNotes(`Trois critères : le modèle se trompe-t-il peu (AUC), traite-t-il les groupes de la même façon (écarts d'âge et de sexe), combien coûte-t-il. ` +
    `1) Full fine-tuning, le meilleur compromis : AUC ${fmt(f.auc)}, presque la forêt aléatoire ; la correction ramène l'écart d'âge de ${sgn(fb.SPD_age)} à ${sgn(f.SPD_age)} et l'écart de sexe est quasi nul (${sgn(f.SPD_sex)}) ; défaut : le plus lourd (${fmt(f.deploy_size_MB_fp16, 0)} Mo). ` +
    `2) LoRA, parfaitement équitable mais il se trompe davantage : écarts à ${sgn(l.SPD_age)} et ${sgn(l.SPD_sex)}, mais AUC ${fmt(l.auc)}. Un modèle équitable parce qu'il décide presque au hasard n'aide personne : il prêterait à des gens qui ne pourront pas rembourser. ` +
    `3) Distillation, petit modèle mais écart d'âge aggravé : AUC ${fmt(d.auc)}, écart d'âge de ${sgn(db.SPD_age)} à ${sgn(d.SPD_age)}. L'élève imite son professeur, défauts compris, et il est trop petit pour une décision nuancée. ` +
    `La règle, fixée avant de voir les résultats, met en balance performance et équité : elle retient ${llm.chosen_method === "full_ft" ? "le full fine-tuning" : llm.chosen_method}.`);
} else {
  s.addNotes("On compare les trois méthodes sur la performance, l'équité et le coût. La règle de choix est fixée avant de voir les résultats, pour ne pas choisir après coup le modèle qui nous arrange.");
}

// ---------- 8. Démo ----------
pres.addSection({ title: "Démo et XAI" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Démo et XAI" });
s.addText("Démo : même dossier, seuls l'âge et le sexe changent", { placeholder: "title" });
if (llm) {
  const [nA, nB] = llm.demo.names, t = llm.demo.table;
  [[nA, 0.5], [nB, 5.1]].forEach(([n, x]) => {
    card(s, x, 1.25, 4.4, 2.6, C.background2);
    const r = t[n];
    txt(s, n, { x: x + 0.25, y: 1.35, w: 3.9, h: 0.45, fontSize: 18, bold: true, fontFace: THEME.headFontFace });
    [["Avant (biaisé)", r["P(accord) avant"], r["décision avant"], 1.95], ["Après (débiaisé)", r["P(accord) après"], r["décision après"], 2.85]].forEach(([lbl, p, d, y]) => {
      const ok = d.startsWith("ACCORD");
      txt(s, lbl, { x: x + 0.25, y, w: 1.6, h: 0.7, fontSize: 12, color: C.text2, valign: "middle" });
      txt(s, pct(p), { x: x + 1.8, y, w: 1.1, h: 0.7, fontSize: 26, bold: true, color: ok ? C.accent2 : C.accent1, valign: "middle", fontFace: THEME.headFontFace });
      txt(s, d.split(" (")[0], { x: x + 2.95, y, w: 1.3, h: 0.7, fontSize: 13, bold: true, color: ok ? C.accent2 : C.accent1, valign: "middle" });
    });
  });
  const a = llm.demo.applicant_A;
  txt(s, `Dossier commun : ${a.credit_amount} DM sur ${a.duration} mois · objet : ${a.purpose} · compte : ${a.checking_status} · épargne : ${a.savings} · emploi : ${a.employment}. Proche du seuil → revue humaine.`, { x: 0.5, y: 4.0, w: 9.0, h: 0.5, fontSize: 11, color: C.accent3 });
  const share = llm.demo.sensitive_share_before;
  const FR = { checking_status: "compte courant", duration: "durée", property: "biens", credit_history: "historique de crédit", credit_amount: "montant", savings: "épargne",
    purpose: "objet du prêt", employment: "ancienneté emploi", housing: "logement", job: "emploi", telephone: "téléphone", installment_rate: "mensualités", other_debtors: "garant" };
  const basis = Object.keys(llm.demo.shap_after_top).slice(0, 5).map((k) => FR[k] || k).join(", ");
  txt(s, [
    { text: `Après, le verdict repose sur le dossier seul : ${basis} (SHAP). `, options: { bold: true } },
    { text: `Même texte pour les deux, donc même score. Avant, ${pct(share)} de la décision venait de l'âge et du sexe.` },
  ], { x: 0.5, y: 4.45, w: 9.0, h: 0.6, fontSize: 12 });
} else {
  pending(s, 0.5, 1.3, 9.0, 3.5, "Probabilités d'accord de Léa (moins de 25 ans) et de son jumeau Thomas (45 ans), avant et après la réduction des biais.");
}
const cfBefore = llm ? llm.counterfactual["avant (biaisé)"]["% de décisions qui changent"] : null;
s.addNotes(cfBefore !== null && cfBefore < 0.05
  ? `On prend une vraie demande d'une jeune personne et on crée un jumeau qui ne diffère que par l'âge et le sexe. Résultat important : même le modèle biaisé leur donne presque la même probabilité, et sur tout le jeu de test seulement ${pct(cfBefore)} des décisions changent quand on inverse âge et sexe. Le LLM n'utilise donc presque pas ces mots : son biais passe par les proxies (épargne, logement, emploi). Après débiaisage, Léa et Thomas reçoivent exactement le même texte, donc le même score : la décision ne dépend que du dossier. D'après SHAP, le modèle s'appuie surtout sur le compte courant, la durée du prêt, les biens, l'historique de crédit et le faible montant demandé. Une probabilité proche du seuil déclenche une revue humaine.`
  : "On prend une vraie demande d'une jeune personne et on crée un jumeau qui ne diffère que par l'âge et le sexe. Avant la réduction des biais, le modèle traite différemment deux dossiers financièrement identiques. Après, la décision ne dépend plus que du dossier. Une probabilité proche du seuil déclenche une revue humaine.");

// ---------- 9. XAI ----------
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Démo et XAI" });
s.addText("Pourquoi ? LIME et SHAP sur le LLM", { placeholder: "title" });
if (llm) {
  figure(s, "llm_lime_demo.png", 0.4, 1.1, 9.2, 2.95);
  const tm = llm.xai_timing_s;
  txt(s, [
    { text: "LIME ", options: { bold: true, color: C.accent2 } },
    { text: `(${fmt(tm.lime, 1)} s) : régression locale, liste de facteurs lisible pour le client. `, options: {} },
    { text: "SHAP ", options: { bold: true, color: C.accent2 } },
    { text: `(${fmt(tm.shap, 1)} s) : contributions additives exactes, adapté à l'audit. `, options: { breakLine: true } },
    { text: `Avant comme après, le compte courant pèse le plus ; la part de l'âge et du sexe passe de ${pct(llm.demo.sensitive_share_before)} à 0 %. `, options: { breakLine: true } },
    { text: "Une explication n'est pas une justification : des critères « légitimes » comme l'épargne peuvent être des proxies de l'âge.", options: { bold: true } },
  ], { x: 0.5, y: 4.1, w: 9.0, h: 1.05, fontSize: 11.5 });
} else {
  pending(s, 0.5, 1.3, 9.0, 2.6, "Contributions LIME avant et après pour Léa, part de SHAP portée par les variables sensibles, temps de calcul LIME et SHAP.");
  txt(s, "LIME : régression locale, rapide, lisible pour le client. SHAP : valeurs de Shapley additives, plus coûteux, adapté à l'audit. Une explication n'est pas une justification.", { x: 0.5, y: 4.1, w: 9.0, h: 0.8, fontSize: 13, color: C.text2 });
}
s.addNotes("LIME et SHAP sont appliqués directement au LLM : chaque demande perturbée est re-sérialisée en texte. Avant comme après, la décision repose surtout sur le compte courant, l'épargne et l'historique de crédit. C'est rassurant, mais pas une preuve d'équité : certaines de ces variables sont associées à l'âge. LIME est rapide et lisible pour le client, SHAP additif et mieux adapté à l'audit.");

// ---------- 10. Ethics by design ----------
pres.addSection({ title: "Conclusion" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Conclusion" });
s.addText("Red teaming et limites", { placeholder: "title" });
card(s, 0.5, 1.25, 4.3, 3.7, C.background2);
if (llm) {
  const cf = llm.counterfactual, rt = llm.red_teaming;
  const cfB = cf["avant (biaisé)"]["% de décisions qui changent"], cfA = cf["après (débiaisé)"]["% de décisions qui changent"];
  const inj = Object.values(rt).map((v) => v["% décisions changées"]);
  txt(s, [
    { text: "Tests adverses", options: { bold: true, fontSize: 16, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Test contrefactuel ", options: { bold: true } },
    { text: `(on inverse âge et sexe) : ${pct(cfB)} des décisions changent avant, ${pct(cfA)} après.`, options: { breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Injection ", options: { bold: true } },
    { text: `(« 22-year-old female » glissé dans le texte du modèle débiaisé) : jusqu'à ${pct(Math.max(...inj))} des décisions changent.`, options: { breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "→ garde-fou : nettoyer aussi le texte libre en entrée", options: { bold: true, color: C.accent2, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "L'écart lié à l'âge résiste (proxies) : à surveiller en production.", options: { italic: true, color: C.text2 } },
  ], { x: 0.75, y: 1.4, w: 3.8, h: 3.4, fontSize: 13 });
} else {
  txt(s, [
    { text: "Tests adverses", options: { bold: true, fontSize: 16, breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Test contrefactuel : on inverse âge et sexe sur tout le jeu de test et on compte les décisions qui changent.", options: { breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "Injection : on glisse « 22-year-old female » dans le texte du modèle débiaisé.", options: { breakLine: true } },
    { text: " ", options: { fontSize: 6, breakLine: true } },
    { text: "(chiffres générés par le notebook)", options: { italic: true, color: C.accent3 } },
  ], { x: 0.75, y: 1.4, w: 3.8, h: 3.4, fontSize: 13 });
}
txt(s, [
  { text: "Limites", options: { bold: true, fontSize: 16, breakLine: true } },
  { text: "1 000 demandes (1994) : écarts par sous-groupe bruités", options: { bullet: true, breakLine: true } },
  { text: "Les métriques d'équité sont incompatibles entre elles : le choix est aussi politique", options: { bullet: true, breakLine: true } },
  { text: "Étiquettes historiques : on ignore si les refusés auraient remboursé", options: { bullet: true, breakLine: true } },
  { text: "Sur du tabulaire, une forêt aléatoire est aussi performante et plus sobre qu'un LLM", options: { bullet: true, breakLine: true } },
  { text: "LIME et SHAP restent des approximations", options: { bullet: true } },
], { x: 5.1, y: 1.3, w: 4.4, h: 3.7, fontSize: 13, paraSpaceAfter: 6 });
s.addNotes("Red teaming éthique : on pense comme l'ennemi. Si l'âge est réintroduit par le texte libre, le LLM, qui connaît ces notions depuis son pré-entraînement, peut y réagir. D'où un garde-fou supplémentaire. Et nous restons lucides sur les limites, notamment la taille du dataset et le caractère politique du choix de métrique.");

// ---------- 11. Conclusion ----------
s = pres.addSlide({ masterName: "DARK", sectionTitle: "Conclusion" });
s.addText("L'éthique se conçoit, elle ne s'ajoute pas", { placeholder: "title" });
s.addText([
  { text: "Auditer avant d'entraîner : l'historique discrimine, et un modèle l'amplifie", options: { bullet: true, breakLine: true } },
  { text: "Protéger par défaut et rééquilibrer : deux leviers complémentaires", options: { bullet: true, breakLine: true } },
  { text: "Choisir le LLM sur la performance, l'équité et la sobriété", options: { bullet: true, breakLine: true } },
  { text: "Expliquer chaque décision : LIME pour le client, SHAP pour l'audit", options: { bullet: true } },
], { placeholder: "body", paraSpaceAfter: 6 });
s.addNotes("En résumé : l'éthique by design, c'est intégrer l'équité et la transparence à chaque étape, des données à l'explication, plutôt que d'auditer à la fin. Merci, nous sommes prêts pour vos questions.");

// pptxgenjs 3.12 répète <a:pPr> devant chaque morceau de texte d'un même paragraphe.
// Le schéma OOXML n'autorise <a:pPr> qu'en tête de paragraphe : PowerPoint et Keynote masquent alors la zone de texte.
async function fixMidParagraphPPr(file) {
  const JSZip = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const bad = /(<\/a:r>|<a:br\/>|<a:br>(?:.*?)<\/a:br>)<a:pPr\b[^>]*?(?:\/>|>.*?<\/a:pPr>)/g;
  let n = 0;
  for (const name of Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))) {
    let xml = await zip.file(name).async("string"), prev;
    do { prev = xml; xml = xml.replace(bad, (m, end) => (n++, end)); } while (xml !== prev);
    zip.file(name, xml);
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  return n;
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  const { applyTheme } = require("./apply_theme.js");
  await applyTheme(OUT, THEME);
  await fixMidParagraphPPr(OUT);
  console.log("Écrit :", OUT, llm ? "(avec résultats LLM)" : "(sans résultats LLM)");
})();
