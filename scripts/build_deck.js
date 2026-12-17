// Genera entregables/NEMBO_Plan2027_Presentacion.pptx  (versión 2: más detalle, lenguaje sencillo, títulos grandes)
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/ba59d318-231e-4da3-b7fc-4b51df47be92_cc4cc2fa-d10c-42f5-9638-7a7087b3a1d9/pptx/scripts/apply_theme.js");

const SOCIO = process.env.AUD === "socio";
const OUT = path.join(__dirname, "..", "entregables", SOCIO ? "NEMBO_Plan2027_Presentacion_Socio.pptx" : "NEMBO_Plan2027_Presentacion.pptx");
// Láminas que no van en la versión corta para socios (por título)
const SKIP_SOCIO = new Set([
  "Un mapa para 2027.", "Una presentación, tres públicos.", "El idioma del plan.",
  "Soluciones creativas para cada marca.", "Marcas que confían en nosotros.", "KuNalé: de la idea al uniforme.",
  "Enero.", "Febrero y marzo.", "De abril a junio.", "De julio a septiembre.", "De octubre a diciembre.",
  "Cómo se lee el semáforo.",
]);
const A = (f) => path.join(__dirname, "deck_assets", f);

// ---------------------------------------------------------------- Tema NEMBO
const HEX = {
  ink: "091925", ink2: "3A4650", muted: "6C7378", paper: "F4F3F0", white: "FFFFFF",
  accent: "008FA9", accentSoft: "D8EEF2", cloud: "B5DFEF", gold: "E8C36A", cream: "F4EFE2",
};
const THEME = {
  name: "NEMBO",
  headFontFace: "Bricolage Grotesque SemiBold",
  bodyFontFace: "Manrope",
  colors: {
    dk1: HEX.ink, lt1: HEX.white, dk2: HEX.ink2, lt2: HEX.paper,
    accent1: HEX.accent, accent2: HEX.cloud, accent3: HEX.gold, accent4: HEX.cream,
    accent5: HEX.muted, accent6: HEX.accentSoft, hlink: HEX.accent, folHlink: HEX.ink2,
  },
};
const MONO = "DM Mono";
const HEAD = THEME.headFontFace;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.author = "NEMBO";
pres.company = "NEMBO";
pres.title = "NEMBO · Plan 2027";
pres.subject = "Plan estratégico 2027";
const C = pres.SchemeColor;
const INK = C.text1, INK2 = C.text2, WHITE = C.background1, PAPER = C.background2;
const ACCENT = C.accent1, CLOUD = C.accent2, GOLD = C.accent3, CREAM = C.accent4, MUTED = C.accent5, ASOFT = C.accent6;
const TEAL_DK = "005E70", SOFT_ON_INK = "C9D2D8", LINE = "D9DBDC";

const W = 13.333, H = 7.5, MX = 0.7, CW_ = W - 2 * MX; // 11.93
const CT = 2.3;   // inicio del contenido
const CB = 6.55;  // fin del contenido
const CLOUD_R = 1472 / 912;

// ------------------------------------------------------------------ Layouts
pres.defineSlideMaster({ title: "NEMBO Portada", background: { color: INK }, objects: [] });
pres.defineSlideMaster({
  title: "NEMBO Divisor",
  background: { color: INK },
  objects: [
    { image: { path: A("cloud-1E3442.png"), x: 7.4, y: 2.2, w: 7.6, h: 7.6 / CLOUD_R } },
    { image: { path: A("nembo-white.png"), x: MX, y: 0.55, w: 1.25, h: 1.25 / 2.439 } },
    { placeholder: { options: { name: "num", type: "body", x: MX, y: 2.0, w: 4, h: 0.5, fontFace: MONO, fontSize: 16, color: CLOUD, margin: 0, valign: "bottom" }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 2.6, w: 11.9, h: 2.2, fontSize: 80, color: WHITE, margin: 0, align: "left", valign: "top", lineSpacingMultiple: 0.88 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: MX, y: 4.0, w: 6.8, h: 1.2, fontSize: 22, color: CLOUD, margin: 0, valign: "top" }, text: "" } },
  ],
  slideNumber: { x: W - MX - 0.6, y: H - 0.5, w: 0.6, h: 0.3, fontFace: MONO, fontSize: 10, color: CLOUD, align: "right" },
});
pres.defineSlideMaster({
  title: "NEMBO Contenido",
  background: { color: PAPER },
  margin: [0.5, MX, 0.7, MX],
  objects: [
    { placeholder: { options: { name: "eyebrow", type: "body", x: MX, y: 0.4, w: 9, h: 0.3, fontFace: MONO, fontSize: 12, color: MUTED, margin: 0, charSpacing: 1.5 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 0.72, w: CW_, h: 0.85, fontSize: 46, color: INK, margin: 0, align: "left", valign: "top", lineSpacingMultiple: 0.9 }, text: "" } },
    { placeholder: { options: { name: "lead", type: "body", x: MX, y: 1.62, w: 10.5, h: 0.5, fontSize: 18, color: INK2, margin: 0, valign: "top" }, text: "" } },
    { image: { path: A("nembo-ink.png"), x: MX, y: H - 0.5, w: 0.62, h: 0.62 / 2.439 } },
    { text: { text: "PLAN 2027", options: { x: MX + 0.75, y: H - 0.52, w: 2, h: 0.3, fontFace: MONO, fontSize: 10, color: MUTED, margin: 0, valign: "middle" } } },
  ],
  slideNumber: { x: W - MX - 0.6, y: H - 0.52, w: 0.6, h: 0.3, fontFace: MONO, fontSize: 10, color: MUTED, align: "right" },
});

// ------------------------------------------------------------------ Helpers
const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, color: INK, fontSize: 15, valign: "top" }, o));
const mono = (s, text, o) => T(s, text, Object.assign({ fontFace: MONO, fontSize: 11, color: MUTED, charSpacing: 1.2 }, o));
const card = (s, x, y, w, h, fill = WHITE, name, line) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x, y, w, h, rectRadius: 0.22, fill: { color: fill }, line: line || { color: "E3E4E3", width: 0.75 }, objectName: name,
});
const hline = (s, x, y, w, color = LINE) => s.addShape(pres.shapes.LINE, { x, y, w, h: 0, line: { color, width: 0.75 } });
const dot = (s, x, y, d, color) => s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color }, line: { type: "none" } });
const cloud = (s, file, x, y, w, name) => s.addImage({ path: A(file), x, y, w, h: w / CLOUD_R, objectName: name || "Nube" });
let DUMMY = null;
const content = (section, eyebrow, title, lead) => {
  if (SOCIO && SKIP_SOCIO.has(title)) { // lámina descartada: se dibuja en una presentación que no se guarda
    if (!DUMMY) { DUMMY = new pptxgen(); DUMMY.layout = "LAYOUT_WIDE"; }
    return DUMMY.addSlide();
  }
  const s = pres.addSlide({ masterName: "NEMBO Contenido", sectionTitle: section });
  s.addText(eyebrow.toUpperCase(), { placeholder: "eyebrow" });
  s.addText(title, { placeholder: "title" });
  if (lead) s.addText(lead, { placeholder: "lead" });
  return s;
};
const divider = (section, num, title, body) => {
  const s = pres.addSlide({ masterName: "NEMBO Divisor", sectionTitle: section });
  s.addText(num, { placeholder: "num" });
  s.addText(title, { placeholder: "title" });
  s.addText(body, { placeholder: "body" });
  return s;
};
const pill = (s, x, y, text, fill, color, w, h = 0.32) => {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: h / 2, fill: { color: fill }, line: { type: "none" } });
  T(s, text.toUpperCase(), { x, y, w, h, fontFace: MONO, fontSize: 10, color, align: "center", valign: "middle", charSpacing: 1 });
};
// Tarjeta "En pocas palabras" (resumen en lenguaje sencillo)
const simple = (s, x, y, w, h, text, dark = false) => {
  card(s, x, y, w, h, dark ? INK : ASOFT, "En pocas palabras", { type: "none" });
  cloud(s, dark ? "cloud-B5DFEF.png" : "cloud-008FA9.png", x + 0.3, y + 0.3, 0.55);
  mono(s, "LO IMPORTANTE", { x: x + 1.0, y: y + 0.32, w: w - 1.2, h: 0.3, color: dark ? CLOUD : TEAL_DK });
  T(s, text, { x: x + 0.3, y: y + 0.8, w: w - 0.6, h: h - 1.0, fontSize: 17, bold: true, color: dark ? WHITE : INK });
};

// ======================================================= APERTURA
pres.addSection({ title: "Apertura" });

// 1 · Portada
{
  const s = pres.addSlide({ masterName: "NEMBO Portada", sectionTitle: "Apertura" });
  cloud(s, "cloud-1E3442.png", 6.9, 1.6, 8.6, "Nube de fondo");
  cloud(s, "cloud-B5DFEF.png", 10.35, 1.05, 1.7, "Nube cielo");
  s.addImage({ path: A("nembo-white.png"), x: MX, y: 0.6, w: 1.9, h: 1.9 / 2.439, objectName: "Logotipo NEMBO" });
  mono(s, SOCIO ? "PLAN 2027 · PARA SOCIOS" : "PLAN 2027", { x: MX, y: 2.6, w: 6, h: 0.35, fontSize: 14, color: CLOUD });
  T(s, [{ text: "Elevamos a NEMBO hacia ", options: { color: WHITE } }, { text: "2027.", options: { color: CLOUD } }],
    { x: MX, y: 3.0, w: 8.8, h: 2.4, fontFace: HEAD, fontSize: 70, lineSpacingMultiple: 0.86 });
  T(s, "Metas, equipo y calendario para crecer con método.", { x: MX, y: 5.5, w: 6.6, h: 0.5, fontSize: 22, color: SOFT_ON_INK });
  mono(s, "ESTUDIO CREATIVO · MONTERREY · ENERO 2027", { x: MX, y: H - 0.65, w: 7, h: 0.3, color: "8C99A3" });
  s.addNotes("Abrimos con la idea central: este es el plan de NEMBO para 2027. Explica qué queremos lograr, quién lo hace y cuándo.");
}

// 2 · ¿Qué es este plan?
{
  const s = content("Apertura", "00 · Antes de empezar", "Un mapa para 2027.", "A dónde vamos, quién lo hace y cuándo. Todo en un solo lugar.");
  const items = [
    ["Qué es", "Las metas del año, cada una con responsable y fecha."],
    ["Para qué sirve", "Para enfocarnos en lo importante y revisar cada tres meses si vamos bien."],
    ["Cuánto dura", "Todo 2027. En julio lo revisamos y, si hace falta, lo ajustamos."],
  ];
  const cw = (CW_ - 0.48) / 3;
  items.forEach((it, i) => {
    const x = MX + i * (cw + 0.24);
    card(s, x, CT, cw, 3.0, WHITE, it[0]);
    T(s, String(i + 1), { x: x + 0.4, y: CT + 0.3, w: 1, h: 0.9, fontFace: HEAD, fontSize: 54, color: ACCENT });
    T(s, it[0], { x: x + 0.4, y: CT + 1.15, w: cw - 0.8, h: 0.5, fontFace: HEAD, fontSize: 26 });
    T(s, it[1], { x: x + 0.4, y: CT + 1.7, w: cw - 0.8, h: 1.2, fontSize: 15, color: INK2 });
  });
  card(s, MX, 5.55, CW_, 0.95, INK, "Nota", { type: "none" });
  cloud(s, "cloud-B5DFEF.png", MX + 0.35, 5.78, 0.75);
  T(s, "Las metas son una propuesta. Las aprobamos juntos el 11 de enero.",
    { x: MX + 1.35, y: 5.55, w: CW_ - 1.7, h: 0.95, fontSize: 17, bold: true, color: WHITE, valign: "middle" });
  s.addNotes("Explicar con calma: es un mapa, no un examen. Las metas son una propuesta y se aprueban juntos.");
}

// 3 · Tres públicos
{
  const s = content("Apertura", "00 · Cómo usar esta presentación", "Una presentación, tres públicos.", "La misma base para todos. Esta tabla indica qué se muestra a cada quien.");
  const rows = [
    ["Apertura", "1–5", ["full", "full", "half"]],
    ["01 · Dónde estamos", "6–11", ["full", "full", "half"]],
    ["02 · Hacia dónde vamos", "12–20", ["full", "full", "none"]],
    ["03 · Cómo lo hacemos", "21–37", ["full", "full", "half"]],
    ["04 · Dinero y riesgos", "38–41", ["half", "full", "none"]],
    ["Decisiones", "42", ["half", "full", "none"]],
    ["Cierre", "43–44", ["full", "full", "half"]],
  ];
  const cols = ["Equipo", "Socios", "Clientes"];
  const y0 = CT - 0.05, rowH = 0.44, cx = [7.4, 9.2, 11.0];
  card(s, MX, y0 - 0.1, CW_, 0.55 + rows.length * rowH + 0.15, WHITE, "Matriz");
  cols.forEach((c, i) => T(s, c, { x: cx[i] - 0.8, y: y0, w: 1.6, h: 0.42, fontSize: 16, bold: true, align: "center", valign: "middle" }));
  mono(s, "SECCIÓN", { x: MX + 0.35, y: y0 + 0.1, w: 3, h: 0.3 });
  mono(s, "LÁMINAS", { x: MX + 4.3, y: y0 + 0.1, w: 1.5, h: 0.3 });
  rows.forEach((r, i) => {
    const y = y0 + 0.5 + i * rowH;
    hline(s, MX + 0.35, y, CW_ - 0.7, "E3E4E3");
    T(s, r[0], { x: MX + 0.35, y, w: 3.8, h: rowH, fontSize: 16, bold: true, valign: "middle" });
    mono(s, r[1], { x: MX + 4.3, y, w: 1.4, h: rowH, fontSize: 13, color: INK2, valign: "middle" });
    r[2].forEach((st, j) => {
      const d = 0.26, x = cx[j] - d / 2, yy = y + (rowH - d) / 2;
      if (st === "full") dot(s, x, yy, d, ACCENT);
      else if (st === "half") s.addShape(pres.shapes.OVAL, { x, y: yy, w: d, h: d, fill: { color: WHITE }, line: { color: ACCENT, width: 2 } });
      else s.addShape(pres.shapes.LINE, { x: cx[j] - 0.11, y: y + rowH / 2, w: 0.22, h: 0, line: { color: "B8BCBE", width: 1.5 } });
    });
  });
  const ly = 6.2;
  dot(s, MX, ly + 0.06, 0.2, ACCENT);
  T(s, "Se muestra", { x: MX + 0.3, y: ly, w: 1.6, h: 0.32, fontSize: 14, color: INK2, valign: "middle" });
  s.addShape(pres.shapes.OVAL, { x: MX + 1.9, y: ly + 0.06, w: 0.2, h: 0.2, fill: { color: WHITE }, line: { color: ACCENT, width: 1.5 } });
  T(s, "Solo algunas láminas: las notas de cada lámina dicen si va o no", { x: MX + 2.2, y: ly, w: 7.2, h: 0.32, fontSize: 14, color: INK2, valign: "middle" });
  s.addShape(pres.shapes.LINE, { x: MX + 9.6, y: ly + 0.16, w: 0.2, h: 0, line: { color: "B8BCBE", width: 1.5 } });
  T(s, "No se muestra", { x: MX + 9.9, y: ly, w: 2, h: 0.32, fontSize: 14, color: INK2, valign: "middle" });
  s.addNotes("Para ocultar en PowerPoint: clic derecho sobre la sección en el panel de miniaturas y elegir Ocultar diapositivas. A clientes nunca se les muestran metas internas ni nombres del equipo.");
}

// 4 · Resumen
{
  const s = content("Apertura", "00 · Resumen", "2027 en una lámina.", "Tres números para todo el año.");
  const items = [
    ["14", "empresas directas", "Más clientes", "Hoy trabajamos directo con 8. Vamos por 14, sin soltar a los clientes de KuNalé.", ACCENT],
    ["700", "diseños en el año", "Más y a tiempo", "Además: 24 videos, 8 eventos y los comedores de KuNalé listos en marzo.", WHITE],
    ["11", "personas en el equipo", "Más equipo", "Hoy somos 7. Sumamos 4, todos dados de alta y con NEMBO registrada.", INK],
  ];
  const cw = (CW_ - 0.48) / 3, ch = CB - CT;
  items.forEach((it, i) => {
    const x = MX + i * (cw + 0.24), dark = it[4] !== WHITE, fg = dark ? WHITE : INK;
    card(s, x, CT, cw, ch, it[4], "Objetivo " + (i + 1), dark ? { type: "none" } : undefined);
    mono(s, "OBJETIVO " + (i + 1), { x: x + 0.4, y: CT + 0.35, w: 3, h: 0.3, color: dark ? (i === 0 ? ASOFT : CLOUD) : MUTED });
    T(s, it[2], { x: x + 0.4, y: CT + 0.7, w: cw - 0.8, h: 0.55, fontFace: HEAD, fontSize: 26, color: fg });
    T(s, it[0], { x: x + 0.4, y: CT + 1.35, w: cw - 0.8, h: 1.2, fontFace: HEAD, fontSize: 88, color: fg, valign: "bottom" });
    T(s, it[1], { x: x + 0.4, y: CT + 2.6, w: cw - 0.8, h: 0.4, fontSize: 16, bold: true, color: fg });
    T(s, it[3], { x: x + 0.4, y: CT + 3.1, w: cw - 0.8, h: 1.0, fontSize: 15, color: dark ? (i === 0 ? WHITE : SOFT_ON_INK) : INK2 });
  });
  s.addNotes("Tres objetivos, una cifra cada uno. Las cifras son propuesta y se validan el 11 de enero.");
}

// 5 · Glosario
{
  const s = content("Apertura", "00 · Palabras clave", "El idioma del plan.", "Seis palabras que se repiten. Una línea para cada una.");
  const g = [
    ["Meta", "El número al que llegamos a fin de año. Ejemplo: 14 empresas."],
    ["Indicador", "Lo que medimos para saber si vamos bien. Ejemplo: empresas directas."],
    ["Trimestre", "Un bloque de 3 meses. El año tiene 4: T1, T2, T3 y T4."],
    ["Plantilla", "Cuántas personas trabajan en NEMBO. Hoy somos 7."],
    ["Cliente directo", "Una empresa que nos contrata a nosotros, sin pasar por KuNalé."],
    ["Portafolio", "Los trabajos terminados que enseñamos para que otros nos contraten."],
  ];
  const cw = (CW_ - 0.48) / 3, ch = 1.95;
  g.forEach((it, i) => {
    const x = MX + (i % 3) * (cw + 0.24), y = CT + Math.floor(i / 3) * (ch + 0.24);
    card(s, x, y, cw, ch, WHITE, it[0]);
    dot(s, x + 0.4, y + 0.47, 0.18, i % 2 ? GOLD : ACCENT);
    T(s, it[0], { x: x + 0.72, y: y + 0.3, w: cw - 1, h: 0.5, fontFace: HEAD, fontSize: 24, valign: "middle" });
    T(s, it[1], { x: x + 0.4, y: y + 0.95, w: cw - 0.8, h: 0.9, fontSize: 15, color: INK2 });
  });
  s.addNotes("Glosario para que nadie se pierda. Se puede mostrar a cualquier público.");
}

// ======================================================= 01 DÓNDE ESTAMOS
pres.addSection({ title: "01 · Dónde estamos" });
divider("01 · Dónde estamos", "01", "Dónde estamos.", "De 2024 a hoy.")
  .addNotes("Primera sección: el punto de partida.");

// 7 · Tracción
{
  const s = content("01 · Dónde estamos", "01 · Punto de partida", "Un estudio joven con tracción real.", "Nacimos en 2024. Esto llevamos hasta diciembre de 2026.");
  const k = [["1000+", "diseños hechos"], ["6+", "eventos producidos"], ["8", "empresas que nos contratan directo"], ["14", "clientes que nos llegan por KuNalé"]];
  k.forEach((it, i) => {
    const x = MX + (i % 2) * 3.2, y = CT + Math.floor(i / 2) * 1.75;
    hline(s, x, y, 2.95, "C9CCCD");
    T(s, it[0], { x, y: y + 0.12, w: 2.95, h: 1.0, fontFace: HEAD, fontSize: 60, valign: "middle", color: i === 0 ? ACCENT : INK });
    T(s, it[1], { x, y: y + 1.15, w: 2.95, h: 0.5, fontSize: 15, color: INK2 });
  });
  const iw = 5.3, ih = iw / (1292 / 1125);
  s.addImage({ path: A("img-aisin.png"), x: W - MX - iw, y: CT, w: iw, h: ih, objectName: "Video I love my work · Aisin" });
  mono(s, "VIDEO «I ♡ MY WORK» PARA AISIN", { x: W - MX - iw, y: CT + ih + 0.08, w: iw, h: 0.25, fontSize: 10 });
  mono(s, "DATOS: NEMBO.COM.MX Y DIRECCIÓN DE NEMBO, DIC 2026", { x: MX, y: 6.15, w: 6.2, h: 0.3, fontSize: 10 });
  s.addNotes("Cifras públicas del sitio web. El equipo de 7 personas sale de la prenómina de Celioh.");
}

// 8 · Qué hacemos
{
  const s = content("01 · Dónde estamos", "01 · Qué hacemos", "Soluciones creativas para cada marca.", "Cinco servicios, menús cada semana, diseño de producto y software propio.");
  const svc = [
    ["Branding", "Identidades memorables que conectan con su audiencia."],
    ["Comunicación externa", "Estrategias para posicionar la marca."],
    ["Comunicación interna", "Cultura y orgullo dentro de cada empresa."],
    ["Eventos corporativos", "Experiencias que refuerzan el mensaje de marca."],
    ["Páginas web", "Sitios claros y rápidos, hechos para celular."],
  ];
  const rh = (CB - CT) / 5;
  svc.forEach((v, i) => {
    const y = CT + i * rh;
    hline(s, MX, y, 7.4, "C9CCCD");
    mono(s, "0" + (i + 1), { x: MX, y, w: 0.55, h: rh, valign: "middle", fontSize: 12 });
    T(s, v[0], { x: MX + 0.6, y, w: 3.35, h: rh, fontFace: HEAD, fontSize: 22, valign: "middle" });
    T(s, v[1], { x: MX + 4.0, y, w: 3.4, h: rh, fontSize: 14, color: INK2, valign: "middle" });
  });
  hline(s, MX, CB, 7.4, "C9CCCD");
  const x = 8.5, w = W - MX - 8.5;
  card(s, x, CT, w, 1.95, WHITE, "También");
  mono(s, "TAMBIÉN HACEMOS", { x: x + 0.35, y: CT + 0.3, w: 3, h: 0.3 });
  T(s, "De 23 a 26 menús cada semana.", { x: x + 0.35, y: CT + 0.65, w: w - 0.7, h: 0.75, fontFace: HEAD, fontSize: 20 });
  T(s, "Además: productos, uniformes, cajas y bolsas.", { x: x + 0.35, y: CT + 1.42, w: w - 0.7, h: 0.4, fontSize: 14, color: INK2 });
  card(s, x, CT + 2.15, w, CB - CT - 2.15, INK, "Celioh", { type: "none" });
  mono(s, "NUESTRO PROPIO PROGRAMA", { x: x + 0.35, y: CT + 2.45, w: 3.5, h: 0.3, color: CLOUD });
  T(s, "Celioh", { x: x + 0.35, y: CT + 2.8, w: w - 0.7, h: 0.55, fontFace: HEAD, fontSize: 30, color: WHITE });
  T(s, "El reloj checador que vive en el teléfono del equipo.", { x: x + 0.35, y: CT + 3.4, w: w - 0.7, h: 0.8, fontSize: 15, color: SOFT_ON_INK });
  s.addNotes("Cinco servicios, más diseño de producto e impresión, y Celioh, el programa propio de NEMBO.");
}

// 9 · Marcas
{
  const s = content("01 · Dónde estamos", "01 · Clientes", "Marcas que confían en nosotros.", "Ocho empresas directas; Weldu es la más reciente. Por KuNalé, 14 clientes más.");
  const logos = [
    ["trmxlogo.png", 5.838, "Tokai Rika México"], ["aisinlogo-recorte.png", 5.172, "Aisin"], ["kunalelogo.png", 3.532, "KuNalé"], ["kumalogo-recorte.png", 3.145, "Kuma"],
    ["compadreslogo-recorte.png", 2.407, "Compadres de Parrilla"], ["sonadoreslogo.png", 2.802, "Soñadores Teatro"], ["aymalogo-recorte.png", 1.504, "Ayma"], ["weldulogo.png", 3.575, "Weldu"],
  ];
  const gap = 0.2, cw = (CW_ - 3 * gap) / 4, ch = (CB - CT - gap) / 2;
  logos.forEach((l, i) => {
    const x = MX + (i % 4) * (cw + gap), y = CT + Math.floor(i / 4) * (ch + gap);
    card(s, x, y, cw, ch, WHITE, "Tarjeta " + l[2]);
    let lw = 1.9, lh = lw / l[1];
    if (lh > 0.95) { lh = 0.95; lw = lh * l[1]; }
    s.addImage({ path: A(l[0].replace(".png", "-gris.png")), x: x + (cw - lw) / 2, y: y + (ch - 0.35 - lh) / 2, w: lw, h: lh, altText: "Logotipo " + l[2], objectName: "Logo " + l[2] });
    mono(s, l[2].toUpperCase(), { x: x + 0.2, y: y + ch - 0.45, w: cw - 0.4, h: 0.28, fontSize: 9.5, align: "center" });
  });
  s.addNotes("Logotipos en gris, igual que en nembo.com.mx, sin cambiar sus formas ni proporciones. Se puede mostrar a clientes.");
}

// 10 · KuNalé
{
  const s = content("01 · Dónde estamos", "01 · Un ejemplo real", "KuNalé: de la idea al uniforme.", "Una identidad completa, del logotipo al empaque.");
  const parts = [["Identidad", "Logotipo, manual de marca y sistema gráfico."], ["Uniformes", "Mandiles, filipina de chef y cofia."], ["Empaque", "Cajas, bolsas courier y lanyards."], ["Video", "«KuNalé con propósito»."]];
  const rh = (CB - CT) / 4;
  parts.forEach((p, i) => {
    const y = CT + i * rh;
    hline(s, MX, y, 6.2, "C9CCCD");
    T(s, p[0], { x: MX, y: y + 0.18, w: 6.2, h: 0.45, fontFace: HEAD, fontSize: 21 });
    T(s, p[1], { x: MX, y: y + 0.6, w: 6.2, h: 0.4, fontSize: 15, color: INK2 });
  });
  const gw = 4.86, gx = W - MX - gw, bh = gw / (1600 / 637);
  s.addImage({ path: A("img-kunale-brand.png"), x: gx, y: CT, w: gw, h: bh, objectName: "KuNalé identidad" });
  const sw = (gw - 0.2) / 2, sh = sw / (1187 / 900), sy = CT + bh + 0.2;
  s.addImage({ path: A("img-kunale-mandil.png"), x: gx, y: sy, w: sw, h: sh, objectName: "KuNalé mandil" });
  s.addImage({ path: A("img-kunale-cajas.png"), x: gx + sw + 0.2, y: sy, w: sw, h: sh, objectName: "KuNalé cajas" });
  mono(s, "TRABAJO DE NEMBO PARA KUNALÉ", { x: gx, y: sy + sh + 0.08, w: gw, h: 0.25, fontSize: 10 });
  s.addNotes("La marca de KuNalé aparece con sus colores originales; solo el marco de la lámina es de NEMBO. Se puede mostrar a clientes.");
}

// 11 · Por qué un plan
{
  const s = content("01 · Dónde estamos", "01 · Lo que nos falta", "Por qué necesitamos un plan.", "Crecimos rápido. Ahora toca crecer con orden.");
  const p = [
    ["Casi todo llega por KuNalé.", "14 clientes dependen de una sola relación."],
    ["Nadie se dedica a vender.", "Vendemos en los ratos libres que deja el diseño."],
    ["El video depende de diseño.", "Quien diseña también graba y edita. Las dos cosas se atrasan."],
    ["No hay quien programe.", "Víctor dirige y, además, mantiene la página web."],
    ["No medimos.", "No sabemos cuánto ganamos ni si vamos bien."],
    ["No estamos en regla.", "Sin registro de empresa ni de marca, sin altas y sin oficina."],
  ];
  const gap = 0.24, cw = (CW_ - 2 * gap) / 3, ch = (CB - CT - gap) / 2;
  p.forEach((it, i) => {
    const x = MX + (i % 3) * (cw + gap), y = CT + Math.floor(i / 3) * (ch + gap);
    card(s, x, y, cw, ch, i === 0 ? INK : WHITE, "Problema " + (i + 1), i === 0 ? { type: "none" } : undefined);
    T(s, String(i + 1), { x: x + 0.35, y: y + 0.2, w: 0.6, h: 0.55, fontFace: HEAD, fontSize: 30, color: GOLD });
    T(s, it[0], { x: x + 0.95, y: y + 0.2, w: cw - 1.25, h: 0.62, fontFace: HEAD, fontSize: 18, color: i === 0 ? WHITE : INK, valign: "middle" });
    T(s, it[1], { x: x + 0.35, y: y + 0.98, w: cw - 0.7, h: 0.9, fontSize: 14, color: i === 0 ? SOFT_ON_INK : INK2 });
  });
  s.addNotes("Esta lámina explica por qué el plan incluye buscar clientes directos, tres contrataciones, medir resultados y una oficina. No mostrar a clientes.");
}

// ======================================================= 02 HACIA DÓNDE VAMOS
pres.addSection({ title: "02 · Hacia dónde vamos" });
divider("02 · Hacia dónde vamos", "02", "Hacia dónde vamos.", "Siete metas para 2027.")
  .addNotes("Segunda sección: las metas. Solo equipo y socios.");

const metaSlide = (eyebrow, title, lead, color, rows, foot, notes) => {
  const s = content("02 · Hacia dónde vamos", eyebrow, title, lead);
  const cols = [["META", MX + 0.35, 3.2], ["QUÉ QUIERE DECIR", MX + 3.75, 4.6], ["HOY", MX + 8.45, 1.2], ["EN 2027", MX + 9.75, 1.83]];
  const tableH = CB - CT - (foot ? 0.5 : 0);
  card(s, MX, CT, CW_, tableH, WHITE, "Tabla de metas");
  cols.forEach((c) => mono(s, c[0], { x: c[1], y: CT + 0.22, w: c[2], h: 0.3, align: c[0] === "META" || c[0] === "QUÉ QUIERE DECIR" ? "left" : "right" }));
  const rh = (tableH - 0.65) / rows.length;
  rows.forEach((r, i) => {
    const y = CT + 0.6 + i * rh;
    hline(s, MX + 0.35, y, CW_ - 0.7, "E3E4E3");
    dot(s, MX + 0.35, y + rh / 2 - 0.08, 0.16, color);
    T(s, r[0], { x: MX + 0.65, y, w: 2.95, h: rh, fontSize: 17, bold: true, valign: "middle" });
    T(s, r[1], { x: MX + 3.75, y, w: 4.6, h: rh, fontSize: 15, color: INK2, valign: "middle" });
    T(s, r[2], { x: MX + 8.45, y, w: 1.2, h: rh, fontFace: HEAD, fontSize: 24, color: MUTED, align: "right", valign: "middle" });
    T(s, r[3], { x: MX + 9.75, y, w: 1.83, h: rh, fontFace: HEAD, fontSize: 28, color: INK, align: "right", valign: "middle" });
  });
  if (foot) mono(s, foot, { x: MX, y: CB - 0.3, w: CW_, h: 0.3, fontSize: 10 });
  s.addNotes(notes);
};

metaSlide("02 · Metas · 1 de 7", "Meta 1: más clientes directos.", "Más empresas que nos contraten directo, sin soltar a las que ya tenemos.", ACCENT, [
  ["Empresas directas", "Empresas que nos contratan a nosotros, sin pasar por KuNalé.", "8", "14"],
  ["Clientes nuevos", "Empresas que nos contratan por primera vez. Son 2 cada 3 meses.", "—", "6"],
  ["Clientes de KuNalé", "Los clientes que nos llegan por KuNalé. Queremos que ninguno se vaya.", "14", "14"],
  ["Clientes que vuelven", "De cada 10 clientes de 2026, cuántos nos vuelven a contratar.", "—", "6 de 10"],
  ["Dinero cobrado", "Cuánto cobramos en el año. Queremos 30 % más que en 2026.", "—", "+30 %"],
], "«—» = TODAVÍA NO TENEMOS EL DATO DE 2026. METAS PROPUESTAS, POR VALIDAR.",
"Ingresos y clientes. Ocho empresas directas hoy; los 14 clientes de KuNalé se cuentan aparte. La meta de dinero depende de la facturación 2026, que falta capturar.");

metaSlide("02 · Metas · 2 de 7", "Meta 2: más trabajo, a tiempo.", "Producir más sin perder el detalle ni las fechas.", INK, [
  ["Menús", "Menús que hacemos cada semana, todas las semanas, sin fallar.", "23–26", "23–26"],
  ["Diseños", "Otros diseños en el año, sin contar los menús. Hoy, unos 500.", "≈500", "700"],
  ["Videos", "Cuántos videos entregamos. Son 2 al mes.", "—", "24"],
  ["Eventos", "Cuántos eventos de empresa producimos en el año.", "6+", "8"],
  ["Entregas a tiempo", "De cada 10 trabajos, cuántos entregamos en la fecha prometida.", "—", "9 de 10"],
], "«6+» Y «≈500» SALEN DE LO ACUMULADO DESDE 2024 EN NEMBO.COM.MX. METAS PROPUESTAS, POR VALIDAR.",
"Producción. Los menús son trabajo fijo: de 23 a 26 cada semana (unos 1,200 al año). Los 700 diseños no incluyen los menús.");

metaSlide("02 · Metas · 3 de 7", "Meta 3: un equipo más fuerte.", "Más manos, mejor preparadas, con asistencia registrada y oficina propia.", GOLD, [
  ["Personas nuevas", "Cuatro: en marzo, junio, septiembre y octubre.", "0", "4"],
  ["Equipo total", "Cuántas personas trabajan en NEMBO al cerrar el año.", "7", "11"],
  ["Capacitación", "Horas de cursos o talleres para cada persona en el año.", "—", "20 h"],
  ["Asistencia en Celioh", "De cada 100 días de trabajo, en cuántos checamos entrada.", "0", "95"],
  ["Oficina propia", "Un lugar nuestro para trabajar. Nos mudamos en octubre.", "0", "1"],
], "METAS PROPUESTAS, POR VALIDAR. DETALLE COMPLETO EN EL EXCEL DEL PLAN.",
"Equipo. La asistencia hoy es 0 porque en la prenómina de diciembre nadie checó en Celioh.");

metaSlide("02 · Metas · 4 de 7", "Meta 4: que nos conozcan.", "Mostrar el trabajo para que más empresas nos busquen.", CLOUD, [
  ["Propuestas", "Enviar propuestas a empresas nuevas: 4 cada mes.", "—", "48"],
  ["Casos en el sitio web", "Subir un trabajo terminado, con fotos, cada 3 meses.", "—", "4"],
  ["Reseñas en Google", "Pedir a cada cliente que escriba su opinión al terminar.", "—", "10"],
  ["Redes sociales", "Publicar trabajos reales: 3 veces por semana.", "—", "144"],
], "METAS PROPUESTAS, POR VALIDAR. LOS CASOS DE ESTUDIO SALEN DE LOS PROYECTOS DE 2027.",
"Portafolio y ventas. Emilio publica los casos y las redes; la persona de ventas envía propuestas y pide reseñas.");

// 17 · Proyectos de los comedores (por fases y semanas)
{
  const s = content("02 · Hacia dónde vamos", "02 · Metas · 5 de 7", "Meta 5: los comedores de KuNalé.", "Fases cortas y nunca más de 3 personas a la vez. Los menús no se detienen.");
  const D0 = Date.UTC(2026, 11, 14); // lunes 14 dic 2026 (semana actual)
  const day = (y, m, d) => (Date.UTC(y, m - 1, d) - D0) / 86400000;
  const NW = 16, top = CT, gh = 3.85, lw = 3.4, gx = MX + lw + 0.25, gw = W - MX - 0.2 - gx, ww = gw / NW;
  const X = (dd) => gx + (dd / 7) * ww;
  card(s, MX, top, CW_, gh, WHITE, "Diagrama por semanas");
  // meses
  [["DIC", 0, 3], ["ENE", 3, 7], ["FEB", 7, 11], ["MAR", 11, 16]].forEach(([m, a, b], i) => {
    mono(s, m, { x: gx + a * ww, y: top + 0.15, w: (b - a) * ww, h: 0.25, align: "center", color: INK, fontSize: 11 });
    if (a > 0) s.addShape(pres.shapes.LINE, { x: gx + a * ww, y: top + 0.15, w: 0, h: gh - 0.3, line: { color: "D5D7D8", width: 0.75 } });
  });
  // semanas (día del lunes)
  for (let w = 0; w < NW; w++) {
    const d = new Date(D0 + w * 7 * 86400000);
    mono(s, String(d.getUTCDate()), { x: gx + w * ww, y: top + 0.42, w: ww, h: 0.22, align: "center", fontSize: 9 });
  }
  const PH = { "Diseño": CLOUD, "Taller": ACCENT, "Impresión": ACCENT, "Instalación": INK };
  const rows = [
    ["Arco publicitario", "Comedor 1 · entrega 22 ene", [["Diseño", day(2026,12,14), day(2026,12,23), 1], ["Impresión", day(2027,1,11), day(2027,1,13), 1], ["Instalación", day(2027,1,14), day(2027,1,15), 1]]],
    ["Barra · parte 1", "Comedor 1 · entrega 29 ene", [["Diseño", day(2026,12,14), day(2026,12,23), 2], ["Taller", day(2027,1,18), day(2027,1,27), 2], ["Instalación", day(2027,1,28), day(2027,1,29), 1]]],
    ["Barra nueva", "Comedor 2 · entrega 19 mar", [["Diseño", day(2027,2,1), day(2027,2,5), 1], ["Taller", day(2027,2,8), day(2027,2,26), 2], ["Instalación", day(2027,3,15), day(2027,3,19), 2]]],
    ["Barra · parte 2", "Comedor 1 · entrega 26 mar", [["Diseño", day(2027,2,8), day(2027,2,12), 1], ["Taller", day(2027,3,1), day(2027,3,12), 2], ["Instalación", day(2027,3,22), day(2027,3,26), 2]]],
  ];
  // trabajo fijo: menús cada semana
  const m0 = top + 0.72;
  T(s, "Menús · Emilio", { x: MX + 0.3, y: m0 + 0.04, w: lw - 0.3, h: 0.3, fontSize: 15, bold: true });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: gx + 0.02, y: m0 + 0.06, w: gw - 0.04, h: 0.28, rectRadius: 0.08, fill: { color: GOLD }, line: { type: "none" }, objectName: "Menús semanales" });
  T(s, "23 a 26 menús todas las semanas: es trabajo fijo, no se detiene", { x: gx + 0.15, y: m0 + 0.06, w: gw - 0.3, h: 0.28, fontSize: 11.5, bold: true, color: INK, valign: "middle" });
  const r0 = m0 + 0.45, rh = 0.55;
  rows.forEach((r, i) => {
    const y = r0 + i * rh;
    hline(s, MX + 0.3, y, CW_ - 0.6, "EEEFEF");
    T(s, r[0], { x: MX + 0.3, y: y + 0.06, w: lw - 0.3, h: 0.3, fontSize: 15, bold: true });
    T(s, "KuNalé · " + r[1], { x: MX + 0.3, y: y + 0.34, w: lw - 0.3, h: 0.24, fontSize: 11.5, color: MUTED });
    r[2].forEach(([ph, a, b]) => {
      const x0 = X(a), x1 = X(b + 1);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x0, y: y + 0.17, w: Math.max(x1 - x0, 0.12), h: 0.28, rectRadius: 0.08, fill: { color: PH[ph] }, line: { type: "none" }, objectName: r[0] + " · " + ph });
    });
  });
  // carga por semana
  const load = Array.from({ length: NW }, (_, w) => rows.reduce((t, r) => t + r[2].reduce((u, [, a, b, n]) => u + ((a <= w * 7 + 6 && b >= w * 7) ? n : 0), 0), 0));
  const team = (w) => (w >= 11 ? 8 : 7);
  const ly = r0 + rows.length * rh + 0.05;
  hline(s, MX + 0.3, ly - 0.03, CW_ - 0.6, "D5D7D8");
  T(s, "Personas en comedores", { x: MX + 0.3, y: ly + 0.04, w: lw - 0.3, h: 0.3, fontSize: 13, bold: true, color: INK2 });
  load.forEach((n, w) => {
    if (!n) return;
    const x = gx + w * ww + 0.04;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: ly + 0.05, w: ww - 0.08, h: 0.3, rectRadius: 0.1, fill: { color: n >= 3 ? CLOUD : ASOFT }, line: { type: "none" } });
    T(s, n + "/" + team(w), { x, y: ly + 0.05, w: ww - 0.08, h: 0.3, fontFace: MONO, fontSize: 10, color: INK, align: "center", valign: "middle" });
  });
  // leyenda
  const lgy = top + gh + 0.2;
  let lx = MX;
  [["Menús", GOLD], ["Diseño", CLOUD], ["Taller o impresión", ACCENT], ["Instalación", INK]].forEach(([k, c]) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: lx, y: lgy + 0.07, w: 0.4, h: 0.2, rectRadius: 0.06, fill: { color: c }, line: { type: "none" } });
    T(s, k, { x: lx + 0.5, y: lgy, w: 3.2, h: 0.34, fontSize: 13, color: INK2, valign: "middle" });
    lx += k.length > 10 ? 2.6 : 1.6;
  });
  mono(s, "«3/7» = 3 DE 7 PERSONAS", { x: lx + 0.2, y: lgy, w: W - MX - lx - 0.2, h: 0.34, fontSize: 9.5, valign: "middle", align: "right" });
  s.addNotes("Arranque real (dic 2026): Ricardo diseña el arco, que se va a imprimir; Alan y Fernando diseñan la barra y dan seguimiento; Emilio hace los menús. Resto propuesto: arco impresión con seguimiento de Ricardo (11–13 ene), instalación Alan con Ricardo (14–15 ene). Barra C1 parte 1: diseño Alan y Fernando (14–23 dic), taller Fernando y Ricardo (18–27 ene), instalación Alan (28–29 ene). Barra C2: diseño Alan (1–5 feb), taller Fernando y Ricardo (8–26 feb), instalación Alan y Fernando (15–19 mar). Barra C1 parte 2: diseño Alan (8–12 feb), taller Fernando y Ricardo (1–12 mar), instalación Alan y Ricardo (22–26 mar). Las barras se hacen una tras otra, no al mismo tiempo. Detalle editable en la hoja Comedores KuNalé del Excel.");
}

// 18 · Meta 6: en regla
{
  const s = content("02 · Hacia dónde vamos", "02 · Metas · 6 de 7", "Meta 6: NEMBO en regla.", "Empresa y marca registradas. Todo el equipo, dado de alta.");
  const parts = [
    ["Empresa y marca", "Para existir ante la ley y proteger el nombre.", [["29 ENE", "Elegir contador y revisar que el nombre esté libre."], ["26 FEB", "Registrar a NEMBO como empresa."], ["12 MAR", "Pedir el registro de la marca NEMBO."]], ACCENT],
    ["Dar de alta a los chicos", "Para que todos tengan Seguro Social.", [["01 MAR", "La persona de ventas entra ya dada de alta."], ["15 MAR", "Dar de alta a los 6 chicos del equipo."], ["JUN A OCT", "Los que lleguen, dados de alta desde su primer día."]], INK],
  ];
  const gap = 0.24, cw = (CW_ - gap) / 2, ch = CB - CT - 0.45;
  parts.forEach((p, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, CT, cw, ch, WHITE, p[0]);
    cloud(s, i === 0 ? "cloud-008FA9.png" : "cloud-1E3442.png", x + 0.35, CT + 0.3, 0.7);
    T(s, p[0], { x: x + 1.25, y: CT + 0.25, w: cw - 1.6, h: 0.5, fontFace: HEAD, fontSize: 26, valign: "middle" });
    T(s, p[1], { x: x + 0.35, y: CT + 0.9, w: cw - 0.7, h: 0.4, fontSize: 15, color: INK2 });
    p[2].forEach((st, j) => {
      const y = CT + 1.45 + j * 0.78;
      hline(s, x + 0.35, y, cw - 0.7, "E3E4E3");
      pill(s, x + 0.35, y + 0.2, st[0], i === 0 ? ASOFT : "E6E8EA", i === 0 ? TEAL_DK : INK, 1.25, 0.36);
      T(s, st[1], { x: x + 1.8, y: y + 0.05, w: cw - 2.15, h: 0.68, fontSize: 16, bold: true, valign: "middle" });
    });
  });
  mono(s, "FECHAS PROPUESTAS · CONFIRMAR CON UN CONTADOR · LA MARCA PUEDE TARDAR VARIOS MESES EN SALIR", { x: MX, y: CB - 0.3, w: CW_, h: 0.3, fontSize: 10 });
  s.addNotes("Dirección pidió registrar a NEMBO (empresa y marca) y dar de alta a los chicos en 2027. La marca se pide después de registrar la empresa para que quede a su nombre; el trámite de marca puede tardar varios meses. Se propone hacerlo en el primer trimestre, antes de la primera contratación, con apoyo de un contador. Las fechas y el tipo de registro deben confirmarse con el contador.");
}

metaSlide("02 · Metas · 7 de 7", "Meta 7: cuentas claras.", "Cada peso que entra y sale, anotado. Desde enero.", ACCENT, [
  ["Cobros y gastos al día", "Anotar cada cobro y cada gasto la misma semana, en un solo lugar.", "—", "100 %"],
  ["Cierre de cada mes", "Al terminar el mes: cuánto entró, cuánto salió y cuánto quedó.", "0", "12"],
  ["Ganancia por proyecto", "Saber cuánto nos dejó cada proyecto: lo cobrado menos lo que costó.", "—", "Todos"],
  ["Reporte para socios", "Una hoja al mes con ingresos, gastos y ganancia.", "0", "12"],
  ["Presupuesto contra real", "Comparar cada mes lo gastado contra lo planeado en el Excel.", "—", "12"],
], "EMPIEZA EN ENERO, CON EL CONTADOR. HOY NO SABEMOS CUÁNTO GANAMOS: ESTA META LO ARREGLA.",
"Meta pedida por dirección: llevar mejor control de ganancias y costos. Responsable: Víctor, con el contador. El primer cierre de mes es el de enero, a principios de febrero.");

// 19 · Gráfica
{
  const s = content("02 · Hacia dónde vamos", "02 · El equipo crece", "De 7 a 11 personas.", "Una incorporación por trimestre, en el orden que más impacto tiene.");
  s.addChart(pres.charts.BAR, [{ name: "Personas en el equipo", labels: ["Hoy", "Marzo", "Junio", "Septiembre", "Octubre"], values: [7, 8, 9, 10, 11] }], {
    x: MX, y: CT, w: 7.2, h: CB - CT, barDir: "col", barGapWidthPct: 50,
    chartColors: [HEX.ink, HEX.accent, HEX.accent, HEX.accent, HEX.accent],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontFace: "+mn-lt", dataLabelFontSize: 18, dataLabelColor: HEX.ink, dataLabelFontBold: true,
    catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 14, catAxisLabelColor: HEX.ink2, catAxisLineShow: false,
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 12, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: false, showTitle: false, objectName: "Gráfica: personas en el equipo",
  });
  const x = 8.4, w = W - MX - x;
  const steps = [["MAR", "Ventas y clientes", "Para conseguir más clientes."], ["JUN", "Video", "Para hacer 24 videos y 8 eventos."], ["SEP", "Programación", "Para Celioh y las páginas web."], ["OCT", "Decoración junior", "Para eventos, montajes e instalaciones."]];
  steps.forEach((st, i) => {
    const y = CT + 0.05 + i * 1.06;
    pill(s, x, y + 0.04, st[0], ASOFT, TEAL_DK, 0.75);
    T(s, st[1], { x: x + 0.95, y, w: w - 0.95, h: 0.45, fontFace: HEAD, fontSize: 22 });
    T(s, st[2], { x: x + 0.95, y: y + 0.5, w: w - 0.95, h: 0.4, fontSize: 15, color: INK2 });
  });
  s.addNotes("La gráfica muestra cuántas personas habrá en el equipo después de cada contratación.");
}

// ======================================================= 03 CÓMO LO HACEMOS
pres.addSection({ title: "03 · Cómo lo hacemos" });
divider("03 · Cómo lo hacemos", "03", "Cómo lo hacemos.", "Equipo, puestos nuevos, oficina y calendario.")
  .addNotes("Tercera sección: cómo se ejecuta el plan.");

// 18 · Organigrama
{
  const s = content("03 · Cómo lo hacemos", "03 · Organigrama 2027", "Cinco áreas, una dirección.", "Los cuadros punteados son los puestos que se suman en 2027.");
  const rootW = 3.2, rootX = (W - rootW) / 2, rootY = 2.2;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rootX, y: rootY, w: rootW, h: 0.72, rectRadius: 0.14, fill: { color: INK }, line: { type: "none" }, objectName: "Dirección" });
  mono(s, "DIRECCIÓN", { x: rootX, y: rootY + 0.08, w: rootW, h: 0.25, align: "center", color: CLOUD, fontSize: 9.5 });
  T(s, "Víctor Alfonso Leal Vélez", { x: rootX, y: rootY + 0.32, w: rootW, h: 0.32, align: "center", fontSize: 15, bold: true, color: WHITE });
  const cols = [
    ["Diseño Industrial", [["Alan Eliud Soria", "Gerente del área", "lead"], ["Fernando Ayala", "Diseñador industrial"], ["Ricardo López", "Diseñador industrial junior"]]],
    ["Diseño Gráfico, Video y Redes", [["Montserrat Hernández García", "Diseño gráfico y edición de video"], ["Emilio de los Santos Robledo", "Diseño gráfico y redes sociales"], ["Productor audiovisual", "Llega en junio", "new"]]],
    ["Decoración y Montaje", [["Mariel Garza Ramos", "Decoración y montaje"], ["Decoradora junior", "Llega en octubre", "new"]]],
    ["Cuentas y Ventas", [["Ejecutivo de cuentas", "Llega en marzo", "new"]]],
    ["Software y Web", [["Desarrollador", "Llega en septiembre", "new"]]],
  ];
  const gap = 0.12, CWS = [2.2, 2.95, 2.25, 2.1, 1.95];
  const XS = CWS.map((_, i) => MX + CWS.slice(0, i).reduce((a, b) => a + b, 0) + gap * i);
  const centers = XS.map((x, i) => x + CWS[i] / 2), busY = 3.12, headY = 3.3;
  const ln = { color: "9AA0A4", width: 1 };
  s.addShape(pres.shapes.LINE, { x: W / 2, y: rootY + 0.72, w: 0, h: busY - rootY - 0.72, line: ln });
  s.addShape(pres.shapes.LINE, { x: centers[0], y: busY, w: centers[4] - centers[0], h: 0, line: ln });
  cols.forEach((c, i) => {
    const x = XS[i], cw = CWS[i];
    s.addShape(pres.shapes.LINE, { x: centers[i], y: busY, w: 0, h: headY - busY, line: ln });
    const isNewArea = c[1].every((p) => p[2] === "new");
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: headY, w: cw, h: 0.44, rectRadius: 0.22, fill: { color: isNewArea ? WHITE : ASOFT }, line: isNewArea ? { color: ACCENT, width: 1, dashType: "dash" } : { type: "none" }, objectName: "Área " + c[0] });
    T(s, c[0], { x: x + 0.05, y: headY, w: cw - 0.1, h: 0.44, align: "center", valign: "middle", fontSize: 12, bold: true, color: TEAL_DK });
    c[1].forEach((p, j) => {
      const y = headY + 0.58 + j * 0.84, nh = 0.74, isNew = p[2] === "new", isLead = p[2] === "lead";
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x, y, w: cw, h: nh, rectRadius: 0.12, fill: { color: isNew ? PAPER : WHITE },
        line: isNew ? { color: ACCENT, width: 1.25, dashType: "dash" } : { color: isLead ? HEX.ink : "D5D7D8", width: isLead ? 1.5 : 0.75 }, objectName: p[0],
      });
      T(s, p[0], { x: x + 0.14, y: y + 0.1, w: cw - 0.28, h: 0.3, fontSize: 12.5, bold: true, color: isNew ? ACCENT : INK });
      T(s, p[1], { x: x + 0.14, y: y + 0.4, w: cw - 0.28, h: 0.28, fontSize: 11, color: MUTED });
    });
  });
  T(s, "Fernando y Ricardo reportan a Alan. Todos los demás reportan a dirección.", { x: MX, y: 6.45, w: 9, h: 0.3, fontSize: 13, color: INK2 });
  s.addNotes("Estructura confirmada en la entrevista. No mostrar a clientes: incluye nombres del equipo.");
}

// 19 · Quién hace qué hoy
{
  const s = content("03 · Cómo lo hacemos", "03 · Hoy, diciembre 2026", "Quién hace qué hoy.", "Diciembre de 2026: varios frentes al mismo tiempo.");
  const ppl = [
    ["Víctor", "DIRECCIÓN", "Soporte de la página web.", "Arranque · 11 ene"],
    ["Alan", "DISEÑO INDUSTRIAL", "Diseño y seguimiento de la barra C1.", "Arco · 14 ene"],
    ["Fernando", "DISEÑO INDUSTRIAL", "Diseño y seguimiento de la barra C1.", "Taller · 18 ene"],
    ["Ricardo", "DISEÑO INDUSTRIAL", "Diseño del arco C1, para imprimir.", "Impresión · 11 ene"],
    ["Montserrat", "VIDEO", "Edita el video de Weldu, cliente nuevo.", "2 videos al mes"],
    ["Emilio", "DISEÑO Y REDES", "Menús de la semana: 23 a 26.", "Menús cada semana"],
  ];
  const gap = 0.2, cw = (CW_ - 3 * gap) / 4, ch = (CB - CT - gap) / 2;
  ppl.forEach((p, i) => {
    const x = MX + (i % 4) * (cw + gap), y = CT + Math.floor(i / 4) * (ch + gap);
    card(s, x, y, cw, ch, WHITE, "Persona " + p[0]);
    T(s, p[0], { x: x + 0.3, y: y + 0.2, w: cw - 0.6, h: 0.4, fontFace: HEAD, fontSize: 22 });
    mono(s, p[1], { x: x + 0.3, y: y + 0.6, w: cw - 0.6, h: 0.25, fontSize: 9.5, color: ACCENT });
    T(s, p[2], { x: x + 0.3, y: y + 0.9, w: cw - 0.6, h: 0.6, fontSize: 14, bold: true, color: p[2] === "Por confirmar." ? MUTED : INK });
    hline(s, x + 0.3, y + ch - 0.48, cw - 0.6, "E3E4E3");
    mono(s, "SIGUE: " + p[3].toUpperCase(), { x: x + 0.3, y: y + ch - 0.42, w: cw - 0.5, h: 0.3, fontSize: 9.5, color: INK2, valign: "middle", charSpacing: 0.2 });
  });
  const x = MX + 2 * (cw + gap), y = CT + ch + gap, w2 = 2 * cw + gap;
  card(s, x, y, w2, ch, INK, "Resumen hoy", { type: "none" });
  cloud(s, "cloud-B5DFEF.png", x + 0.35, y + 0.3, 0.8);
  T(s, "Comedores de KuNalé, menús, Weldu y la página web: todo al mismo tiempo.", { x: x + 0.35, y: y + 0.95, w: w2 - 0.7, h: 0.8, fontSize: 18, bold: true, color: WHITE });
  s.addNotes("Fotografía del equipo en diciembre de 2026, según dirección. Montserrat (Cuyito) edita el video de Weldu. No mostrar a clientes: incluye nombres del equipo.");
}

// 19–21 · Un puesto por lámina
const puesto = (n, mes, title, lead, why, tasks, metas, cloudFile, notes) => {
  const s = content("03 · Cómo lo hacemos", "03 · Puesto nuevo " + n + " de 4", title, lead);
  const lw = 4.3;
  card(s, MX, CT, lw, CB - CT, INK, "Ficha", { type: "none" });
  cloud(s, cloudFile, MX + 0.4, CT + 0.4, 1.1);
  mono(s, "LLEGA EN", { x: MX + 0.4, y: CT + 1.35, w: 3, h: 0.3, color: CLOUD });
  T(s, mes, { x: MX + 0.4, y: CT + 1.65, w: lw - 0.6, h: 0.9, fontFace: HEAD, fontSize: 40, color: WHITE });
  mono(s, "POR QUÉ LO NECESITAMOS", { x: MX + 0.4, y: CT + 2.65, w: 3.5, h: 0.3, color: CLOUD });
  T(s, why, { x: MX + 0.4, y: CT + 2.98, w: lw - 0.8, h: 1.15, fontSize: 15, color: SOFT_ON_INK });
  const x = MX + lw + 0.3, w = W - MX - x;
  mono(s, "QUÉ VA A HACER", { x, y: CT, w: 4, h: 0.3 });
  tasks.forEach((t, i) => {
    const y = CT + 0.42 + i * 0.6;
    hline(s, x, y, w, "C9CCCD");
    T(s, String(i + 1), { x, y: y + 0.05, w: 0.4, h: 0.5, fontFace: HEAD, fontSize: 20, color: ACCENT, valign: "middle" });
    T(s, t, { x: x + 0.5, y: y + 0.05, w: w - 0.5, h: 0.5, fontSize: 16, valign: "middle" });
  });
  const my = CT + 0.42 + tasks.length * 0.6 + 0.3;
  mono(s, "NOS AYUDA A CUMPLIR", { x, y: my, w: 4, h: 0.3 });
  let px = x;
  metas.forEach((t) => {
    const pw = 0.4 + t.length * 0.085;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px, y: my + 0.4, w: pw, h: 0.42, rectRadius: 0.21, fill: { color: ASOFT }, line: { type: "none" } });
    T(s, t, { x: px, y: my + 0.4, w: pw, h: 0.42, fontSize: 14, bold: true, color: TEAL_DK, align: "center", valign: "middle" });
    px += pw + 0.15;
  });
  s.addNotes(notes);
};
puesto(1, "Marzo", "Ventas y clientes.", "Cuidar a los clientes de hoy y traer a los de mañana.",
  "Hoy vendemos en los ratos libres. Así no se crece.",
  ["Atender a los clientes actuales y darles seguimiento.", "Buscar empresas nuevas y hacerles propuestas.", "Hacer las cotizaciones y cerrar los acuerdos.", "Avisar al equipo qué se vendió y para cuándo."],
  ["14 empresas", "6 clientes nuevos", "6 de 10 vuelven"], "cloud-008FA9.png",
  "Puesto: ejecutivo de cuentas y ventas. Ingreso previsto el 1 de marzo; la vacante se publica el 29 de enero. Con clientes se puede decir: tendrás una persona dedicada a ti.");
puesto(2, "Junio", "Producción audiovisual.", "Grabar, editar y producir, para que diseño se dedique a diseñar.",
  "Hoy quien diseña también graba y edita. Las dos cosas se atrasan.",
  ["Grabar videos de eventos y de empresas.", "Editar videos con música, textos y subtítulos.", "Preparar el equipo de grabación de cada evento.", "Entregar 2 videos al mes, a tiempo."],
  ["24 videos", "8 eventos", "9 de 10 a tiempo"], "cloud-1E3442.png",
  "Puesto: productor audiovisual. Ingreso previsto el 1 de junio; la vacante se publica el 16 de abril.");
puesto(3, "Septiembre", "Software y web.", "Hacer crecer Celioh y las páginas web de los clientes.",
  "Hoy Víctor, además de dirigir, da soporte a la página web. Celioh y las páginas de clientes necesitan a alguien de tiempo completo.",
  ["Mejorar Celioh y corregir sus fallas.", "Hacer las páginas web de los clientes.", "Ayudar a vender Celioh a otras empresas.", "Cuidar que todo funcione bien en el celular."],
  ["Celioh", "Páginas web", "Más servicios"], "cloud-B5DFEF.png",
  "Puesto: desarrollador de software y web. Ingreso previsto el 1 de septiembre; la vacante se publica el 16 de julio.");
// Por qué decoración no puede esperar
{
  const s = content("03 · Cómo lo hacemos", "03 · Decoración", "Por qué decoración no puede esperar.", "Hoy toda la decoración depende de una sola persona. No alcanza.");
  const facts = [
    ["18 horas", "al día en temporada alta: de 3\u00a0a.\u00a0m. a 9\u00a0p.\u00a0m. No es sostenible.", GOLD],
    ["Horarios cortos", "Algunos clientes dan poco tiempo para decorar. A veces no se completa.", ACCENT],
    ["Faltan comedores", "Hoy no alcanzamos a decorar todos los comedores.", INK],
  ];
  const gap = 0.24, cw = (CW_ - 2 * gap) / 3, ch = 2.55;
  facts.forEach((f, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, CT, cw, ch, WHITE, f[0]);
    dot(s, x + 0.4, CT + 0.45, 0.22, f[2]);
    T(s, f[0], { x: x + 0.4, y: CT + 0.8, w: cw - 0.6, h: 0.7, fontFace: HEAD, fontSize: 26, valign: "middle" });
    T(s, f[1], { x: x + 0.4, y: CT + 1.55, w: cw - 0.8, h: 0.9, fontSize: 15, color: INK2 });
  });
  const y2 = CT + ch + 0.22;
  card(s, MX, y2, CW_, CB - y2, INK, "Con una segunda persona", { type: "none" });
  cloud(s, "cloud-B5DFEF.png", MX + 0.4, y2 + 0.38, 0.95);
  mono(s, "CON UNA SEGUNDA PERSONA", { x: MX + 1.65, y: y2 + 0.28, w: 6, h: 0.3, color: CLOUD });
  T(s, "Jornadas sanas, decoraciones completas y más comedores atendidos.", { x: MX + 1.65, y: y2 + 0.6, w: CW_ - 2.0, h: 0.75, fontSize: 21, bold: true, color: WHITE, valign: "middle" });
  s.addNotes("Dato de dirección: hoy Mariel cubre sola la decoración. En temporada alta trabaja de 3 a. m. a 9 p. m., algunos clientes dan horarios cortos para decorar y a veces no se completa, y no se están atendiendo todos los comedores. Por eso se suma la decoradora junior.");
}

puesto(4, "Octubre", "Decoración junior.", "Más manos para eventos, montajes e instalaciones.",
  "Hoy una sola persona cubre toda la decoración, con jornadas de hasta 18 horas en temporada alta.",
  ["Apoyar la decoración y el montaje de eventos.", "Preparar materiales antes de cada evento.", "Apoyar las instalaciones en sitio.", "Cuidar el inventario de materiales."],
  ["8 eventos", "Instalaciones", "9 de 10 a tiempo"], "cloud-008FA9.png",
  "Puesto: decoradora junior, en Decoración y Montaje. Ingreso propuesto el 4 de octubre, ya con la oficina nueva; la vacante se publica el 3 de septiembre. Fechas por validar.");

// 24 · Oficina
{
  const s = content("03 · Cómo lo hacemos", "03 · Oficina", "Nuestra propia oficina.", "Un lugar para trabajar juntos y recibir clientes. Nos mudamos en octubre.");
  const steps = [["ANTES DE MAYO", "Decidir", "Cuánto podemos pagar de renta y en qué zona."], ["14 MAY", "Buscar", "Visitar oficinas que cumplan lo que necesitamos."], ["30 JUL", "Elegir", "Escoger la mejor opción y apartarla."], ["01 OCT", "Mudarnos", "Llegamos todos a la oficina nueva."]];
  const gap = 0.2, cw = (CW_ - 3 * gap) / 4;
  steps.forEach((st, i) => {
    const x = MX + i * (cw + gap), dark = i === 3;
    card(s, x, CT, cw, 2.3, dark ? INK : WHITE, "Paso " + st[1], dark ? { type: "none" } : undefined);
    mono(s, st[0], { x: x + 0.3, y: CT + 0.28, w: cw - 0.6, h: 0.3, color: dark ? CLOUD : ACCENT, fontSize: 12 });
    T(s, st[1], { x: x + 0.3, y: CT + 0.65, w: cw - 0.6, h: 0.55, fontFace: HEAD, fontSize: 28, color: dark ? WHITE : INK });
    T(s, st[2], { x: x + 0.3, y: CT + 1.25, w: cw - 0.6, h: 0.9, fontSize: 15, color: dark ? SOFT_ON_INK : INK2 });
  });
  const y2 = CT + 2.55;
  mono(s, "QUÉ DEBE TENER · PROPUESTA", { x: MX, y: y2, w: 6, h: 0.3 });
  const needs = ["Lugar para 11 personas", "Taller para armar y montar", "Sala para recibir clientes", "Bodega para materiales"];
  const nw = (CW_ - 3 * gap) / 4;
  needs.forEach((t, i) => {
    const x = MX + i * (nw + gap);
    card(s, x, y2 + 0.4, nw, CB - y2 - 0.4, ASOFT, t, { type: "none" });
    cloud(s, "cloud-008FA9.png", x + 0.3, y2 + 0.62, 0.5);
    T(s, t, { x: x + 0.95, y: y2 + 0.4, w: nw - 1.15, h: CB - y2 - 0.4, fontSize: 15, bold: true, color: INK, valign: "middle" });
  });
  s.addNotes("Fechas y necesidades propuestas, por validar. El taller y la bodega responden a proyectos como las barras y el arco de los comedores.");
}

// 25 · El año de un vistazo
{
  const s = content("03 · Cómo lo hacemos", "03 · Calendario 2027", "El año de un vistazo.", "Lo más importante de cada trimestre.");
  const qs = [
    ["T1", "ENE – MAR", ["Barras y arco para KuNalé", "Registro de NEMBO y altas", "Llega la persona de ventas"], ACCENT],
    ["T2", "ABR – JUN", ["Llega la persona de video", "Empezamos a buscar oficina", "Primera revisión de metas"], INK],
    ["T3", "JUL – SEP", ["Elegimos oficina", "Llega quien programa", "Ajustamos metas"], GOLD],
    ["T4", "OCT – DIC", ["Nos mudamos a la oficina", "Llega decoración junior", "Cierre y plan 2028"], CLOUD],
  ];
  const gap = 0.2, cw = (CW_ - 3 * gap) / 4;
  qs.forEach((q, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, CT, cw, CB - CT, WHITE, "Trimestre " + q[0]);
    T(s, q[0], { x: x + 0.3, y: CT + 0.25, w: 1.2, h: 0.8, fontFace: HEAD, fontSize: 44, valign: "middle" });
    mono(s, q[1], { x: x + 1.3, y: CT + 0.25, w: cw - 1.6, h: 0.8, valign: "middle", fontSize: 11, align: "right" });
    q[2].forEach((t, j) => {
      const yy = CT + 1.25 + j * 0.95;
      hline(s, x + 0.3, yy, cw - 0.6, "E3E4E3");
      dot(s, x + 0.3, yy + 0.3, 0.2, q[3]);
      T(s, t, { x: x + 0.65, y: yy + 0.15, w: cw - 0.95, h: 0.75, fontSize: 16, bold: true });
    });
  });
  s.addNotes("Resumen del año por trimestre. Detalle en las cuatro láminas siguientes y en el Excel.");
}

// 26–29 · Calendario detallado
const calDet = (n, title, lead, rows, notes) => {
  const s = content("03 · Cómo lo hacemos", "03 · Calendario " + n, title, lead);
  const types = { "Proyecto": ACCENT, "Contratación": INK, "Revisión": CLOUD, "Meta": GOLD, "Equipo": "9AA0A4" };
  const legendH = 0.4;
  card(s, MX, CT, CW_, CB - CT - legendH, WHITE, "Calendario detallado");
  mono(s, "FECHA", { x: MX + 0.35, y: CT + 0.18, w: 1.5, h: 0.3 });
  mono(s, "QUÉ PASA", { x: MX + 1.95, y: CT + 0.18, w: 3, h: 0.3 });
  mono(s, "QUÉ QUIERE DECIR", { x: MX + 5.25, y: CT + 0.18, w: 3, h: 0.3 });
  mono(s, "QUIÉN", { x: MX + 10.55, y: CT + 0.18, w: 1.0, h: 0.3 });
  const rh = Math.min(0.62, (CB - CT - legendH - 0.62) / rows.length);
  rows.forEach((r, i) => {
    const y = CT + 0.52 + i * rh;
    hline(s, MX + 0.35, y, CW_ - 0.7, "E3E4E3");
    dot(s, MX + 0.35, y + rh / 2 - 0.08, 0.16, types[r[4]]);
    mono(s, r[0].toUpperCase(), { x: MX + 0.62, y, w: 1.3, h: rh, fontSize: 12, color: INK, valign: "middle" });
    T(s, r[1], { x: MX + 1.95, y, w: 3.25, h: rh, fontSize: 15, bold: true, valign: "middle" });
    T(s, r[2], { x: MX + 5.25, y, w: 5.2, h: rh, fontSize: 13.5, color: INK2, valign: "middle" });
    T(s, r[3], { x: MX + 10.55, y, w: 1.0, h: rh, fontSize: 13.5, color: INK2, valign: "middle" });
  });
  let lx = MX;
  Object.entries(types).forEach(([k, c]) => {
    dot(s, lx, CB - 0.22, 0.16, c);
    T(s, k, { x: lx + 0.25, y: CB - 0.3, w: 1.6, h: 0.32, fontSize: 13, color: INK2, valign: "middle" });
    lx += 1.95;
  });
  s.addNotes(notes);
};
calDet("· enero", "Enero.", "Arrancamos el plan, entregamos el arco y la primera parte de la barra.", [
  ["11 ene", "Arranque del plan", "Presentamos el plan al equipo y aprobamos las metas.", "Víctor", "Revisión"],
  ["15 ene", "Todos checan en Celioh", "Desde hoy todos registran entrada y salida en la app.", "Víctor", "Meta"],
  ["22 ene", "Entrega: arco del Comedor 1", "Entregamos el arco publicitario del Comedor 1 de KuNalé.", "Ricardo", "Proyecto"],
  ["29 ene", "Entrega: barra C1 · parte 1", "Termina la primera parte de la restauración de la barra.", "Alan", "Proyecto"],
  ["29 ene", "Vacante: ventas", "Publicamos el anuncio para buscar a la persona de ventas.", "Víctor", "Contratación"],
  ["29 ene", "Elegir contador", "Registro, marca y cómo llevar cobros y gastos.", "Víctor", "Meta"],
], "Enero. El arco y la primera parte de la barra del Comedor 1 de KuNalé empiezan en diciembre de 2026.");
calDet("· febrero y marzo", "Febrero y marzo.", "Registramos empresa y marca, damos de alta al equipo y terminamos los comedores.", [
  ["05 feb", "Primer cierre de mes", "Sabemos cuánto entró, salió y quedó en enero.", "Víctor", "Meta"],
  ["12 feb", "Capacitación", "Primer curso o taller del año para todo el equipo.", "Alan", "Equipo"],
  ["26 feb", "Registro de NEMBO", "NEMBO queda registrada como empresa.", "Víctor", "Meta"],
  ["01 mar", "Llega: ventas", "Empieza la persona de ventas, ya dada de alta.", "Víctor", "Contratación"],
  ["12 mar", "Marca NEMBO", "Pedimos el registro de la marca. Puede tardar meses en salir.", "Víctor", "Meta"],
  ["15 mar", "Altas del equipo", "Damos de alta a los 6 chicos en el Seguro Social.", "Víctor", "Equipo"],
  ["19 mar", "Entrega: barra C2", "Instalamos la barra nueva del Comedor 2 de KuNalé.", "Alan", "Proyecto"],
  ["26 mar", "Entrega: barra C1 · parte 2", "Terminamos de restaurar la barra del Comedor 1.", "Alan", "Proyecto"],
  ["26 mar", "Caso de estudio 1", "Subimos al sitio web el arco o una barra, con fotos.", "Emilio", "Meta"],
], "Febrero y marzo. Fechas de registro y altas propuestas; confirmar con el contador.");
calDet("· T2", "De abril a junio.", "Primera revisión de metas, llega la persona de video y buscamos oficina.", [
  ["09 abr", "Revisión de 3 meses", "Vemos en el Excel si vamos bien con las metas.", "Víctor", "Revisión"],
  ["16 abr", "Vacante: video", "Publicamos el anuncio para buscar a la persona de video.", "Víctor", "Contratación"],
  ["14 may", "Buscar oficina", "Empezamos a visitar oficinas.", "Víctor", "Meta"],
  ["01 jun", "Llega: video", "Empieza a trabajar la persona de video.", "Víctor", "Contratación"],
  ["25 jun", "Caso de estudio 2", "Subimos al sitio web otro trabajo terminado.", "Emilio", "Meta"],
], "Segundo trimestre.");
calDet("· T3", "De julio a septiembre.", "Ajustamos metas, elegimos oficina y llega quien programa.", [
  ["09 jul", "Revisión de medio año", "Vemos medio año de resultados y ajustamos metas.", "Víctor", "Revisión"],
  ["16 jul", "Vacante: programador", "Publicamos el anuncio para buscar a quien programe.", "Víctor", "Contratación"],
  ["30 jul", "Elegir oficina", "Escogemos la oficina y la apartamos.", "Víctor", "Meta"],
  ["13 ago", "Capacitación", "Segundo curso o taller del año para todo el equipo.", "Alan", "Equipo"],
  ["01 sep", "Llega: programador", "Empieza a trabajar la persona de software y web.", "Víctor", "Contratación"],
  ["03 sep", "Vacante: decoración", "Publicamos el anuncio para la decoradora junior.", "Víctor", "Contratación"],
  ["24 sep", "Caso de estudio 3", "Subimos al sitio web otro trabajo terminado.", "Emilio", "Meta"],
], "Tercer trimestre.");
calDet("· T4", "De octubre a diciembre.", "Nos mudamos, llega decoración y cerramos el año.", [
  ["01 oct", "Mudanza", "Nos cambiamos a la oficina nueva.", "Víctor", "Meta"],
  ["04 oct", "Llega: decoración", "Empieza la decoradora junior, ya dada de alta.", "Víctor", "Contratación"],
  ["08 oct", "Revisión de 9 meses", "Vemos si nos da tiempo de cumplir antes de que acabe el año.", "Víctor", "Revisión"],
  ["12 nov", "Plan para 2028", "Empezamos a pensar las metas del siguiente año.", "Víctor", "Meta"],
  ["03 dic", "Caso de estudio 4", "Subimos al sitio web el último caso del año.", "Emilio", "Meta"],
  ["10 dic", "Cierre del año", "Revisamos resultados finales y celebramos lo logrado.", "Víctor", "Revisión"],
], "Cuarto trimestre. El 10 de diciembre se presentan los resultados finales del plan.");

// 25 · Seguimiento
{
  const s = content("03 · Cómo lo hacemos", "03 · Seguimiento", "Cómo sabremos si vamos bien.", "Cada tres meses, cuatro pasos.");
  const steps = [
    ["1", "Anotar", "Cada responsable registra sus números en el Excel del plan."],
    ["2", "Revisar", "El Excel compara contra la meta y marca cada una con un color."],
    ["3", "Decidir", "Nos reunimos en abril, julio, octubre y diciembre."],
    ["4", "Ajustar", "En julio ajustamos las metas con medio año de datos."],
  ];
  const gap = 0.2, cw = (CW_ - 3 * gap) / 4;
  steps.forEach((st, i) => {
    const x = MX + i * (cw + gap), dark = i === 0;
    card(s, x, CT, cw, 2.5, dark ? INK : WHITE, "Paso " + st[0], dark ? { type: "none" } : undefined);
    T(s, st[0], { x: x + 0.3, y: CT + 0.2, w: 1, h: 0.8, fontFace: HEAD, fontSize: 44, color: dark ? CLOUD : ACCENT });
    T(s, st[1], { x: x + 0.3, y: CT + 0.95, w: cw - 0.6, h: 0.5, fontFace: HEAD, fontSize: 24, color: dark ? WHITE : INK });
    T(s, st[2], { x: x + 0.3, y: CT + 1.48, w: cw - 0.6, h: 0.95, fontSize: 14.5, color: dark ? SOFT_ON_INK : INK2 });
  });
  const sy = CT + 2.75, sh = CB - sy;
  card(s, MX, sy, CW_, sh, WHITE, "Colores");
  mono(s, "QUÉ SIGNIFICA CADA COLOR", { x: MX + 0.35, y: sy + 0.22, w: 4, h: 0.3 });
  const st = [["Cumplida", "Ya llegamos a la meta.", ASOFT, TEAL_DK], ["En camino", "Vamos bien, falta poco.", CLOUD, INK], ["En riesgo", "Vamos atrasados: hay que actuar.", "FBE3E3", "8A1F1F"]];
  const sw = (CW_ - 0.7) / 3;
  st.forEach((v, i) => {
    const x = MX + 0.35 + i * sw;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: sy + 0.65, w: 1.7, h: 0.52, rectRadius: 0.26, fill: { color: v[2] }, line: { type: "none" } });
    T(s, v[0], { x, y: sy + 0.65, w: 1.7, h: 0.52, fontSize: 15, bold: true, color: v[3], align: "center", valign: "middle" });
    T(s, v[1], { x: x + 1.85, y: sy + 0.6, w: sw - 2.0, h: 0.62, fontSize: 14.5, color: INK2, valign: "middle" });
  });
  s.addNotes("Cumplida: 100 % o más de lo esperado. En camino: entre 80 % y 99 %. En riesgo: menos de 80 %.");
}

// 26 · Ejemplo
{
  const s = content("03 · Cómo lo hacemos", "03 · Ejemplo", "Cómo se lee el semáforo.", "Un ejemplo con la meta de empresas directas.");
  const steps = [
    ["La meta", "14", "empresas a fin de año"],
    ["Lo que llevamos", "12", "empresas en junio"],
    ["La cuenta", "12 ÷ 14", "= 86 % de la meta"],
  ];
  const gap = 0.5, cw = (CW_ - 3 * gap) / 4, chh = 2.4;
  steps.forEach((st, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, CT, cw, chh, WHITE, st[0]);
    mono(s, st[0].toUpperCase(), { x: x + 0.35, y: CT + 0.3, w: cw - 0.7, h: 0.3 });
    T(s, st[1], { x: x + 0.35, y: CT + 0.7, w: cw - 0.7, h: 1.0, fontFace: HEAD, fontSize: i === 2 ? 44 : 60, valign: "middle" });
    T(s, st[2], { x: x + 0.35, y: CT + 1.7, w: cw - 0.7, h: 0.5, fontSize: 16, color: INK2 });
    T(s, "→", { x: x + cw, y: CT + 0.85, w: gap, h: 0.7, fontSize: 30, color: MUTED, align: "center", valign: "middle" });
  });
  const rx = MX + 3 * (cw + gap), rw = cw;
  card(s, rx, CT, rw, chh, CLOUD, "Resultado", { type: "none" });
  mono(s, "EL COLOR", { x: rx + 0.35, y: CT + 0.3, w: 2, h: 0.3, color: INK });
  T(s, "En camino", { x: rx + 0.35, y: CT + 0.75, w: rw - 0.5, h: 1.0, fontFace: HEAD, fontSize: 25, valign: "middle" });
  T(s, "Vamos bien, pero falta.", { x: rx + 0.35, y: CT + 1.7, w: rw - 0.7, h: 0.5, fontSize: 16, color: INK });
  simple(s, MX, CT + 2.65, CW_, CB - CT - 2.65, "Sin cuentas a mano: el Excel calcula solo. Basta con anotar el número de cada trimestre.");
  s.addNotes("En las metas que se van sumando (diseños, videos) el Excel compara contra la parte de la meta que corresponde a los meses que llevamos.");
}

// ======================================================= CIERRE
pres.addSection({ title: "04 · Dinero y riesgos" });
divider("04 · Dinero y riesgos", "04", "Dinero y riesgos.", "Costos por investigar, cómo cuidamos el dinero y el plan B.")
  .addNotes("Sección para socios. Los montos se llenan en la hoja Presupuesto 2027 del Excel.");

// Costos por investigar
{
  const s = content("04 · Dinero y riesgos", "04 · Costos", "Costos que vamos a investigar.", "Antes de gastar, sabemos cuánto cuesta. Sin adivinar.");
  const groups = [
    ["Personas", ACCENT, ["Sueldo: ventas", "Sueldo: video", "Sueldo: programación", "Sueldo: decoración", "Seguro Social del equipo"]],
    ["Trámites", GOLD, ["Contador", "Registro de la empresa", "Registro de la marca"]],
    ["Oficina y equipo", INK, ["Renta de la oficina", "Mudanza y muebles", "Capacitación"]],
  ];
  const gap = 0.2, cw = (CW_ - 2 * gap) / 3, ch = 2.5;
  groups.forEach((g, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, CT, cw, ch, WHITE, "Costos " + g[0]);
    dot(s, x + 0.3, CT + 0.33, 0.2, g[1]);
    T(s, g[0], { x: x + 0.62, y: CT + 0.2, w: cw - 0.9, h: 0.45, fontFace: HEAD, fontSize: 20, valign: "middle" });
    g[2].forEach((t, j) => {
      const y = CT + 0.75 + j * 0.34;
      T(s, t, { x: x + 0.62, y, w: cw - 0.9, h: 0.32, fontSize: 15, color: INK2, valign: "middle" });
    });
  });
  const y2 = CT + ch + 0.2, h2 = CB - y2;
  card(s, MX, y2, CW_, h2, INK, "Cuándo lo sabremos", { type: "none" });
  mono(s, "CUÁNDO LO SABREMOS", { x: MX + 0.35, y: y2 + 0.22, w: 5, h: 0.3, color: CLOUD });
  const when = [["ENERO", "El contador nos dice cuánto cuestan los trámites y el Seguro Social."], ["ANTES DE CADA VACANTE", "Investigamos cuánto se paga en Monterrey por cada puesto."], ["MAYO", "Al buscar oficina, comparamos rentas, mudanza y muebles."]];
  const ww = (CW_ - 0.7 - 2 * 0.3) / 3;
  when.forEach((w2, i) => {
    const x = MX + 0.35 + i * (ww + 0.3);
    mono(s, w2[0], { x, y: y2 + 0.62, w: ww, h: 0.28, fontSize: 11, color: GOLD });
    T(s, w2[1], { x, y: y2 + 0.92, w: ww, h: h2 - 1.0, fontSize: 14, color: WHITE });
  });
  s.addNotes("Todavía no tenemos los montos. Cada costo se investiga en la fecha indicada y se anota en la hoja Presupuesto 2027 del Excel, que hace las cuentas sola.");
}

// Cómo lo pagamos
{
  const s = content("04 · Dinero y riesgos", "04 · Cómo lo pagamos", "Crecer sin arriesgar.", "Primero, orden en las cuentas. Después, el gasto.");
  const steps = [
    ["1", "Saber cuánto ganamos", "En enero, el contador calcula cuánto cobró y gastó NEMBO en 2026."],
    ["2", "Llevar el control", "Meta 7: desde enero anotamos cobros y gastos y cerramos cada mes."],
    ["3", "Revisar cada 3 meses", "Junto con las metas: abril, julio y octubre."],
    ["4", "Pausar si no alcanza", "La siguiente contratación o la mudanza se recorren."],
  ];
  const gap = 0.2, cw = (CW_ - 3 * gap) / 4;
  steps.forEach((st, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, CT, cw, 2.45, WHITE, "Paso " + st[0]);
    T(s, st[0], { x: x + 0.3, y: CT + 0.15, w: 1, h: 0.6, fontFace: HEAD, fontSize: 36, color: ACCENT });
    T(s, st[1], { x: x + 0.3, y: CT + 0.75, w: cw - 0.6, h: 0.62, fontFace: HEAD, fontSize: 18 });
    T(s, st[2], { x: x + 0.3, y: CT + 1.4, w: cw - 0.6, h: 0.95, fontSize: 14, color: INK2 });
  });
  const y2 = CT + 2.7;
  card(s, MX, y2, CW_, CB - y2, INK, "Regla de oro", { type: "none" });
  cloud(s, "cloud-B5DFEF.png", MX + 0.4, y2 + 0.45, 1.0);
  mono(s, "REGLA DE ORO · PROPUESTA", { x: MX + 1.75, y: y2 + 0.3, w: 6, h: 0.3, color: CLOUD });
  T(s, "No contratamos ni rentamos oficina si lo que cobramos en el trimestre anterior no alcanza para pagarlo.",
    { x: MX + 1.75, y: y2 + 0.62, w: CW_ - 2.1, h: 0.85, fontSize: 19, bold: true, color: WHITE });
  s.addNotes("Propuesta para cuidar el dinero mientras no se conoce la ganancia de 2026. Las fechas de revisión coinciden con las revisiones de metas.");
}

// Riesgos y plan B
{
  const s = content("04 · Dinero y riesgos", "04 · Riesgos", "Si algo sale mal: plan B.", "Tres riesgos y cómo respondemos.");
  const rk = [
    ["KuNalé deja de trabajar con nosotros.", "14 de nuestros clientes llegan por KuNalé.", "Por eso la meta 1: más empresas directas, para no depender de uno solo."],
    ["No alcanza el dinero.", "Aún no sabemos cuánto ganamos en 2026.", "Regla de oro: pausamos la siguiente contratación o la mudanza."],
    ["Una contratación no funciona.", "La persona no se adapta o no da resultados.", "Periodo de prueba y no contratamos a la siguiente hasta que funcione."],
  ];
  const gap = 0.24, cw = (CW_ - 2 * gap) / 3, ch = CB - CT;
  rk.forEach((r, i) => {
    const x = MX + i * (cw + gap), y = CT;
    card(s, x, y, cw, ch, WHITE, "Riesgo " + (i + 1));
    T(s, String(i + 1), { x: x + 0.35, y: y + 0.25, w: 0.8, h: 0.8, fontFace: HEAD, fontSize: 44, color: GOLD });
    T(s, r[0], { x: x + 0.35, y: y + 1.1, w: cw - 0.7, h: 0.8, fontFace: HEAD, fontSize: 21 });
    T(s, r[1], { x: x + 0.35, y: y + 1.92, w: cw - 0.7, h: 0.6, fontSize: 14, color: MUTED });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.25, y: y + 2.65, w: cw - 0.5, h: ch - 2.9, rectRadius: 0.12, fill: { color: ASOFT }, line: { type: "none" } });
    T(s, [{ text: "Plan B: ", options: { bold: true, color: TEAL_DK } }, { text: r[2], options: { color: INK } }],
      { x: x + 0.45, y: y + 2.65, w: cw - 0.9, h: ch - 2.9, fontSize: 15, valign: "middle" });
  });
  s.addNotes("Riesgos principales del plan y su respuesta. No mostrar a clientes.");
}

pres.addSection({ title: "Cierre" });

// 27 · Decisiones
{
  const s = content("Cierre", "05 · Decisiones", "Lo que decidimos juntos.", "Seis decisiones antes de arrancar.");
  const d = [
    ["¿Estamos de acuerdo con las metas?", "Revisar las metas y cambiar las que no nos convenzan.", "Socios y dirección"],
    ["¿Cuánto ganamos en 2026?", "El contador lo calcula en enero. Sin ese número no decidimos gastos.", "Dirección"],
    ["¿Contratamos a las 4 personas?", "Aprobar los puestos y cuánto se les va a pagar.", "Socios"],
    ["¿Cuánto pagamos de oficina?", "Definir renta y zona antes de empezar a buscar en mayo.", "Socios"],
    ["¿Qué aporta y decide cada socio?", "Dejar claro el papel de cada socio en 2027.", "Socios"],
    ["¿Arrancamos el 11 de enero?", "Confirmar la fecha y que todos checan en Celioh desde el 15.", "Dirección y equipo"],
  ];
  const rh = (CB - CT) / 6;
  d.forEach((it, i) => {
    const y = CT + i * rh;
    hline(s, MX, y, CW_, "C9CCCD");
    T(s, String(i + 1), { x: MX, y, w: 0.8, h: rh, fontFace: HEAD, fontSize: 34, color: ACCENT, valign: "middle" });
    T(s, it[0], { x: MX + 1.0, y: y + 0.05, w: 7.6, h: 0.4, fontFace: HEAD, fontSize: 20 });
    T(s, it[1], { x: MX + 1.0, y: y + 0.4, w: 7.6, h: 0.3, fontSize: 14, color: INK2 });
    pill(s, W - MX - 2.9, y + (rh - 0.36) / 2, it[2], ASOFT, TEAL_DK, 2.9, 0.36);
  });
  hline(s, MX, CB, CW_, "C9CCCD");
  s.addNotes("Con socios, cerrar con estas seis decisiones. Con el equipo, enfocarse en la 6. No mostrar a clientes.");
}

// 28 · Lo más importante
{
  const s = content("Cierre", "05 · Para recordar", "Para recordar.", "El plan en seis líneas.");
  const ideas = [
    "Pasar de 8 a 14 empresas directas.",
    "Terminar los comedores de KuNalé antes de abril.",
    "700 diseños, 24 videos y los menús de cada semana.",
    "Registrar empresa y marca, y dar de alta a todos.",
    "Contratar a 4, tener oficina y checar en Celioh.",
    "Llevar control de cada peso que entra y sale.",
  ];
  const lw = 7.6, rh = (CB - CT) / ideas.length;
  ideas.forEach((t, i) => {
    const y = CT + i * rh;
    hline(s, MX, y, lw, "C9CCCD");
    dot(s, MX, y + rh / 2 - 0.11, 0.22, i === 4 ? GOLD : ACCENT);
    T(s, t, { x: MX + 0.45, y, w: lw - 0.45, h: rh, fontFace: HEAD, fontSize: 21, valign: "middle" });
  });
  hline(s, MX, CB, lw, "C9CCCD");
  const x = MX + lw + 0.4, w = W - MX - x;
  card(s, x, CT, w, CB - CT, INK, "Archivos", { type: "none" });
  cloud(s, "cloud-B5DFEF.png", x + 0.4, CT + 0.4, 1.0);
  mono(s, "PARA SABER MÁS", { x: x + 0.4, y: CT + 1.25, w: w - 0.8, h: 0.3, color: CLOUD });
  T(s, SOCIO ? "El detalle está en:" : "Todo el detalle está en:", { x: x + 0.4, y: CT + 1.6, w: w - 0.8, h: 0.7, fontFace: HEAD, fontSize: 20, color: WHITE });
  T(s, [
    { text: "Excel del plan: metas, presupuesto, calendario y equipo.", options: { bullet: true, breakLine: true } },
    { text: SOCIO ? "La presentación completa, con el calendario mes por mes." : "Las láminas de calendario, mes por mes.", options: { bullet: true } },
  ], { x: x + 0.4, y: CT + 2.45, w: w - 0.8, h: 1.5, fontSize: 15, color: SOFT_ON_INK, paraSpaceAfter: 8 });
  s.addNotes("Resumen final. Para clientes, mostrar solo la lámina de cierre.");
}

// 29 · Cierre
{
  const s = pres.addSlide({ masterName: "NEMBO Portada", sectionTitle: "Cierre" });
  cloud(s, "cloud-1E3442.png", -1.6, 3.2, 7.4, "Nube de fondo");
  cloud(s, "cloud-B5DFEF.png", 10.7, 1.0, 1.4, "Nube cielo");
  mono(s, "PLAN 2027", { x: 5.2, y: 2.1, w: 7, h: 0.35, fontSize: 14, color: CLOUD });
  T(s, [{ text: "¿Listos para elevar ", options: { color: WHITE } }, { text: "2027?", options: { color: CLOUD } }],
    { x: 5.2, y: 2.5, w: 7.6, h: 2.2, fontFace: HEAD, fontSize: 70, lineSpacingMultiple: 0.86 });
  T(s, "Arrancamos el 11 de enero.", { x: 5.2, y: 4.85, w: 7, h: 0.5, fontSize: 22, color: SOFT_ON_INK });
  s.addImage({ path: A("nembo-white.png"), x: 5.2, y: 5.85, w: 1.5, h: 1.5 / 2.439, objectName: "Logotipo NEMBO" });
  mono(s, "NEMBO.COM.MX · MONTERREY", { x: 7.0, y: 5.95, w: 4, h: 0.4, fontSize: 12, color: "8C99A3", valign: "middle" });
  s.addNotes("Cierre. Con clientes, cambiar la frase por una invitación a trabajar juntos en 2027.");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("ok", OUT);
})();
