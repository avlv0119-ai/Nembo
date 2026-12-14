// Genera entregables/NEMBO_Plan2027_Presentacion.pptx
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/ba59d318-231e-4da3-b7fc-4b51df47be92_cc4cc2fa-d10c-42f5-9638-7a7087b3a1d9/pptx/scripts/apply_theme.js");

const OUT = path.join(__dirname, "..", "entregables", "NEMBO_Plan2027_Presentacion.pptx");
const A = (f) => path.join(__dirname, "deck_assets", f);

// ---------------------------------------------------------------- Tema NEMBO
const HEX = {
  ink: "091925", ink2: "3A4650", muted: "6C7378", faint: "9AA0A4",
  paper: "F4F3F0", white: "FFFFFF", surf2: "ECEAE5",
  accent: "008FA9", accentSoft: "D8EEF2", cloud: "B5DFEF", gold: "E8C36A", cream: "F4EFE2",
  inkSoft: "1E3442",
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

const W = 13.333, H = 7.5, MX = 0.7;
const CLOUD_R = 1472 / 912; // proporción de la nube

// ------------------------------------------------------------------ Layouts
pres.defineSlideMaster({
  title: "NEMBO Portada",
  background: { color: INK },
  objects: [],
});
pres.defineSlideMaster({
  title: "NEMBO Divisor",
  background: { color: INK },
  objects: [
    { image: { path: A("cloud-1E3442.png"), x: 7.4, y: 2.2, w: 7.6, h: 7.6 / CLOUD_R } },
    { image: { path: A("nembo-white.png"), x: MX, y: 0.55, w: 1.25, h: 1.25 / 2.439 } },
    { placeholder: { options: { name: "num", type: "body", x: MX, y: 2.35, w: 4, h: 0.5, fontFace: MONO, fontSize: 14, color: CLOUD, margin: 0, valign: "bottom" }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 2.9, w: 8.4, h: 1.9, fontSize: 60, color: WHITE, margin: 0, align: "left", valign: "top", lineSpacingMultiple: 0.9 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: MX, y: 4.95, w: 6.6, h: 1.0, fontSize: 18, color: CLOUD, margin: 0, valign: "top" }, text: "" } },
  ],
  slideNumber: { x: W - MX - 0.6, y: H - 0.5, w: 0.6, h: 0.3, fontFace: MONO, fontSize: 9, color: CLOUD, align: "right" },
});
pres.defineSlideMaster({
  title: "NEMBO Contenido",
  background: { color: PAPER },
  margin: [0.5, MX, 0.7, MX],
  objects: [
    { placeholder: { options: { name: "eyebrow", type: "body", x: MX, y: 0.45, w: 8, h: 0.3, fontFace: MONO, fontSize: 11, color: MUTED, margin: 0, charSpacing: 1.5 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 0.78, w: 11.9, h: 0.95, fontSize: 36, color: INK, margin: 0, align: "left", valign: "top", lineSpacingMultiple: 0.92 }, text: "" } },
    { image: { path: A("nembo-ink.png"), x: MX, y: H - 0.5, w: 0.62, h: 0.62 / 2.439 } },
    { text: { text: "PLAN 2027", options: { x: MX + 0.75, y: H - 0.52, w: 2, h: 0.3, fontFace: MONO, fontSize: 9, color: MUTED, margin: 0, valign: "middle" } } },
  ],
  slideNumber: { x: W - MX - 0.6, y: H - 0.52, w: 0.6, h: 0.3, fontFace: MONO, fontSize: 9, color: MUTED, align: "right" },
});

// ------------------------------------------------------------------ Helpers
const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, color: INK, fontSize: 14, valign: "top" }, o));
const mono = (s, text, o) => T(s, text, Object.assign({ fontFace: MONO, fontSize: 10, color: MUTED, charSpacing: 1.2 }, o));
const card = (s, x, y, w, h, fill = WHITE, name, line) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x, y, w, h, rectRadius: 0.22, fill: { color: fill }, line: line || { color: "E3E4E3", width: 0.75 }, objectName: name,
});
const content = (section, eyebrow, title) => {
  const s = pres.addSlide({ masterName: "NEMBO Contenido", sectionTitle: section });
  s.addText(eyebrow.toUpperCase(), { placeholder: "eyebrow" });
  s.addText(title, { placeholder: "title" });
  return s;
};
const divider = (section, num, title, body) => {
  const s = pres.addSlide({ masterName: "NEMBO Divisor", sectionTitle: section });
  s.addText(num, { placeholder: "num" });
  s.addText(title, { placeholder: "title" });
  s.addText(body, { placeholder: "body" });
  return s;
};
const pill = (s, x, y, text, fill, color, w) => {
  const ww = w || 0.18 + text.length * 0.085;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: ww, h: 0.28, rectRadius: 0.14, fill: { color: fill }, line: { type: "none" } });
  T(s, text.toUpperCase(), { x, y, w: ww, h: 0.28, fontFace: MONO, fontSize: 9, color, align: "center", valign: "middle", charSpacing: 1 });
  return ww;
};

// ======================================================= APERTURA
pres.addSection({ title: "Apertura" });

// 1 · Portada
{
  const s = pres.addSlide({ masterName: "NEMBO Portada", sectionTitle: "Apertura" });
  s.addImage({ path: A("cloud-1E3442.png"), x: 6.9, y: 1.6, w: 8.6, h: 8.6 / CLOUD_R, objectName: "Nube de fondo" });
  s.addImage({ path: A("cloud-B5DFEF.png"), x: 10.35, y: 1.05, w: 1.7, h: 1.7 / CLOUD_R, objectName: "Nube cielo" });
  s.addImage({ path: A("nembo-white.png"), x: MX, y: 0.6, w: 1.9, h: 1.9 / 2.439, objectName: "Logotipo NEMBO" });
  mono(s, "PLAN ESTRATÉGICO · 2027", { x: MX, y: 2.75, w: 6, h: 0.35, fontSize: 13, color: CLOUD });
  T(s, [
    { text: "Elevamos a NEMBO hacia ", options: { color: WHITE } },
    { text: "2027.", options: { color: CLOUD } },
  ], { x: MX, y: 3.15, w: 8.6, h: 2.2, fontFace: THEME.headFontFace, fontSize: 66, lineSpacingMultiple: 0.88 });
  T(s, "Metas, equipo y calendario para el año en que pasamos de estudio joven a estudio que crece con método.",
    { x: MX, y: 5.45, w: 6.4, h: 0.9, fontSize: 17, color: "C9D2D8" });
  mono(s, "ESTUDIO CREATIVO · MONTERREY · ENERO 2027", { x: MX, y: H - 0.65, w: 7, h: 0.3, fontSize: 10, color: "8C99A3" });
  s.addNotes("Abrimos con la idea central: 2027 es el año en que NEMBO crece con método. Esta presentación sirve para el equipo, los socios y los clientes; la lámina 2 indica qué partes mostrar a cada público.");
}

// 2 · Tres públicos
{
  const s = content("Apertura", "00 · Cómo usar esta presentación", "Una presentación, tres públicos.");
  T(s, "Es la misma base para todos. Según quién esté en la sala, se muestran u ocultan secciones completas.",
    { x: MX, y: 1.72, w: 7.5, h: 0.5, fontSize: 15, color: INK2 });
  const rows = [
    ["Apertura", "1–3", ["full", "full", "half"]],
    ["01 · Dónde estamos", "4–8", ["full", "full", "full"]],
    ["02 · Hacia dónde vamos", "9–11", ["full", "full", "none"]],
    ["03 · Cómo lo hacemos", "12–16", ["full", "full", "half"]],
    ["Decisiones", "17", ["half", "full", "none"]],
    ["Cierre", "18", ["full", "full", "full"]],
  ];
  const cols = ["Equipo", "Socios", "Clientes"];
  const x0 = MX, y0 = 2.5, rowH = 0.52, cx = [7.3, 9.1, 10.9];
  card(s, x0, y0 - 0.15, 11.93, 0.62 + rows.length * rowH + 0.15, WHITE, "Matriz");
  cols.forEach((c, i) => T(s, c, { x: cx[i] - 0.7, y: y0, w: 1.4, h: 0.4, fontSize: 14, bold: true, align: "center", valign: "middle" }));
  mono(s, "SECCIÓN", { x: x0 + 0.35, y: y0 + 0.08, w: 3, h: 0.3 });
  mono(s, "LÁMINAS", { x: x0 + 4.3, y: y0 + 0.08, w: 1.5, h: 0.3 });
  rows.forEach((r, i) => {
    const y = y0 + 0.55 + i * rowH;
    s.addShape(pres.shapes.LINE, { x: x0 + 0.35, y, w: 11.23, h: 0, line: { color: "E3E4E3", width: 0.75 } });
    T(s, r[0], { x: x0 + 0.35, y, w: 3.8, h: rowH, fontSize: 15, bold: true, valign: "middle" });
    mono(s, r[1], { x: x0 + 4.3, y, w: 1.4, h: rowH, fontSize: 12, color: INK2, valign: "middle" });
    r[2].forEach((st, j) => {
      const d = 0.24, x = cx[j] - d / 2, yy = y + (rowH - d) / 2;
      if (st === "full") s.addShape(pres.shapes.OVAL, { x, y: yy, w: d, h: d, fill: { color: ACCENT }, line: { type: "none" } });
      else if (st === "half") s.addShape(pres.shapes.OVAL, { x, y: yy, w: d, h: d, fill: { color: WHITE }, line: { color: ACCENT, width: 2 } });
      else s.addShape(pres.shapes.LINE, { x: cx[j] - 0.1, y: y + rowH / 2, w: 0.2, h: 0, line: { color: "B8BCBE", width: 1.5 } });
    });
  });
  const ly = 6.45;
  s.addShape(pres.shapes.OVAL, { x: MX, y: ly + 0.05, w: 0.18, h: 0.18, fill: { color: ACCENT }, line: { type: "none" } });
  T(s, "Se muestra", { x: MX + 0.28, y: ly, w: 1.6, h: 0.3, fontSize: 12, color: INK2, valign: "middle" });
  s.addShape(pres.shapes.OVAL, { x: MX + 1.75, y: ly + 0.05, w: 0.18, h: 0.18, fill: { color: WHITE }, line: { color: ACCENT, width: 1.5 } });
  T(s, "En parte: clientes ven la portada y los puestos nuevos; el equipo, las decisiones si aplica", { x: MX + 2.03, y: ly, w: 7.4, h: 0.3, fontSize: 12, color: INK2, valign: "middle" });
  s.addShape(pres.shapes.LINE, { x: MX + 9.55, y: ly + 0.14, w: 0.18, h: 0, line: { color: "B8BCBE", width: 1.5 } });
  T(s, "Se oculta", { x: MX + 9.85, y: ly, w: 1.6, h: 0.3, fontSize: 12, color: INK2, valign: "middle" });
  s.addNotes("Para ocultar una sección en PowerPoint: clic derecho sobre la sección en el panel de miniaturas > Ocultar diapositivas. Con clientes no se muestran metas internas ni el organigrama con nombres.");
}

// 3 · Resumen
{
  const s = content("Apertura", "00 · Resumen", "2027 en una lámina.");
  const items = [
    ["20", "marcas activas", "Crecer la cartera", "De 14 a 20 marcas, con 8 clientes nuevos y 60 % de clientes que vuelven a contratar.", ACCENT, WHITE],
    ["700", "diseños entregados", "Producir más y a tiempo", "24 videos, 8 eventos corporativos y 90 % de entregas en la fecha acordada.", WHITE, INK],
    ["10", "personas en el equipo", "Fortalecer el equipo", "3 contrataciones: cuentas y ventas, producción audiovisual, y software y web.", INK, WHITE],
  ];
  const cw = 3.81, gap = 0.24, y = 1.95, ch = 4.3;
  items.forEach((it, i) => {
    const x = MX + i * (cw + gap);
    const dark = it[4] !== WHITE;
    card(s, x, y, cw, ch, it[4], "Objetivo " + (i + 1), dark ? { type: "none" } : undefined);
    mono(s, "0" + (i + 1) + " · OBJETIVO", { x: x + 0.4, y: y + 0.38, w: 3, h: 0.3, color: dark ? (i === 0 ? ASOFT : CLOUD) : MUTED });
    T(s, it[2], { x: x + 0.4, y: y + 0.75, w: cw - 0.8, h: 0.5, fontFace: THEME.headFontFace, fontSize: 22, color: it[5] });
    T(s, it[0], { x: x + 0.4, y: y + 1.55, w: cw - 0.8, h: 1.25, fontFace: THEME.headFontFace, fontSize: 80, color: it[5], valign: "bottom" });
    T(s, it[1], { x: x + 0.4, y: y + 2.8, w: cw - 0.8, h: 0.35, fontSize: 15, bold: true, color: it[5] });
    T(s, it[3], { x: x + 0.4, y: y + 3.2, w: cw - 0.8, h: 0.95, fontSize: 14, color: dark ? (i === 0 ? WHITE : "C9D2D8") : INK2 });
  });
  mono(s, "METAS PROPUESTAS · POR VALIDAR EN LA SESIÓN DE ARRANQUE", { x: MX, y: 6.42, w: 8, h: 0.3 });
  s.addNotes("Tres objetivos y una cifra para cada uno. Las metas son una propuesta: se validan en la sesión de arranque del 11 de enero.");
}

// ======================================================= 01 DÓNDE ESTAMOS
pres.addSection({ title: "01 · Dónde estamos" });
divider("01 · Dónde estamos", "01", "Dónde estamos.", "Dos años de NEMBO: de 2024 a 2026.")
  .addNotes("Primera sección: el punto de partida. Sirve para los tres públicos.");

// 5 · Tracción
{
  const s = content("01 · Dónde estamos", "01 · Punto de partida", "Un estudio joven con tracción real.");
  T(s, "Nacimos en 2024. En dos años hicimos más de mil diseños, produjimos eventos corporativos para TRMX y Aisin, y construimos identidades completas para KuNalé, Kuma y Compadres de Parrilla.",
    { x: MX, y: 1.72, w: 6.2, h: 1.1, fontSize: 15, color: INK2 });
  const k = [["1000+", "Diseños realizados"], ["6+", "Eventos producidos"], ["14", "Marcas activas"], ["7", "Personas en el equipo"]];
  k.forEach((it, i) => {
    const x = MX + (i % 2) * 3.15, y = 3.15 + Math.floor(i / 2) * 1.6;
    s.addShape(pres.shapes.LINE, { x, y, w: 2.9, h: 0, line: { color: "C9CCCD", width: 0.75 } });
    T(s, it[0], { x, y: y + 0.15, w: 2.9, h: 0.9, fontFace: THEME.headFontFace, fontSize: 48, valign: "middle", color: i === 0 ? ACCENT : INK });
    T(s, it[1], { x, y: y + 1.05, w: 2.9, h: 0.3, fontSize: 13, color: MUTED });
  });
  s.addImage({ path: A("img-aisin.png"), x: 7.25, y: 1.72, w: 5.38, h: 5.38 / (1292 / 1125), objectName: "Video I love my work · Aisin" });
  mono(s, "VIDEO «I ♡ MY WORK» · AISIN", { x: 7.25, y: 1.72 + 5.38 / (1292 / 1125) + 0.1, w: 5, h: 0.25, fontSize: 9 });
  mono(s, "FUENTES: NEMBO.COM.MX · PRENÓMINA CELIOH, DIC 2026", { x: MX, y: 6.42, w: 6.2, h: 0.25, fontSize: 9 });
  s.addNotes("Cifras públicas del sitio web. El equipo de 7 personas viene de la prenómina de Celioh de diciembre de 2026.");
}

// 6 · Qué hacemos
{
  const s = content("01 · Dónde estamos", "01 · Qué hacemos hoy", "Soluciones creativas para cada marca.");
  const svc = [
    ["Branding", "Identidades memorables que conectan con su audiencia."],
    ["Comunicación externa", "Estrategias para posicionar la marca y llegar a nuevos clientes."],
    ["Comunicación interna", "Cultura organizacional y engagement del equipo."],
    ["Eventos corporativos", "Experiencias que refuerzan el mensaje de marca."],
    ["Páginas web", "Sitios claros, rápidos y hechos para celular."],
  ];
  const y0 = 1.85, rh = 0.84;
  svc.forEach((v, i) => {
    const y = y0 + i * rh;
    s.addShape(pres.shapes.LINE, { x: MX, y, w: 7.3, h: 0, line: { color: "C9CCCD", width: 0.75 } });
    mono(s, "0" + (i + 1), { x: MX, y, w: 0.6, h: rh, valign: "middle", fontSize: 11 });
    T(s, v[0], { x: MX + 0.65, y, w: 3.3, h: rh, fontFace: THEME.headFontFace, fontSize: 22, valign: "middle" });
    T(s, v[1], { x: MX + 4.05, y, w: 3.25, h: rh, fontSize: 13, color: INK2, valign: "middle" });
  });
  s.addShape(pres.shapes.LINE, { x: MX, y: y0 + 5 * rh, w: 7.3, h: 0, line: { color: "C9CCCD", width: 0.75 } });
  // Tarjetas laterales
  const x = 8.45, w = 4.18;
  card(s, x, 1.85, w, 1.95, WHITE, "También diseñamos");
  mono(s, "TAMBIÉN", { x: x + 0.35, y: 2.12, w: 3, h: 0.3 });
  T(s, "Diseño de producto, uniformes e impresión.", { x: x + 0.35, y: 2.45, w: w - 0.7, h: 0.75, fontFace: THEME.headFontFace, fontSize: 19 });
  T(s, "Bolsos, mandiles, filipinas, cajas, bolsas y lanyards.", { x: x + 0.35, y: 3.2, w: w - 0.7, h: 0.45, fontSize: 13, color: INK2 });
  card(s, x, 4.0, w, 2.05, INK, "Celioh", { type: "none" });
  mono(s, "PRODUCTO PROPIO", { x: x + 0.35, y: 4.27, w: 3, h: 0.3, color: CLOUD });
  T(s, "Celioh", { x: x + 0.35, y: 4.58, w: w - 0.7, h: 0.5, fontFace: THEME.headFontFace, fontSize: 26, color: WHITE });
  T(s, "El reloj checador que vive en el teléfono del equipo: asistencia, solicitudes y prenómina en un solo lugar.",
    { x: x + 0.35, y: 5.1, w: w - 0.7, h: 0.85, fontSize: 13, color: "C9D2D8" });
  s.addNotes("Cinco servicios, más diseño de producto e impresión, y un producto propio de software: Celioh.");
}

// 7 · Marcas
{
  const s = content("01 · Dónde estamos", "01 · Clientes", "Marcas que confían en nosotros.");
  const logos = [
    ["trmxlogo.png", 5.838, "Tokai Rika México"], ["aisinlogo-recorte.png", 5.172, "Aisin"], ["kunalelogo.png", 3.532, "KuNalé"], ["kumalogo-recorte.png", 3.145, "Kuma"],
    ["compadreslogo-recorte.png", 2.407, "Compadres de Parrilla"], ["sonadoreslogo.png", 2.802, "Soñadores Teatro"], ["aymalogo-recorte.png", 1.504, "Ayma"], ["weldulogo.png", 3.575, "Weldu"],
  ];
  const cw = 2.86, ch = 1.95, gap = 0.17, y0 = 1.95;
  logos.forEach((l, i) => {
    const x = MX + (i % 4) * (cw + gap), y = y0 + Math.floor(i / 4) * (ch + gap);
    card(s, x, y, cw, ch, WHITE, "Tarjeta " + l[2]);
    let lw = 1.9, lh = lw / l[1];
    if (lh > 0.95) { lh = 0.95; lw = lh * l[1]; }
    s.addImage({ path: A(l[0]), x: x + (cw - lw) / 2, y: y + (ch - 0.3 - lh) / 2, w: lw, h: lh, altText: "Logotipo " + l[2], objectName: "Logo " + l[2] });
    mono(s, l[2].toUpperCase(), { x: x + 0.2, y: y + ch - 0.42, w: cw - 0.4, h: 0.25, fontSize: 8.5, align: "center" });
  });
  T(s, "Industria automotriz, alimentos, entretenimiento y tecnología: 14 marcas activas al cierre de 2026.",
    { x: MX, y: 6.25, w: 9, h: 0.4, fontSize: 14, color: INK2 });
  s.addNotes("Logotipos tal como aparecen en nembo.com.mx, sin alterar colores ni proporciones.");
}

// 8 · KuNalé
{
  const s = content("01 · Dónde estamos", "01 · Caso de cliente", "KuNalé: una identidad completa.");
  T(s, "De la marca al uniforme y al empaque: un mismo sistema visual en cada punto de contacto.",
    { x: MX, y: 1.72, w: 5.2, h: 0.75, fontSize: 15, color: INK2 });
  const parts = [
    ["Identidad", "Logotipo, manual de marca y sistema gráfico."],
    ["Uniformes", "Mandiles, filipina de chef y cofia de cocina."],
    ["Impresión", "Cajas de empaque, bolsas courier y lanyards."],
    ["Video", "«KuNalé con propósito»."],
  ];
  parts.forEach((p, i) => {
    const y = 2.7 + i * 0.88;
    s.addShape(pres.shapes.LINE, { x: MX, y, w: 5.2, h: 0, line: { color: "C9CCCD", width: 0.75 } });
    T(s, p[0], { x: MX, y: y + 0.14, w: 1.6, h: 0.6, fontFace: THEME.headFontFace, fontSize: 18 });
    T(s, p[1], { x: MX + 1.7, y: y + 0.16, w: 3.5, h: 0.6, fontSize: 13, color: INK2 });
  });
  const gx = 6.23, gw = 6.4;
  s.addImage({ path: A("img-kunale-brand.png"), x: gx, y: 1.72, w: gw, h: gw / (1600 / 637), objectName: "KuNalé identidad" });
  const sw = (gw - 0.2) / 2, sh = sw / (1187 / 900), sy = 1.72 + gw / (1600 / 637) + 0.2;
  s.addImage({ path: A("img-kunale-mandil.png"), x: gx, y: sy, w: sw, h: sh, objectName: "KuNalé mandil" });
  s.addImage({ path: A("img-kunale-cajas.png"), x: gx + sw + 0.2, y: sy, w: sw, h: sh, objectName: "KuNalé cajas" });
  mono(s, "MATERIALES DE KUNALÉ DESARROLLADOS POR NEMBO · NEMBO.COM.MX", { x: gx, y: sy + sh + 0.1, w: gw, h: 0.25, fontSize: 9 });
  s.addNotes("Caso KuNalé: la marca del cliente se muestra con sus colores y materiales originales; el marco de la lámina es de NEMBO.");
}

// ======================================================= 02 HACIA DÓNDE VAMOS
pres.addSection({ title: "02 · Hacia dónde vamos" });
divider("02 · Hacia dónde vamos", "02", "Hacia dónde vamos.", "Metas 2027 en ingresos y clientes, producción y equipo.")
  .addNotes("Segunda sección: las metas. Para equipo y socios; no se muestra a clientes.");

// 10 · Metas por área
{
  const s = content("02 · Hacia dónde vamos", "02 · Indicadores", "Las metas, área por área.");
  const areas = [
    ["Ingresos y clientes", ACCENT, [["Facturación", "+30 %", "vs. 2026"], ["Marcas activas", "20", "hoy 14"], ["Clientes nuevos", "8", "2 por trimestre"], ["Vuelven a contratar", "60 %", "de los clientes 2026"]]],
    ["Producción", INK, [["Diseños entregados", "700", "≈ 500 al año hoy"], ["Videos", "24", "2 al mes"], ["Eventos corporativos", "8", "6+ desde 2024"], ["Entregas a tiempo", "90 %", "en la fecha acordada"]]],
    ["Equipo", GOLD, [["Contrataciones", "3", "mar · jun · sep"], ["Plantilla al cierre", "10", "hoy 7"], ["Capacitación", "20 h", "por persona"], ["Asistencia en Celioh", "95 %", "días con checada"]]],
  ];
  const cw = 3.81, gap = 0.24, y = 1.85, ch = 4.4;
  areas.forEach((a, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, y, cw, ch, WHITE, "Área " + a[0]);
    s.addShape(pres.shapes.OVAL, { x: x + 0.35, y: y + 0.36, w: 0.2, h: 0.2, fill: { color: a[1] }, line: { type: "none" } });
    T(s, a[0], { x: x + 0.68, y: y + 0.24, w: cw - 1, h: 0.45, fontFace: THEME.headFontFace, fontSize: 19, valign: "middle" });
    a[2].forEach((m, j) => {
      const yy = y + 0.9 + j * 0.85;
      s.addShape(pres.shapes.LINE, { x: x + 0.35, y: yy, w: cw - 0.7, h: 0, line: { color: "E3E4E3", width: 0.75 } });
      T(s, m[0], { x: x + 0.35, y: yy + 0.12, w: 2.0, h: 0.32, fontSize: 13, bold: true });
      T(s, m[2], { x: x + 0.35, y: yy + 0.44, w: 2.0, h: 0.3, fontSize: 11, color: MUTED });
      T(s, m[1], { x: x + 2.2, y: yy + 0.08, w: cw - 2.55, h: 0.68, fontFace: THEME.headFontFace, fontSize: 30, align: "right", valign: "middle" });
    });
  });
  mono(s, "PROPUESTA POR VALIDAR · DETALLE Y SEGUIMIENTO EN NEMBO_PLAN2027_INDICADORES_Y_CALENDARIO.XLSX", { x: MX, y: 6.42, w: 11.9, h: 0.25, fontSize: 9 });
  s.addNotes("Doce de los catorce indicadores del Excel. Las metas de facturación y ticket dependen de las cifras de 2026, que aún faltan.");
}

// 11 · Equipo crece (gráfica)
{
  const s = content("02 · Hacia dónde vamos", "02 · Equipo", "El equipo crece cada trimestre.");
  s.addChart(pres.charts.BAR, [{ name: "Personas en el equipo", labels: ["Hoy", "T1 · mar", "T2 · jun", "T3 · sep", "T4 · dic"], values: [7, 8, 9, 10, 10] }], {
    x: MX, y: 1.85, w: 7.4, h: 4.45, barDir: "col", barGapWidthPct: 55,
    chartColors: [HEX.ink, HEX.accent, HEX.accent, HEX.accent, HEX.ink2],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontFace: "+mn-lt", dataLabelFontSize: 14, dataLabelColor: HEX.ink, dataLabelFontBold: true,
    catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 12, catAxisLabelColor: HEX.ink2, catAxisLineShow: false,
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 11, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: false, showTitle: false, objectName: "Gráfica plantilla",
  });
  const x = 8.65, w = 3.98;
  T(s, "De 7 a 10 personas.", { x, y: 1.95, w, h: 0.55, fontFace: THEME.headFontFace, fontSize: 24 });
  T(s, "Una contratación por trimestre, en el orden en que más impacto tiene en las metas.", { x, y: 2.55, w, h: 0.8, fontSize: 14, color: INK2 });
  const steps = [["MAR", "Cuentas y ventas", "Para llegar a 20 marcas y 8 clientes nuevos."], ["JUN", "Producción audiovisual", "Para 24 videos y 8 eventos."], ["SEP", "Software y web", "Para Celioh y las páginas web de clientes."]];
  steps.forEach((st, i) => {
    const y = 3.55 + i * 0.9;
    pill(s, x, y + 0.04, st[0], ASOFT, "005E70", 0.62);
    T(s, st[1], { x: x + 0.8, y, w: w - 0.8, h: 0.35, fontSize: 14, bold: true });
    T(s, st[2], { x: x + 0.8, y: y + 0.36, w: w - 0.8, h: 0.45, fontSize: 12, color: MUTED });
  });
  s.addNotes("La gráfica muestra la plantilla al cierre de cada trimestre según el calendario de contrataciones.");
}

// ======================================================= 03 CÓMO LO HACEMOS
pres.addSection({ title: "03 · Cómo lo hacemos" });
divider("03 · Cómo lo hacemos", "03", "Cómo lo hacemos.", "Equipo, puestos nuevos, calendario y seguimiento.")
  .addNotes("Tercera sección: cómo se ejecuta el plan.");

// 13 · Organigrama
{
  const s = content("03 · Cómo lo hacemos", "03 · Organigrama 2027", "Cinco áreas, una dirección.");
  const rootW = 3.0, rootX = (W - rootW) / 2, rootY = 1.75;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rootX, y: rootY, w: rootW, h: 0.78, rectRadius: 0.14, fill: { color: INK }, line: { type: "none" }, objectName: "Dirección" });
  mono(s, "DIRECCIÓN", { x: rootX, y: rootY + 0.1, w: rootW, h: 0.25, align: "center", color: CLOUD, fontSize: 9 });
  T(s, "Víctor Alfonso Leal Vélez", { x: rootX, y: rootY + 0.33, w: rootW, h: 0.35, align: "center", fontSize: 14, bold: true, color: WHITE });
  const cols = [
    ["Diseño Industrial", [["Alan Eliud Soria", "Gerente de Diseño Industrial", "lead"], ["Fernando Ayala", "Diseñador industrial"], ["Ricardo López", "Diseñador industrial junior"]]],
    ["Diseño Gráfico, Video y Redes", [["Montserrat Hernández García", "Diseñadora gráfica y editora de video"], ["Emilio de los Santos Robledo", "Diseñador gráfico y community manager"], ["Productor audiovisual", "Ingreso: junio", "new"]]],
    ["Decoración y Montaje", [["Mariel Garza Ramos", "Decoración y montaje en sitio"]]],
    ["Cuentas y Ventas", [["Ejecutivo de cuentas", "Ingreso: marzo", "new"]]],
    ["Software y Web", [["Desarrollador", "Ingreso: septiembre", "new"]]],
  ];
  const n = cols.length, gap = 0.12, CW = [2.2, 2.85, 2.25, 2.15, 2.0], busY = 2.78, headY = 2.98;
  const XS = CW.map((_, i) => MX + CW.slice(0, i).reduce((a, b) => a + b, 0) + gap * i);
  const centers = XS.map((x, i) => x + CW[i] / 2);
  const ln = { color: "9AA0A4", width: 1 };
  s.addShape(pres.shapes.LINE, { x: W / 2, y: rootY + 0.78, w: 0, h: busY - rootY - 0.78, line: ln });
  s.addShape(pres.shapes.LINE, { x: centers[0], y: busY, w: centers[n - 1] - centers[0], h: 0, line: ln });
  cols.forEach((c, i) => {
    const x = XS[i], cw = CW[i];
    s.addShape(pres.shapes.LINE, { x: centers[i], y: busY, w: 0, h: headY - busY, line: ln });
    const isNewArea = c[1].every((p) => p[2] === "new");
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: headY, w: cw, h: 0.5, rectRadius: 0.25, fill: { color: isNewArea ? WHITE : ASOFT }, line: isNewArea ? { color: ACCENT, width: 1, dashType: "dash" } : { type: "none" }, objectName: "Área " + c[0] });
    T(s, c[0], { x: x + 0.08, y: headY, w: cw - 0.16, h: 0.5, align: "center", valign: "middle", fontSize: 11.5, bold: true, color: "005E70" });
    c[1].forEach((p, j) => {
      const y = headY + 0.66 + j * 0.9, nh = 0.8;
      const isNew = p[2] === "new", isLead = p[2] === "lead";
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x, y, w: cw, h: nh, rectRadius: 0.12, fill: { color: isNew ? PAPER : WHITE },
        line: isNew ? { color: ACCENT, width: 1.25, dashType: "dash" } : { color: isLead ? HEX.ink : "D5D7D8", width: isLead ? 1.5 : 0.75 },
        objectName: p[0],
      });
      T(s, p[0], { x: x + 0.15, y: y + 0.1, w: cw - 0.3, h: 0.32, fontSize: 12, bold: true, color: isNew ? ACCENT : INK });
      T(s, p[1], { x: x + 0.15, y: y + 0.42, w: cw - 0.3, h: 0.3, fontSize: 9.5, color: MUTED });
    });
  });
  // Leyenda
  const ly = 6.5;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: MX, y: ly, w: 0.36, h: 0.22, rectRadius: 0.05, fill: { color: WHITE }, line: { color: HEX.ink, width: 1.5 } });
  T(s, "Gerencia de área", { x: MX + 0.46, y: ly - 0.04, w: 2, h: 0.3, fontSize: 11, color: INK2, valign: "middle" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: MX + 2.3, y: ly, w: 0.36, h: 0.22, rectRadius: 0.05, fill: { color: PAPER }, line: { color: ACCENT, width: 1.25, dashType: "dash" } });
  T(s, "Puesto nuevo 2027", { x: MX + 2.76, y: ly - 0.04, w: 2, h: 0.3, fontSize: 11, color: INK2, valign: "middle" });
  T(s, "Fernando y Ricardo reportan a Alan. El resto del equipo reporta a dirección.", { x: MX + 5.0, y: ly - 0.04, w: 7, h: 0.3, fontSize: 11, color: MUTED, valign: "middle" });
  s.addNotes("Estructura confirmada en la entrevista. Los puestos con borde punteado se suman en 2027. No mostrar a clientes: incluye nombres del equipo.");
}

// 14 · Puestos nuevos
{
  const s = content("03 · Cómo lo hacemos", "03 · Puestos nuevos", "Tres puestos para crecer.");
  const roles = [
    ["MARZO", "Ejecutivo de cuentas y ventas", "Hoy nadie se dedica solo a los clientes. Este puesto atiende la cartera actual y abre cuentas nuevas.", ["20 marcas activas", "8 clientes nuevos", "60 % que vuelven"], ACCENT],
    ["JUNIO", "Productor audiovisual", "Graba y produce videos y eventos para que diseño se concentre en diseñar.", ["24 videos", "8 eventos", "90 % a tiempo"], INK],
    ["SEPTIEMBRE", "Desarrollador de software y web", "Mantiene y hace crecer Celioh, y desarrolla las páginas web de los clientes.", ["Páginas web", "Celioh", "Producto propio"], GOLD],
  ];
  const cw = 3.81, gap = 0.24, y = 1.85, ch = 4.45;
  roles.forEach((r, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, y, cw, ch, WHITE, "Puesto " + r[1]);
    s.addImage({ path: A(i === 0 ? "cloud-008FA9.png" : i === 1 ? "cloud-1E3442.png" : "cloud-B5DFEF.png"), x: x + 0.35, y: y + 0.38, w: 0.68, h: 0.68 / CLOUD_R });
    mono(s, "INGRESO · " + r[0], { x: x + 1.2, y: y + 0.43, w: 2.4, h: 0.3, fontSize: 9.5 });
    T(s, r[1], { x: x + 0.35, y: y + 0.95, w: cw - 0.7, h: 0.85, fontFace: THEME.headFontFace, fontSize: 21, valign: "top" });
    T(s, r[2], { x: x + 0.35, y: y + 1.85, w: cw - 0.7, h: 1.2, fontSize: 13.5, color: INK2 });
    mono(s, "APOYA LAS METAS", { x: x + 0.35, y: y + 3.1, w: 3, h: 0.25, fontSize: 9 });
    let px = x + 0.35, py = y + 3.42;
    r[3].forEach((t) => {
      const pw = 0.26 + t.length * 0.07;
      if (px + pw > x + cw - 0.3) { px = x + 0.35; py += 0.38; }
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px, y: py, w: pw, h: 0.3, rectRadius: 0.15, fill: { color: WHITE }, line: { color: "D5D7D8", width: 0.75 } });
      T(s, t, { x: px, y: py, w: pw, h: 0.3, fontSize: 10, bold: true, align: "center", valign: "middle" });
      px += pw + 0.1;
    });
  });
  s.addNotes("Cada puesto responde a metas concretas. Con clientes se puede mostrar como 'más capacidad para atenderte'.");
}

// 15 · Calendario
{
  const s = content("03 · Cómo lo hacemos", "03 · Calendario 2027", "El año, trimestre por trimestre.");
  const types = { "Contratación": ACCENT, "Revisión": CLOUD, "Meta": GOLD, "Equipo": INK2 };
  const qs = [
    ["T1", "ENE – MAR", [["11 ene", "Arranque del plan 2027", "Revisión"], ["15 ene", "Todos checan en Celioh", "Meta"], ["29 ene", "Vacante: cuentas y ventas", "Contratación"], ["12 feb", "Capacitación 1er semestre", "Equipo"], ["01 mar", "Ingreso: cuentas y ventas", "Contratación"]]],
    ["T2", "ABR – JUN", [["09 abr", "Revisión de indicadores T1", "Revisión"], ["16 abr", "Vacante: audiovisual", "Contratación"], ["01 jun", "Ingreso: audiovisual", "Contratación"]]],
    ["T3", "JUL – SEP", [["09 jul", "Revisión de medio año", "Revisión"], ["16 jul", "Vacante: software y web", "Contratación"], ["13 ago", "Capacitación 2º semestre", "Equipo"], ["01 sep", "Ingreso: software y web", "Contratación"]]],
    ["T4", "OCT – DIC", [["08 oct", "Revisión de indicadores T3", "Revisión"], ["12 nov", "Planeación 2028", "Meta"], ["10 dic", "Cierre y resultados 2027", "Revisión"]]],
  ];
  const cw = 2.87, gap = 0.14, y = 1.85, ch = 4.4;
  qs.forEach((q, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, y, cw, ch, WHITE, "Trimestre " + q[0]);
    T(s, q[0], { x: x + 0.28, y: y + 0.22, w: 1, h: 0.5, fontFace: THEME.headFontFace, fontSize: 26, valign: "middle" });
    mono(s, q[1], { x: x + 1.05, y: y + 0.22, w: 1.6, h: 0.5, valign: "middle", fontSize: 9.5, align: "right" });
    q[2].forEach((it, j) => {
      const yy = y + 0.88 + j * 0.68;
      s.addShape(pres.shapes.LINE, { x: x + 0.28, y: yy, w: cw - 0.56, h: 0, line: { color: "E3E4E3", width: 0.75 } });
      s.addShape(pres.shapes.OVAL, { x: x + 0.28, y: yy + 0.15, w: 0.15, h: 0.15, fill: { color: types[it[2]] }, line: { type: "none" } });
      mono(s, it[0].toUpperCase(), { x: x + 0.52, y: yy + 0.1, w: 1.2, h: 0.25, fontSize: 9.5, color: INK2 });
      T(s, it[1], { x: x + 0.52, y: yy + 0.33, w: cw - 0.7, h: 0.3, fontSize: 11.5, bold: true });
    });
  });
  let lx = MX;
  Object.entries(types).forEach(([k, c]) => {
    s.addShape(pres.shapes.OVAL, { x: lx, y: 6.47, w: 0.15, h: 0.15, fill: { color: c }, line: { type: "none" } });
    T(s, k, { x: lx + 0.24, y: 6.4, w: 1.5, h: 0.3, fontSize: 11, color: INK2, valign: "middle" });
    lx += 1.75;
  });
  s.addNotes("Quince hitos. El detalle editable con línea de tiempo está en la hoja Calendario 2027 del Excel.");
}

// 16 · Seguimiento
{
  const s = content("03 · Cómo lo hacemos", "03 · Seguimiento", "Cómo sabremos si vamos bien.");
  const steps = [
    ["01", "Capturar", "Cada trimestre, cada responsable captura sus resultados en el Excel del plan."],
    ["02", "Medir", "El archivo calcula el avance contra la meta y marca el estado de cada indicador."],
    ["03", "Revisar", "Dirección revisa con el equipo: 9 abr, 9 jul, 8 oct y 10 dic."],
    ["04", "Ajustar", "En julio se ajustan las metas con medio año de datos reales."],
  ];
  const cw = 2.86, gap = 0.17, y = 1.85;
  steps.forEach((st, i) => {
    const x = MX + i * (cw + gap);
    card(s, x, y, cw, 2.55, i === 0 ? INK : WHITE, "Paso " + st[0], i === 0 ? { type: "none" } : undefined);
    mono(s, st[0], { x: x + 0.3, y: y + 0.3, w: 1, h: 0.3, color: i === 0 ? CLOUD : MUTED, fontSize: 11 });
    T(s, st[1], { x: x + 0.3, y: y + 0.65, w: cw - 0.6, h: 0.5, fontFace: THEME.headFontFace, fontSize: 22, color: i === 0 ? WHITE : INK });
    T(s, st[2], { x: x + 0.3, y: y + 1.2, w: cw - 0.6, h: 1.2, fontSize: 13, color: i === 0 ? "C9D2D8" : INK2 });
  });
  // Semáforo
  const sy = 4.75;
  card(s, MX, sy, 11.93, 1.5, WHITE, "Semáforo");
  mono(s, "ESTADO DE CADA INDICADOR", { x: MX + 0.35, y: sy + 0.25, w: 4, h: 0.3 });
  const st = [["Cumplida", "100 % o más", ASOFT, "005E70"], ["En camino", "80 % a 99 %", CLOUD, INK], ["En riesgo", "Menos de 80 %", "FBE3E3", "8A1F1F"]];
  st.forEach((v, i) => {
    const x = MX + 0.35 + i * 3.85;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: sy + 0.68, w: 1.6, h: 0.5, rectRadius: 0.25, fill: { color: v[2] }, line: { type: "none" } });
    T(s, v[0], { x, y: sy + 0.68, w: 1.6, h: 0.5, fontSize: 14, bold: true, color: v[3], align: "center", valign: "middle" });
    T(s, v[1] + " de lo esperado", { x: x + 1.75, y: sy + 0.68, w: 1.95, h: 0.5, fontSize: 12, color: INK2, valign: "middle" });
  });
  s.addNotes("En los indicadores que se suman (diseños, videos) el avance se compara contra la parte proporcional de la meta según los trimestres capturados.");
}

// ======================================================= CIERRE
pres.addSection({ title: "Cierre" });

// 17 · Decisiones
{
  const s = content("Cierre", "04 · Decisiones", "Lo que necesitamos decidir.");
  const d = [
    ["Validar las metas propuestas", "Confirmar o ajustar los 14 indicadores antes del arranque.", "Socios y dirección"],
    ["Capturar las cifras de 2026", "Facturación y ticket promedio: sin ellas no se calculan dos metas.", "Dirección"],
    ["Aprobar las 3 contrataciones", "Perfil y presupuesto de cuentas, audiovisual y software.", "Socios"],
    ["Confirmar el arranque", "Sesión del 11 de enero y checado en Celioh desde el 15.", "Dirección y equipo"],
  ];
  d.forEach((it, i) => {
    const y = 1.9 + i * 1.08;
    s.addShape(pres.shapes.LINE, { x: MX, y, w: 11.93, h: 0, line: { color: "C9CCCD", width: 0.75 } });
    T(s, String(i + 1), { x: MX, y: y + 0.12, w: 0.8, h: 0.8, fontFace: THEME.headFontFace, fontSize: 40, color: ACCENT, valign: "middle" });
    T(s, it[0], { x: MX + 1.0, y: y + 0.16, w: 5.6, h: 0.42, fontFace: THEME.headFontFace, fontSize: 21 });
    T(s, it[1], { x: MX + 1.0, y: y + 0.6, w: 6.6, h: 0.35, fontSize: 13, color: INK2 });
    pill(s, W - MX - 2.6, y + 0.36, it[2], ASOFT, "005E70", 2.6);
  });
  s.addShape(pres.shapes.LINE, { x: MX, y: 1.9 + 4 * 1.08, w: 11.93, h: 0, line: { color: "C9CCCD", width: 0.75 } });
  s.addNotes("Cuatro decisiones para cerrar la reunión con socios. Con el equipo, enfocarse en la 4.");
}

// 18 · Cierre
{
  const s = pres.addSlide({ masterName: "NEMBO Portada", sectionTitle: "Cierre" });
  s.addImage({ path: A("cloud-1E3442.png"), x: -1.6, y: 3.2, w: 7.4, h: 7.4 / CLOUD_R, objectName: "Nube de fondo" });
  s.addImage({ path: A("cloud-B5DFEF.png"), x: 10.7, y: 1.0, w: 1.4, h: 1.4 / CLOUD_R, objectName: "Nube cielo" });
  mono(s, "PLAN 2027 · SIGUIENTE PASO", { x: 5.2, y: 2.3, w: 7, h: 0.35, fontSize: 13, color: CLOUD });
  T(s, [{ text: "¿Listos para elevar ", options: { color: WHITE } }, { text: "2027?", options: { color: CLOUD } }],
    { x: 5.2, y: 2.7, w: 7.4, h: 2.0, fontFace: THEME.headFontFace, fontSize: 60, lineSpacingMultiple: 0.88 });
  T(s, "Nos vemos el 11 de enero en la sesión de arranque.", { x: 5.2, y: 4.85, w: 7, h: 0.5, fontSize: 18, color: "C9D2D8" });
  s.addImage({ path: A("nembo-white.png"), x: 5.2, y: 5.85, w: 1.5, h: 1.5 / 2.439, objectName: "Logotipo NEMBO" });
  mono(s, "NEMBO.COM.MX · MONTERREY", { x: 7.0, y: 5.95, w: 4, h: 0.4, fontSize: 11, color: "8C99A3", valign: "middle" });
  s.addNotes("Cierre. Con clientes, cambiar la frase final por una invitación a trabajar juntos en 2027.");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("ok", OUT);
})();
