// Збірка презентації ПР №7 «Соціальні мережі» (pptxgenjs).
// Анімації, переходи і колонтитул дописує postprocess.py.
const pptxgen = require("pptxgenjs");
const React = require("react");
const { renderToStaticMarkup } = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "raw.pptx";

// ---------- палітра (3 кольори + відтінки фону) ----------
const BG = "14213D", CARD = "22355E", WHITE = "FFFFFF", SOFT = "DCE4F2", ACC = "FFC93C";
const FONT = "Arial";
const NB = " "; // нерозривний пробіл

const THEME = {
  name: "Соцмережі ПР7",
  headFontFace: FONT,
  bodyFontFace: FONT,
  colors: {
    dk1: BG, lt1: WHITE, dk2: CARD, lt2: SOFT,
    accent1: ACC, accent2: SOFT, accent3: "2E4A7A", accent4: "F2A900", accent5: "8FA6CC", accent6: "FFE08A",
    hlink: ACC, folHlink: SOFT,
  },
};

// ---------- геометрія (13,333 × 7,5″) ----------
const W = 13.333, M = 0.6, CW = W - 2 * M; // 12,133
const CAP_Y = 6.12; // підписи рисунків
// заголовок 0,3–1,4 (≈20 %), вміст 1,6–6,5 (≈⅔), колонтитул 6,85–7,25 (≈10 %)

// ---------- іконки (Font Awesome через react-icons) ----------
async function icon(name, color, px = 384) {
  const Comp = fa[name];
  if (!Comp) throw new Error("no icon " + name);
  const svg = renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: px }));
  const buf = await sharp(Buffer.from(svg)).resize(px, px, { fit: "contain", background: { r: 0, g: 0, b: 0, alpha: 0 } }).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ---------- допоміжні ----------
let objCounter = 0;
const nm = (anim, label) => `${anim ? anim + "_" : "S_"}${label}_${++objCounter}`;

function card(slide, x, y, w, h, name, opts = {}) {
  slide.addShape("roundRect", {
    x, y, w, h, rectRadius: 0.12,
    fill: { color: opts.fill || CARD },
    line: opts.line ? { color: opts.line, width: opts.lineW || 2 } : { type: "none" },
    objectName: name,
  });
}

async function iconCircle(slide, cx, cy, d, iconName, anim, label, opts = {}) {
  slide.addShape("ellipse", {
    x: cx - d / 2, y: cy - d / 2, w: d, h: d,
    fill: { color: opts.fill || ACC }, line: { type: "none" },
    objectName: nm(anim, label + "Circle"),
  });
  const k = opts.k || 0.52;
  const s = d * k;
  slide.addImage({
    data: await icon(iconName, opts.iconColor || BG),
    x: cx - s / 2, y: cy - s / 2, w: s, h: s,
    altText: label, objectName: nm(anim, label + "Icon"),
  });
}

function caption(slide, text, y = CAP_Y) {
  slide.addText(text, {
    x: M, y, w: CW, h: 0.42, fontSize: 18, color: SOFT, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: nm(null, "Caption"),
  });
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
  pres.author = "Стоянов Ілля Олегович";
  pres.title = "Соціальні мережі: історія розвитку та їх роль у житті сучасної людини";
  pres.subject = "Практична робота №7, «Офісні технології»";
  pres.lang = "uk-UA";

  const slideNumber = { x: W - M - 1.2, y: 6.85, w: 1.2, h: 0.4, fontFace: FONT, fontSize: 16, color: SOFT, align: "right", valign: "middle" };

  pres.defineSlideMaster({
    title: "Титульний",
    background: { color: BG },
    slideNumber,
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: M, y: 2.25, w: CW, h: 1.55, fontFace: FONT, fontSize: 40, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "Заголовок і вміст",
    background: { color: BG },
    slideNumber,
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: M, y: 0.3, w: CW, h: 1.1, fontFace: FONT, fontSize: 40, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0 }, text: "" } },
    ],
  });

  const newSlide = (section, master = "Заголовок і вміст") => pres.addSlide({ masterName: master, sectionTitle: section });
  const setTitle = (s, t) => s.addText(t, { placeholder: "title" });

  // =====================================================================
  // 1. Титульний
  // =====================================================================
  pres.addSection({ title: "Вступ" });
  {
    const s = newSlide("Вступ", "Титульний");
    s.addText(`ВСП «Фаховий коледж зв’язку та інформатизації ДУІТЗ»`, {
      x: M, y: 0.35, w: CW, h: 0.45, fontSize: 18, color: SOFT, align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm(null, "College"),
    });
    await iconCircle(s, W / 2, 1.5, 1.05, "FaUsers", "A1", "Users");
    setTitle(s, "Соціальні мережі: історія розвитку та їх роль у житті сучасної людини");
    s.addText(`Практична робота №${NB}7 з дисципліни «Офісні технології»`, {
      x: M, y: 3.85, w: CW, h: 0.5, fontSize: 24, color: ACC, align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm("A1", "Subtitle"),
    });
    const cx = 3.67, cw = 6.0;
    card(s, cx, 4.6, cw, 1.5, nm("A2", "AuthorCard"));
    const row = (label, value) => [
      { text: label + " ", options: { color: SOFT } },
      { text: value, options: { color: WHITE, bold: true, breakLine: true } },
    ];
    s.addText([
      ...row("Виконав:", `Стоянов Ілля Олегович`),
      ...row("Група:", `З-21`),
      { text: "Керівник: ", options: { color: SOFT } },
      { text: "Катерина Сянська", options: { color: WHITE, bold: true } },
    ], {
      x: cx + 0.4, y: 4.6, w: cw - 0.6, h: 1.5, fontSize: 22, align: "left", valign: "middle", margin: 0,
      paraSpaceAfter: 2, isTextBox: true, objectName: nm("A2", "AuthorText"),
    });
    s.addText(`Одеса – 2026`, {
      x: M, y: 6.25, w: CW, h: 0.4, fontSize: 18, color: SOFT, align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm(null, "City"),
    });
    s.addNotes(
      "Добрий день. Тема моєї роботи — соціальні мережі: історія їх розвитку та роль у житті сучасної людини. " +
      "За оцінками DataReportal, наприкінці 2025 року соцмережами користувалися близько 5,66 млрд людей, тобто приблизно дві третини населення планети. " +
      "Тому тема актуальна для кожного, хто користується цифровими технологіями, і особливо для майбутніх ІТ-фахівців."
    );
  }

  // =====================================================================
  // 2. План
  // =====================================================================
  {
    const s = newSlide("Вступ");
    setTitle(s, "План презентації");
    const items = [
      "Що таке соціальна мережа",
      "Історія розвитку",
      "Провідні платформи та Україна",
      "Роль у житті людини",
      "Цифрова гігієна і висновки",
    ];
    const x0 = 3.2, d = 0.72, step = 0.95, y0 = 1.75;
    // з’єднувальна лінія між номерами
    s.addShape("line", {
      x: x0 + d / 2, y: y0 + d / 2, w: 0, h: step * (items.length - 1),
      line: { color: "3A5283", width: 2 }, objectName: nm(null, "PlanLine"),
    });
    items.forEach((t, i) => {
      const y = y0 + i * step;
      const a = "A" + (i + 1);
      s.addShape("ellipse", { x: x0, y, w: d, h: d, fill: { color: ACC }, line: { type: "none" }, objectName: nm(a, "Num") });
      s.addText(String(i + 1), {
        x: x0, y, w: d, h: d, fontSize: 24, bold: true, color: BG, align: "center", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "NumText"),
      });
      s.addText(t, {
        x: x0 + d + 0.35, y: y - 0.04, w: 7.6, h: d + 0.08, fontSize: 28, color: WHITE, align: "left", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Item"),
      });
    });
    s.addNotes(
      "Презентація складається з п’яти частин. Спочатку я дам визначення соціальної мережі, потім коротко покажу історію її розвитку в п’ять етапів. " +
      "Далі — найбільші платформи світу та особливості України. Після цього розгляну роль соцмереж у житті людини, їх можливості й ризики, і завершу правилами цифрової гігієни та висновками."
    );
  }

  // =====================================================================
  // 3. Що таке соціальна мережа
  // =====================================================================
  pres.addSection({ title: "Поняття та історія" });
  {
    const s = newSlide("Поняття та історія");
    setTitle(s, "Що таке соціальна мережа");
    const bx = 1.17, bw = W - 2 * bx;
    card(s, bx, 1.65, bw, 1.6, nm("A1", "DefBox"), { line: ACC, lineW: 2 });
    s.addText([
      { text: "Соціальна мережа", options: { bold: true, color: ACC } },
      { text: " — вебсервіс, де користувач створює профіль, формує список контактів і переглядає мережу зв’язків.", options: { color: WHITE } },
    ], {
      x: bx + 0.4, y: 1.65, w: bw - 0.8, h: 1.6, fontSize: 26, align: "left", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm("A1", "DefText"),
    });
    const cols = [
      ["FaIdCard", "Профіль"],
      ["FaAddressBook", "Список контактів"],
      ["FaProjectDiagram", "Мережа зв’язків"],
    ];
    const cxs = [W / 2 - 3.75, W / 2, W / 2 + 3.75];
    // тонкі стрілки між елементами — показують логіку «профіль → контакти → мережа»
    for (let i = 0; i < 2; i++) {
      s.addShape("line", {
        x: cxs[i] + 0.95, y: 4.35, w: 3.75 - 1.9, h: 0,
        line: { color: "3A5283", width: 2, endArrowType: "triangle" }, objectName: nm(null, "Arrow"),
      });
    }
    for (let i = 0; i < 3; i++) {
      const a = "A" + (i + 2);
      await iconCircle(s, cxs[i], 4.35, 1.35, cols[i][0], a, "Elem");
      s.addText(cols[i][1], {
        x: cxs[i] - 1.7, y: 5.15, w: 3.4, h: 0.55, fontSize: 24, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "ElemLabel"),
      });
    }
    caption(s, `За визначенням Д.${NB}Бойд та Н.${NB}Еллісон`);
    s.addNotes(
      "Найпоширеніше наукове визначення запропонували Д. Бойд та Н. Еллісон. Сайт соціальної мережі дає змогу створити публічний або напівпублічний профіль, сформувати список користувачів, з якими людину пов’язують стосунки, і переглядати власні та чужі зв’язки. " +
      "Отже, три ключові елементи — профіль, список контактів і мережа зв’язків. Соціальні мережі — лише один із різновидів ширшого класу соціальних медіа, поряд із блогами, відеохостингами та форумами."
    );
  }

  // =====================================================================
  // 4. Історія: п’ять етапів
  // =====================================================================
  {
    const s = newSlide("Поняття та історія");
    setTitle(s, "Історія розвитку: п’ять етапів");
    const stages = [
      ["1970–1990-ті", "Електронні спільноти", "BBS, Usenet, IRC", "FaServer"],
      ["1995–2003", "Перші профілі", "SixDegrees, Classmates", "FaIdCard"],
      ["2004–2010", "Масові платформи", "Facebook, YouTube", "FaUsers"],
      ["2010–2016", "Мобільна ера", "Instagram, Telegram", "FaMobileAlt"],
      [`з${NB}2016`, "Відео та ШІ", "TikTok, Reels", "FaVideo"],
    ];
    const cw = 2.3, gap = (CW - 5 * cw) / 4, lineY = 2.55;
    s.addShape("line", {
      x: M, y: lineY, w: CW, h: 0,
      line: { color: SOFT, width: 2, endArrowType: "triangle" }, objectName: nm(null, "TimeLine"),
    });
    for (let i = 0; i < 5; i++) {
      const [period, title, ex, ic] = stages[i];
      const a = "A" + (i + 1);
      const x = M + i * (cw + gap), cx = x + cw / 2;
      s.addText(period, {
        x, y: 1.6, w: cw, h: 0.5, fontSize: 22, bold: true, color: ACC, align: "center", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Period"),
      });
      s.addShape("ellipse", { x: cx - 0.17, y: lineY - 0.17, w: 0.34, h: 0.34, fill: { color: ACC }, line: { color: BG, width: 3 }, objectName: nm(a, "Dot") });
      card(s, x, 2.95, cw, 2.95, nm(a, "Card"));
      s.addImage({ data: await icon(ic, ACC), x: cx - 0.27, y: 3.15, w: 0.54, h: 0.54, altText: title, objectName: nm(a, "Icon") });
      s.addText(title, {
        x: x + 0.12, y: 3.8, w: cw - 0.24, h: 0.9, fontSize: 22, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Title"),
      });
      s.addText(ex, {
        x: x + 0.12, y: 4.8, w: cw - 0.24, h: 0.95, fontSize: 22, color: SOFT, align: "center", valign: "top", margin: 0, isTextBox: true,
        objectName: nm(a, "Examples"),
      });
    }
    caption(s, `Рис.${NB}1. Етапи розвитку соціальних мереж`);
    s.addNotes(
      "Історію соціальних мереж можна умовно поділити на п’ять етапів. Перший — електронні спільноти з 1970-х до початку 1990-х: BBS 1978 року, Usenet 1979 року та IRC 1988 року. " +
      "Другий етап, 1995–2003 роки, — перші сайти з профілями: Classmates і SixDegrees. З 2004 по 2010 рік з’являються масові платформи — Facebook, YouTube, Twitter. " +
      "Далі смартфони відкрили мобільну еру з Instagram і Telegram, а з 2016 року домінують рекомендаційне коротке відео, як у TikTok, та штучний інтелект."
    );
  }

  // =====================================================================
  // 5. Найбільші платформи світу (діаграма)
  // =====================================================================
  pres.addSection({ title: "Платформи та Україна" });
  {
    const s = newSlide("Платформи та Україна");
    setTitle(s, "Найбільші платформи світу");
    const labels = ["Facebook", "WhatsApp", "Instagram", "YouTube", "TikTok", "WeChat", "Telegram"];
    const values = [3.1, 3.0, 3.0, 2.5, 2.0, 1.4, 1.0];
    s.addChart(pres.charts.BAR, [{ name: "Місячна аудиторія, млрд", labels, values }], {
      x: M, y: 1.55, w: 8.2, h: 4.45,
      barDir: "bar", barGapWidthPct: 45,
      catAxisOrientation: "maxMin",
      chartColors: [ACC],
      showValue: true, dataLabelPosition: "outEnd", dataLabelColor: WHITE, dataLabelFontSize: 22, dataLabelFontBold: true,
      dataLabelFormatCode: "0.0", dataLabelFontFace: "+mn-lt",
      catAxisLabelColor: WHITE, catAxisLabelFontSize: 22, catAxisLabelFontFace: "+mn-lt",
      catAxisLineShow: false,
      valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 3.6,
      valGridLine: { style: "none" }, catGridLine: { style: "none" },
      showLegend: false, showTitle: false,
      plotArea: { fill: { color: BG } },
      objectName: nm("A1", "Chart"),
    });
    const kx = 9.25, kw = W - M - kx;
    card(s, kx, 1.7, kw, 4.15, nm("A2", "StatCard"));
    await iconCircle(s, kx + kw / 2, 2.5, 0.95, "FaGlobe", "A2", "Globe");
    s.addText(`5,66${NB}млрд`, {
      x: kx + 0.2, y: 3.1, w: kw - 0.4, h: 0.85, fontSize: 44, bold: true, color: ACC, align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm("A2", "StatNum"),
    });
    s.addText([
      { text: "користувачів соцмереж у світі — ", options: { color: WHITE } },
      { text: `68,7${NB}%`, options: { color: ACC, bold: true } },
      { text: " населення", options: { color: WHITE } },
    ], {
      x: kx + 0.3, y: 4.0, w: kw - 0.6, h: 1.6, fontSize: 22, align: "center", valign: "top", margin: 0, isTextBox: true,
      objectName: nm("A2", "StatText"),
    });
    caption(s, `Рис.${NB}2. Місячна аудиторія платформ, млрд осіб (DataReportal, Salesforce; 2025–2026)`);
    s.addNotes(
      "Найбільші платформи за місячною аудиторією — Facebook, WhatsApp і Instagram компанії Meta, далі YouTube і TikTok; Telegram у березні 2025 року перевищив 1 млрд користувачів. " +
      "Загалом наприкінці 2025 року налічувалося близько 5,66 млрд користувачів соцмереж, або 68,7 % населення планети, а типовий користувач щомісяця заходить приблизно на 6,75 платформи. " +
      "Цифри орієнтовні: різні агентства використовують різні методики, тож розбіжність може сягати 10–20 %."
    );
  }

  // =====================================================================
  // 6. Україна
  // =====================================================================
  {
    const s = newSlide("Платформи та Україна");
    setTitle(s, "Соціальні мережі в Україні");
    const cw = 3.85, gap = (CW - 3 * cw) / 2;
    const data = [
      ["FaNewspaper", `86${NB}%`, [{ text: "українців отримують новини із соцмереж", options: { color: WHITE } }]],
      ["FaTv", `33${NB}%`, [
        { text: `дивляться новини по${NB}ТБ`, options: { color: WHITE, breakLine: true } },
        { text: `(у 2015${NB}р. — 85${NB}%)`, options: { color: SOFT } },
      ]],
      ["FaPaperPlane", `73${NB}%`, [{ text: "користувачів соцмереж читають новини в Telegram", options: { color: WHITE } }]],
    ];
    for (let i = 0; i < 3; i++) {
      const a = "A" + (i + 1);
      const x = M + i * (cw + gap), cx = x + cw / 2;
      card(s, x, 1.7, cw, 4.15, nm(a, "Card"));
      await iconCircle(s, cx, 2.55, 0.95, data[i][0], a, "Icon");
      s.addText(data[i][1], {
        x: x + 0.2, y: 3.15, w: cw - 0.4, h: 1.05, fontSize: 60, bold: true, color: ACC, align: "center", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Num"),
      });
      s.addText(data[i][2], {
        x: x + 0.3, y: 4.3, w: cw - 0.6, h: 1.35, fontSize: 22, align: "center", valign: "top", margin: 0, isTextBox: true,
        objectName: nm(a, "Text"),
      });
    }
    caption(s, `Джерело: ГО «Інтерньюз-Україна», 2025`);
    s.addNotes(
      "В Україні соціальні мережі — єдиний тип медіа, популярність якого за десять років зросла. За дослідженням «Інтерньюз-Україна» 2025 року, новини в соцмережах споживали 86 % українців, а 37 % — виключно там. " +
      "Телебачення за той самий час втратило аудиторію: з 85 % у 2015 році до 33 %. Після повномасштабного вторгнення головним джерелом новин став Telegram — його для цього використовують 73 % користувачів соцмереж."
    );
  }

  // =====================================================================
  // 7. Роль у житті людини
  // =====================================================================
  pres.addSection({ title: "Роль у житті людини" });
  {
    const s = newSlide("Роль у житті людини");
    setTitle(s, "Роль соцмереж у житті людини");
    const cw = (CW - 0.33) / 2, ch = 2.05, gy = 0.3;
    const items = [
      ["FaComments", "Спілкування", "Зв’язок на будь-якій відстані"],
      ["FaNewspaper", "Інформація", "Новини та сповіщення"],
      ["FaGraduationCap", "Освіта і кар’єра", "Курси, пошук роботи"],
      ["FaBriefcase", "Бізнес", "Продажі та реклама"],
    ];
    for (let i = 0; i < 4; i++) {
      const a = "A" + (i + 1);
      const col = i % 2, r = Math.floor(i / 2);
      const x = M + col * (cw + 0.33), y = 1.7 + r * (ch + gy);
      card(s, x, y, cw, ch, nm(a, "Card"));
      await iconCircle(s, x + 0.95, y + ch / 2, 1.15, items[i][0], a, "Icon");
      s.addText(items[i][1], {
        x: x + 1.85, y: y + 0.35, w: cw - 2.1, h: 0.6, fontSize: 28, bold: true, color: WHITE, align: "left", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Head"),
      });
      s.addText(items[i][2], {
        x: x + 1.85, y: y + 1.0, w: cw - 2.1, h: 0.6, fontSize: 22, color: SOFT, align: "left", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Desc"),
      });
    }
    s.addNotes(
      "Перша і найочевидніша функція — спілкування: для мільйонів українців, які після 2022 року опинилися за кордоном, месенджери стали головним способом не втратити контакт із близькими. " +
      "Друга — інформація: новини, сповіщення про тривоги, волонтерські збори. Третя — освіта й кар’єра: YouTube став одним із найбільших безкоштовних навчальних ресурсів, а LinkedIn допомагає шукати роботу. " +
      "Четверта — бізнес: невеликі підприємці часто працюють лише через Instagram чи Telegram, а SMM став окремою професією."
    );
  }

  // =====================================================================
  // 8. Можливості та ризики (таблиця)
  // =====================================================================
  {
    const s = newSlide("Роль у житті людини");
    setTitle(s, "Можливості та ризики");
    s.addText(`Таблиця${NB}1. Можливості та ризики соціальних мереж за сферами життя`, {
      x: M, y: 1.5, w: CW, h: 0.45, fontSize: 18, color: SOFT, align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm("A1", "TableCaption"),
    });
    const hdr = (t) => ({ text: t, options: { bold: true, color: BG, fill: { color: ACC }, fontSize: 24 } });
    const rows = [
      ["Спілкування", "зв’язок на відстані", "поверховість контактів"],
      ["Інформація", "швидкі новини", "фейки, маніпуляції"],
      ["Освіта і робота", "безкоштовні курси", "відволікання"],
      ["Психологія", "підтримка спільнот", "залежність, кібербулінг"],
      ["Приватність", "інструменти захисту", "витік даних, шахрайство"],
    ];
    const body = rows.map((r, i) => {
      const fill = { color: i % 2 === 0 ? CARD : "1B2C50" };
      return [
        { text: r[0], options: { bold: true, color: ACC, fill } },
        { text: r[1], options: { color: WHITE, fill } },
        { text: r[2], options: { color: WHITE, fill } },
      ];
    });
    s.addTable([[hdr("Сфера"), hdr("Можливості"), hdr("Ризики")], ...body], {
      x: M, y: 2.05, w: CW, colW: [3.13, 4.4, 4.6], rowH: 0.66,
      fontFace: FONT, fontSize: 22, color: WHITE, valign: "middle", align: "left",
      margin: [0, 0.15, 0, 0.2],
      border: { type: "solid", pt: 1, color: BG },
      objectName: nm("A1", "Table"),
    });
    s.addNotes(
      "У таблиці зведено можливості та ризики соцмереж за сферами життя. Наприклад, швидкість новин має зворотний бік: за дослідженням С. Вусугі та колег, неправдиві новини поширюються швидше за правдиві, імовірність їх перепублікації приблизно на 70 % вища. " +
      "Щодо психічного здоров’я дані неоднозначні: середній вплив невеликий, але студенти, які обмежили соцмережі до 30 хвилин на день, мали нижчі показники самотності й депресії. " +
      "Отже, соцмережі самі по собі не є ні добром, ні злом — усе залежить від способу користування."
    );
  }

  // =====================================================================
  // 9. Цифрова гігієна
  // =====================================================================
  pres.addSection({ title: "Висновки" });
  {
    const s = newSlide("Висновки");
    setTitle(s, "Правила цифрової гігієни");
    const items = [
      "Унікальні паролі та двофакторний вхід",
      "Налаштування приватності профілю",
      "Перевірка джерела перед поширенням",
      "Обмеження часу та сповіщень",
    ];
    // велика іконка «користувач зі щитом» праворуч
    const scx = 10.35, scy = 3.95, sd = 3.5;
    s.addShape("ellipse", { x: scx - sd / 2, y: scy - sd / 2, w: sd, h: sd, fill: { color: CARD }, line: { type: "none" }, objectName: nm("A1", "ShieldCircle") });
    s.addImage({ data: await icon("FaUserShield", ACC, 512), x: scx - 1.0, y: scy - 0.95, w: 2.0, h: 2.0, altText: "Користувач зі щитом", objectName: nm("A1", "ShieldIcon") });
    const x0 = M + 0.1, d = 0.62, y0 = 1.85, step = 1.05;
    for (let i = 0; i < 4; i++) {
      const a = "A" + (i + 2);
      const y = y0 + i * step;
      await iconCircle(s, x0 + d / 2, y + d / 2, d, "FaCheck", a, "Check", { k: 0.5 });
      s.addText(items[i], {
        x: x0 + d + 0.35, y: y - 0.1, w: 6.9, h: d + 0.2, fontSize: 24, color: WHITE, align: "left", valign: "middle", margin: 0, isTextBox: true,
        objectName: nm(a, "Rule"),
      });
    }
    s.addNotes(
      "Щоб отримувати користь і зменшувати шкоду, варто дотримуватися правил цифрової гігієни. Для кожного сервісу — довгий унікальний пароль і двофакторна автентифікація, бажано через застосунок-автентифікатор. " +
      "Потрібно обмежити коло людей, які бачать публікації, і не викладати документи чи геолокацію. Перед тим як поширити новину, слід перевірити джерело й дату, а також обмежити час у соцмережах і вимкнути зайві сповіщення."
    );
  }

  // =====================================================================
  // 10. Висновки
  // =====================================================================
  {
    const s = newSlide("Висновки");
    setTitle(s, "Висновки");
    card(s, M, 1.65, CW, 1.45, nm("A1", "KeyBanner"), { fill: ACC });
    s.addImage({ data: await icon("FaLightbulb", BG), x: M + 0.45, y: 1.65 + (1.45 - 0.8) / 2, w: 0.8, h: 0.8, altText: "Ключова думка", objectName: nm("A1", "KeyIcon") });
    s.addText("Користь чи шкода соцмереж залежить від того, як ними користуватися", {
      x: M + 1.6, y: 1.65, w: CW - 2.0, h: 1.45, fontSize: 28, bold: true, color: BG, align: "left", valign: "middle", margin: 0, isTextBox: true,
      objectName: nm("A1", "KeyText"),
    });
    const cw = 3.85, gap = (CW - 3 * cw) / 2;
    const pts = [
      ["FaHistory", `Від BBS до глобальних платформ${NB}— п’ять етапів`],
      ["FaPaperPlane", "В Україні соцмережі стали головним джерелом новин"],
      ["FaUserShield", "Цифрова гігієна знижує ризики"],
    ];
    for (let i = 0; i < 3; i++) {
      const a = "A" + (i + 2);
      const x = M + i * (cw + gap);
      // без фону-картки: колонки розділені лише повітрям, щоб не повторювати «картковий» шаблон
      await iconCircle(s, x + 0.45, 3.85, 0.9, pts[i][0], a, "Icon");
      s.addText(pts[i][1], {
        x, y: 4.55, w: cw - 0.2, h: 1.3, fontSize: 24, color: WHITE, align: "left", valign: "top", margin: 0, isTextBox: true,
        objectName: nm(a, "Text"),
      });
    }
    s.addNotes(
      "Підсумую. За кілька десятиліть соціальні мережі пройшли п’ять етапів — від перших електронних дошок оголошень до глобальних персоналізованих екосистем. " +
      "В Україні вони стали головним джерелом новин, а отже — і полем інформаційної війни. Їх роль подвійна: вони полегшують спілкування, навчання й роботу, але несуть ризики дезінформації, залежності та витоку даних. " +
      "Тому головна думка: користь чи шкода залежить від того, як ми ними користуємося, а правила цифрової гігієни помітно знижують ризики."
    );
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
