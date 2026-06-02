/*
 * build.js — Builds "What Makes Marriages Last? Lessons from South Africa's
 * Marriage Data" using pptxgenjs.
 *
 *   npm install pptxgenjs
 *   node scripts/build.js
 *
 * Output: ../presentation.pptx  (8 slides, Storytelling-with-Data principles)
 * Every citation also lives in scripts/citations.json (structured).
 */

const path = require("path");
const PptxGenJS = require("pptxgenjs");

const pptx = new PptxGenJS();
pptx.defineLayout({ name: "STD", width: 10, height: 7.5 });
pptx.layout = "STD";
pptx.author = "C. Mubanga";
pptx.title = "What Makes Marriages Last? Lessons from South Africa's Marriage Data";

/* ---------- palette ---------- */
const DARKBG    = "2C3E2D"; // deep forest green
const GOLD      = "C8A96E"; // warm gold accent
const LIGHTBG   = "FFFFFF";
const DARKTEXT  = "1A1A1A";
const WHITE     = "FFFFFF";
const FOOT      = "888888"; // footnote grey (light slides)
const FOOT_DARK = "B0B0B0"; // lighter grey so footnotes stay legible on dark slides
const MUTED     = "CCCCCC"; // muted bars
const CARDBG    = "F4F2EC"; // soft warm card fill on light slides
const GREENTINT = "E7ECE6"; // pale green definition box

const HEAD = "Georgia";
const BODY = "Calibri";

/* ---------- footnote helper (applies the placement rules to every slide) ---------- */
function addFootnote(slide, lines, onDark) {
  // lines: array of strings, each a full citation "¹ Author, "Title," Year. URL"
  slide.addText(
    lines.map((t, i) => ({
      text: t + (i < lines.length - 1 ? "\n" : ""),
      options: { breakLine: true },
    })),
    {
      x: 0.4, y: 6.8, w: 9.2, h: 0.35,
      fontFace: BODY, fontSize: 9, italic: true,
      color: onDark ? FOOT_DARK : FOOT,
      align: "left", valign: "top", lineSpacingMultiple: 1.0,
    }
  );
}

const BIG_IDEA =
  "Although South Africa registers more than 105,000 marriages a year, the unions that " +
  "endure are not a matter of luck — later marriage, higher education and full legal " +
  "recognition consistently set lasting marriages apart, making a single, inclusive " +
  "Marriage Act the most important step toward strengthening South African families.";

/* ============================================================ SLIDE 1 — TITLE (dark) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: DARKBG };
  s.addText("What Makes Marriages Last?", {
    x: 0.6, y: 2.35, w: 8.8, h: 1.1,
    fontFace: HEAD, fontSize: 42, bold: true, color: WHITE, align: "center",
  });
  s.addText("Lessons from South Africa's Marriage Data", {
    x: 0.6, y: 3.45, w: 8.8, h: 0.8,
    fontFace: HEAD, fontSize: 26, italic: true, color: GOLD, align: "center",
  });
  s.addText("C. Mubanga   ·   Applied Information Technology (AIT)   ·   June 2026", {
    x: 0.6, y: 4.7, w: 8.8, h: 0.4,
    fontFace: BODY, fontSize: 15, color: WHITE, align: "center",
  });
  s.addNotes(
    "Welcome. My follow-up question moves from divorce trends to the flip side: what makes " +
    "marriages succeed? Today I'll use South Africa's own marriage data to show that lasting " +
    "marriages follow a clear, learnable pattern — and what we can do about it."
  );
})();

/* ============================================================ SLIDE 2 — BIG IDEA (dark) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: DARKBG };
  s.addText(BIG_IDEA, {
    x: 0.6, y: 0.55, w: 8.8, h: 2.5,
    fontFace: HEAD, fontSize: 22, bold: true, color: WHITE,
    align: "left", valign: "top", lineSpacingMultiple: 1.05,
  });
  s.addText("58%", {
    x: 0.6, y: 3.25, w: 8.8, h: 1.6,
    fontFace: HEAD, fontSize: 72, bold: true, color: GOLD, align: "center",
  });
  s.addText(
    "of the marriages that ended in 2023 had already lasted 10 years or more¹",
    {
      x: 1.0, y: 4.95, w: 8.0, h: 0.8,
      fontFace: BODY, fontSize: 16, color: WHITE, align: "center",
    }
  );
  addFootnote(
    s,
    ['¹ Statistics South Africa, "Marriages and Divorces 2023 (P0307)," 2024. https://www.statssa.gov.za/?p=19344'],
    true
  );
  s.addNotes(
    "Here is the big idea in plain language. We register over a hundred thousand marriages " +
    "a year, and when marriages do end, most have already lasted a decade. So endurance is " +
    "the norm — and it isn't random. Three things keep showing up in the marriages that " +
    "last: people marry later, they are better educated, and their union is fully recognised " +
    "in law. That tells us exactly where to act."
  );
})();

/* ============================================================ SLIDE 3 — CONTEXT, 3 cards (light) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: LIGHTBG };
  s.addText(
    "South Africa recognises three legally distinct unions — each with different protections and stability profiles",
    {
      x: 0.5, y: 0.45, w: 9.0, h: 1.0,
      fontFace: HEAD, fontSize: 23, bold: true, color: DARKTEXT, align: "left",
    }
  );

  const cards = [
    { name: "Civil marriage",   def: "Marriage Act 25 of 1961 — monogamous civil or religious unions", n: 99289, label: "99,289" },
    { name: "Customary marriage", def: "Recognition of Customary Marriages Act 120 of 1998 — incl. polygynous unions", n: 3537, label: "3,537" },
    { name: "Civil union",      def: "Civil Union Act 17 of 2006 — any two adults, incl. same-sex couples", n: 2297, label: "2,297" },
  ];
  const maxN = 99289;
  const w = 2.77, gap = 0.345, top = 1.75, h = 4.6;
  const xs = [0.5, 0.5 + w + gap, 0.5 + 2 * (w + gap)];

  cards.forEach((c, i) => {
    const x = xs[i];
    s.addShape(pptx.ShapeType.roundRect, {
      x, y: top, w, h, rectRadius: 0.08,
      fill: { color: CARDBG }, line: { color: "E0DCD0", width: 1 },
    });
    // type name
    s.addText(c.name, {
      x: x + 0.18, y: top + 0.2, w: w - 0.36, h: 0.5,
      fontFace: HEAD, fontSize: 16, bold: true, color: DARKTEXT, align: "left",
    });
    // definition
    s.addText(c.def, {
      x: x + 0.18, y: top + 0.72, w: w - 0.36, h: 1.4,
      fontFace: BODY, fontSize: 12, color: "4A4A4A", align: "left", valign: "top",
    });
    // big number
    s.addText(c.label, {
      x: x + 0.18, y: top + 2.35, w: w - 0.36, h: 0.8,
      fontFace: HEAD, fontSize: 30, bold: true, color: i === 0 ? GOLD : DARKTEXT, align: "left",
    });
    s.addText("registered in 2023", {
      x: x + 0.18, y: top + 3.05, w: w - 0.36, h: 0.35,
      fontFace: BODY, fontSize: 11, italic: true, color: "777777", align: "left",
    });
    // volume indicator bar (proportional, honest — civil dwarfs the rest)
    const barMax = w - 0.36;
    const barW = Math.max(0.06, (c.n / maxN) * barMax);
    s.addShape(pptx.ShapeType.rect, {
      x: x + 0.18, y: top + 3.7, w: barMax, h: 0.16, fill: { color: "E0DCD0" },
    });
    s.addShape(pptx.ShapeType.rect, {
      x: x + 0.18, y: top + 3.7, w: barW, h: 0.16, fill: { color: i === 0 ? GOLD : MUTED },
    });
    s.addText(((c.n / 105123) * 100).toFixed(1) + "% of all registrations", {
      x: x + 0.18, y: top + 3.95, w: barMax, h: 0.35,
      fontFace: BODY, fontSize: 10, color: "777777", align: "left",
    });
  });

  addFootnote(s, [
    '¹ Statistics South Africa, "Marriages and Divorces 2023 (P0307)," 2024. https://www.statssa.gov.za/?cat=21',
    '² Marriage Act 25 of 1961; Recognition of Customary Marriages Act 120 of 1998; Civil Union Act 17 of 2006.',
  ], false);

  s.addNotes(
    "Some context. South Africa is unusual in recognising three separate marriage statutes. " +
    "Civil marriages dominate — nearly 99,300 of the 105,123 unions registered in 2023, about " +
    "94 percent. Customary and civil-union registrations are far smaller, and many customary " +
    "marriages are never registered at all. Each statute confers full legal status, but the " +
    "volumes and protections differ — which matters for who is shielded when things go wrong."
  );
})();

/* ============================================================ SLIDE 4 — CONFLICT, bar chart (light) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: LIGHTBG };
  s.addText(
    "Rising divorces across all marriage types raise a critical question: what separates the marriages that last?",
    {
      x: 0.5, y: 0.45, w: 9.0, h: 1.0,
      fontFace: HEAD, fontSize: 22, bold: true, color: DARKTEXT, align: "left",
    }
  );

  const labels = ["2021", "2022", "2023"];
  const vals = [18208, 20196, 22230];
  s.addChart(pptx.ChartType.bar, [{ name: "Divorces granted", labels, values: vals }], {
    x: 0.6, y: 1.7, w: 6.2, h: 4.6,
    barDir: "col",
    chartColors: [MUTED, MUTED, GOLD], // highlight 2023 — the present that poses the question
    chartColorsOpacity: 100,
    showLegend: false, showTitle: false,
    showValue: true,
    dataLabelColor: DARKTEXT, dataLabelFontFace: BODY, dataLabelFontSize: 12, dataLabelFontBold: true,
    dataLabelPosition: "outEnd",
    valAxisHidden: true, valGridLine: { style: "none" },
    catAxisLabelColor: DARKTEXT, catAxisLabelFontFace: BODY, catAxisLabelFontSize: 13,
    catGridLine: { style: "none" },
    valAxisMaxVal: 26000, valAxisMinVal: 0,
    barGapWidthPct: 60,
  });

  // annotation callout
  s.addText(
    [
      { text: "+22%\n", options: { fontSize: 34, bold: true, color: GOLD, fontFace: HEAD } },
      { text: "more divorces in 2023 than in 2021\n(18,208 → 22,230)\n\n", options: { fontSize: 13, color: DARKTEXT, fontFace: BODY } },
      { text: "Yet a rising count says nothing about which marriages endure — and that is the question worth answering.", options: { fontSize: 13, italic: true, color: "4A4A4A", fontFace: BODY } },
    ],
    { x: 7.0, y: 2.1, w: 2.7, h: 3.6, align: "left", valign: "top" }
  );

  addFootnote(s, [
    '¹ Statistics South Africa, "Marriages and Divorces 2023 (P0307)," 2024 (divorce series 2021–2023). https://www.statssa.gov.za/?p=19344',
  ], false);

  s.addNotes(
    "This is the conflict. Divorces have climbed every year since the pandemic — from about " +
    "18,200 in 2021 to 22,230 in 2023, a 22 percent rise, pushing the crude divorce rate to " +
    "2.1 per thousand, the highest in a decade. The headlines stop there. But a rising divorce " +
    "count tells us nothing about the far larger group of marriages that don't end. The real " +
    "question this presentation answers is: what separates the marriages that last?"
  );
})();

/* ============================================================ SLIDE 5 — DEFINING SUCCESS, 2 cols (light) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: LIGHTBG };
  s.addText(
    "A successful marriage is defined by how long it lasts — and the data shows South Africa has more of them than the headlines suggest",
    {
      x: 0.5, y: 0.4, w: 9.0, h: 1.1,
      fontFace: HEAD, fontSize: 21, bold: true, color: DARKTEXT, align: "left",
    }
  );

  // Left: definition box
  s.addShape(pptx.ShapeType.roundRect, {
    x: 0.5, y: 1.75, w: 4.2, h: 4.5, rectRadius: 0.08,
    fill: { color: GREENTINT }, line: { color: "CBD6C7", width: 1 },
  });
  s.addText("How we measure success", {
    x: 0.75, y: 1.95, w: 3.7, h: 0.5,
    fontFace: HEAD, fontSize: 16, bold: true, color: DARKBG, align: "left",
  });
  s.addText(
    [
      { text: "Researchers measure marriage success two ways: ", options: {} },
      { text: "marital survival", options: { bold: true } },
      { text: " — whether a union endures, measured by duration and the absence of divorce — and ", options: {} },
      { text: "marital quality", options: { bold: true } },
      { text: " (satisfaction).\n\nNational statistics observe survival directly, so this presentation defines a successful marriage as ", options: {} },
      { text: "one that lasts.¹", options: { bold: true, color: DARKBG } },
    ],
    {
      x: 0.75, y: 2.5, w: 3.7, h: 3.5,
      fontFace: BODY, fontSize: 13.5, color: DARKTEXT, align: "left", valign: "top",
      lineSpacingMultiple: 1.05,
    }
  );

  // Right: three stat callouts
  const stats = [
    { big: "58%", cap: "of marriages that ended in 2023 had already lasted 10+ years" },
    { big: "2.1", cap: "divorces per 1,000 people — low by global standards; most marriages stay intact" },
    { big: "105,123", cap: "marriages and unions registered in 2023, vs 22,230 divorces" },
  ];
  const rx = 5.0, rw = 4.5, rtop = 1.75, rh = 1.42, rgap = 0.12;
  stats.forEach((st, i) => {
    const y = rtop + i * (rh + rgap);
    s.addShape(pptx.ShapeType.roundRect, {
      x: rx, y, w: rw, h: rh, rectRadius: 0.06,
      fill: { color: CARDBG }, line: { color: "E0DCD0", width: 1 },
    });
    // size the number to its length so long figures (e.g. 105,123) never wrap
    const bigFs = st.big.length >= 6 ? 26 : 34;
    s.addText(st.big, {
      x: rx + 0.18, y: y + 0.12, w: 2.15, h: rh - 0.24,
      fontFace: HEAD, fontSize: bigFs, bold: true, color: GOLD,
      align: "center", valign: "middle", fit: "shrink", wrap: false,
    });
    s.addText(st.cap, {
      x: rx + 2.4, y: y + 0.1, w: rw - 2.6, h: rh - 0.2,
      fontFace: BODY, fontSize: 12.5, color: DARKTEXT, align: "left", valign: "middle",
    });
  });

  addFootnote(s, [
    '¹ Glenn, Uecker & Love, "Later First Marriage and Marital Success," 2010. https://pmc.ncbi.nlm.nih.gov/articles/PMC3437253/    ² Statistics South Africa, "Marriages and Divorces 2023 (P0307)," 2024. https://www.statssa.gov.za/?p=19344',
  ], false);

  s.addNotes(
    "So how do we measure success? The academic literature uses two lenses — survival, meaning " +
    "the marriage endures, and quality, meaning satisfaction. Survival is what national data can " +
    "actually see, so that's our measure: a successful marriage is one that lasts. And on that " +
    "measure South Africa looks far healthier than the divorce headlines: nearly six in ten ended " +
    "marriages had already passed ten years, the crude divorce rate is just 2.1 per thousand, and " +
    "we register roughly five marriages for every divorce."
  );
})();

/* ============================================================ SLIDE 6 — KEY FINDING, 3 rows (light) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: LIGHTBG };
  s.addText(
    "The marriages that last share three traits — and South Africa's data shows exactly what they are",
    {
      x: 0.5, y: 0.45, w: 9.0, h: 1.0,
      fontFace: HEAD, fontSize: 22, bold: true, color: DARKTEXT, align: "left",
    }
  );

  const rows = [
    {
      title: "Marrying later",
      body: "Entering a first marriage between ages 30 and 40 carries a far lower dissolution rate; few South African marriages among 18–35-year-olds last beyond five years. The median age at first marriage has risen to 38 for men and 34 for women.¹",
    },
    {
      title: "Higher education",
      body: "South Africans with tertiary education are markedly more likely to stay in a stable marriage; education and employment are significantly associated with remaining married.²",
    },
    {
      title: "Full legal recognition",
      body: "Registered, legally recognised unions protect both spouses and tend to endure — while unregistered customary marriages leave many women without legal protection. The proposed single Marriage Bill aims to close that gap.³",
    },
  ];
  const top = 1.7, rh = 1.5, rgap = 0.12;
  rows.forEach((r, i) => {
    const y = top + i * (rh + rgap);
    // green circle with number
    s.addShape(pptx.ShapeType.ellipse, {
      x: 0.6, y: y + 0.2, w: 0.95, h: 0.95, fill: { color: DARKBG }, line: { color: GOLD, width: 1.5 },
    });
    s.addText(String(i + 1), {
      x: 0.6, y: y + 0.2, w: 0.95, h: 0.95,
      fontFace: HEAD, fontSize: 30, bold: true, color: GOLD, align: "center", valign: "middle",
    });
    s.addText(r.title, {
      x: 1.8, y: y + 0.12, w: 7.7, h: 0.5,
      fontFace: HEAD, fontSize: 17, bold: true, color: DARKBG, align: "left",
    });
    s.addText(r.body, {
      x: 1.8, y: y + 0.58, w: 7.7, h: 0.95,
      fontFace: BODY, fontSize: 12.5, color: DARKTEXT, align: "left", valign: "top",
      lineSpacingMultiple: 1.0,
    });
  });

  addFootnote(s, [
    '¹ Glenn et al. (2010) & Stats SA, "The Rise of Late Marriages," 2024.  ² African Journal of Gender, Society and Development 12(4), 2023.  ³ Fasken, "New Marriage Bill," 2025; Recognition of Customary Marriages Act 120 of 1998.',
  ], false);

  s.addNotes(
    "Here are the three traits the evidence keeps pointing to. First, marrying later — couples " +
    "who marry in their thirties are far more likely to stay together, and South Africans are " +
    "already marrying later. Second, education — tertiary-educated South Africans are markedly " +
    "more likely to remain married. Third, full legal recognition — a registered, protected " +
    "marriage is more durable, and the new Marriage Bill would extend that protection to everyone."
  );
})();

/* ============================================================ SLIDE 7 — SO WHAT, 3 cards (light) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: LIGHTBG };
  s.addText(
    "The evidence points to three clear actions that strengthen South Africa's marriages",
    {
      x: 0.5, y: 0.45, w: 9.0, h: 1.0,
      fontFace: HEAD, fontSize: 23, bold: true, color: DARKTEXT, align: "left",
    }
  );

  const cards = [
    {
      head: "For policymakers",
      body: "Pass the single Marriage Bill — one inclusive Marriage Act that replaces three statutes, sets a uniform minimum marriage age of 18, and guarantees equal protection for every union.",
    },
    {
      head: "For communities",
      body: "Promote and simplify the registration of customary marriages, so that no spouse — most often a woman — is left outside the law's protection when a union ends.",
    },
    {
      head: "For families",
      body: "Support marrying later and investing in education — the two traits most strongly linked to marriages that endure across South African data.",
    },
  ];
  const w = 2.77, gap = 0.345, top = 1.8, h = 4.4;
  const xs = [0.5, 0.5 + w + gap, 0.5 + 2 * (w + gap)];
  cards.forEach((c, i) => {
    const x = xs[i];
    s.addShape(pptx.ShapeType.roundRect, {
      x, y: top, w, h, rectRadius: 0.08,
      fill: { color: i === 0 ? GREENTINT : CARDBG }, line: { color: "D9D4C8", width: 1 },
    });
    // gold top accent block with heading
    s.addText(c.head, {
      x: x + 0.18, y: top + 0.22, w: w - 0.36, h: 0.7,
      fontFace: HEAD, fontSize: 16, bold: true, color: DARKBG, align: "left",
    });
    s.addShape(pptx.ShapeType.rect, {
      x: x + 0.18, y: top + 0.92, w: 0.8, h: 0.04, fill: { color: GOLD },
    });
    s.addText(c.body, {
      x: x + 0.18, y: top + 1.15, w: w - 0.36, h: 3.0,
      fontFace: BODY, fontSize: 13, color: DARKTEXT, align: "left", valign: "top",
      lineSpacingMultiple: 1.05,
    });
  });

  addFootnote(s, [
    '¹ Fasken, "New Marriage Bill: Changes to South Africa’s Fragmented Marriage Legislation," 2025; Parliament of South Africa, public hearings on the Marriage Bill, 2025. https://www.fasken.com/en/knowledge/2025/09/new-marriage-bill-changes-to-south-africas-fragmented-marriage-legislation',
  ], false);

  s.addNotes(
    "So what do we do? These actions follow straight from the data. Policymakers can pass the " +
    "single Marriage Bill to give every union the same clear protection and a minimum age of 18. " +
    "Communities can make registering a customary marriage easy, so women aren't left exposed. " +
    "And families can lean into the two strongest predictors of lasting marriage — marrying " +
    "later and building education first."
  );
})();

/* ============================================================ SLIDE 8 — CLOSE (dark) */
(() => {
  const s = pptx.addSlide();
  s.background = { color: DARKBG };
  s.addText(
    "South Africa's marriage data holds a roadmap — the patterns of success are already there",
    {
      x: 0.6, y: 0.9, w: 8.8, h: 1.5,
      fontFace: HEAD, fontSize: 30, bold: true, color: WHITE, align: "center",
    }
  );
  s.addText(
    "The unions that endure are not luck. Later marriage, higher education and full legal recognition set lasting marriages apart — and a single, inclusive Marriage Act is the clearest step toward more of them.",
    {
      x: 1.1, y: 2.7, w: 7.8, h: 1.6,
      fontFace: BODY, fontSize: 16, color: WHITE, align: "center", valign: "top",
      lineSpacingMultiple: 1.1,
    }
  );
  s.addText(
    [
      { text: "58%", options: { fontSize: 40, bold: true, color: GOLD, fontFace: HEAD } },
      { text: "  of ended marriages had already lasted a decade.\nThe patterns of success are already in the data — let's act on them.", options: { fontSize: 16, color: WHITE, fontFace: BODY } },
    ],
    { x: 0.9, y: 4.45, w: 8.2, h: 1.4, align: "center", valign: "middle" }
  );
  addFootnote(s, [
    '¹ Statistics South Africa, "Marriages and Divorces 2023 (P0307)," 2024. https://www.statssa.gov.za/?p=19344',
  ], true);
  s.addNotes(
    "To close: the roadmap is already in our own statistics. Marriages that last share three " +
    "traits — later marriage, education, and legal recognition — and nearly six in ten ended " +
    "marriages had already passed a decade. If we want stronger families, we act on the patterns " +
    "the data already shows. Thank you — I'd welcome your questions."
  );
})();

/* ---------- write ---------- */
const out = path.join(__dirname, "..", "presentation.pptx");
pptx.writeFile({ fileName: out }).then((f) => {
  console.log("Wrote", f);
});
