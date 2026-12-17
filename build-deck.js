// Builds model-collapse-lora.pptx. Content source: plan-slajdow.md and docs/experimental-design.md.
// Diagrams are native shapes (no images, no pptx charts) so they stay editable after a Google Slides import.
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const THEME = {
	name: "Collapse",
	headFontFace: "Arial",
	bodyFontFace: "Arial",
	colors: {
		dk1: "1A1D2E", lt1: "FFFFFF", dk2: "20233F", lt2: "EEF0F6",
		accent1: "2A9D8F", // human / organic data
		accent2: "E76F51", // synthetic data
		accent3: "F4A261", // rare cases, highlights
		accent4: "8D93AB", // frozen / secondary
		accent5: "264653", accent6: "E9C46A",
		hlink: "2A9D8F", folHlink: "8D93AB",
	},
};

// Llama-3.2-3B-Instruct config.json: hidden 3072, intermediate 8192, 28 layers, 8 KV heads × 128, tied embeddings.
function loraShare() {
	const [h, i, L, kv, vocab, r] = [3072, 8192, 28, 8 * 128, 128256, 16];
	const shapes = [[h, h], [h, kv], [h, kv], [h, h], [h, i], [h, i], [i, h]];
	const lora = L * shapes.reduce((s, [a, b]) => s + r * (a + b), 0);
	const base = vocab * h + L * (shapes.reduce((s, [a, b]) => s + a * b, 0) + 2 * h) + h;
	return { lora, base, pct: (100 * lora) / base };
}

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 × 5.625 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Model collapse under LoRA";
pres.author = "Michał Rawski";
const C = pres.SchemeColor;
const S = pres.ShapeType;
const W = 10;

const titlePh = (color) => ({
	placeholder: {
		options: { name: "title", type: "title", x: 0.5, y: 0.35, w: 9, h: 1.0, fontSize: 24, bold: true, color, valign: "top", align: "left", margin: 0 },
		text: "",
	},
});
pres.defineSlideMaster({ title: "CONTENT", background: { color: C.background1 }, objects: [titlePh(C.text1)],
	slideNumber: { x: 9.2, y: 5.2, w: 0.5, h: 0.25, fontSize: 9, color: C.accent4, align: "right" } });
pres.defineSlideMaster({ title: "DARK", background: { color: C.text2 }, objects: [] });

const txt = (slide, text, o) => slide.addText(text, { isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top", ...o });
const box = (slide, o) => slide.addShape(S.rect, { line: { type: "none" }, ...o });
const rbox = (slide, o) => slide.addShape(S.roundRect, { rectRadius: 0.08, line: { type: "none" }, ...o });
const arrow = (slide, x1, y1, x2, y2, color, width = 1.5) =>
	slide.addShape(S.line, {
		x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.max(Math.abs(x2 - x1), 0.001), h: Math.max(Math.abs(y2 - y1), 0.001),
		flipH: x2 < x1, flipV: y2 < y1, line: { color, width, endArrowType: "triangle" },
	});
const seg = (slide, x1, y1, x2, y2, color, width = 3, dashType) =>
	slide.addShape(S.line, {
		x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.max(Math.abs(x2 - x1), 0.001), h: Math.max(Math.abs(y2 - y1), 0.001),
		flipV: (y2 < y1) !== (x2 < x1), line: { color, width, ...(dashType ? { dashType } : {}) },
	});

// The recurring motif: a histogram whose tails (rare cases, |z| > 1.6 in generation-0 units) vanish as sigma shrinks.
function histogram(slide, { x, y, w, h, sigma, peakScale = 1, bars = 17, baseColor = C.accent1 }) {
	const bw = w / bars;
	for (let k = 0; k < bars; k++) {
		const z = (k - (bars - 1) / 2) / ((bars - 1) / 2) * 3;
		const d = Math.exp(-(z * z) / (2 * sigma * sigma)) / sigma;
		const bh = Math.min(h, h * d * peakScale);
		if (bh < 0.03) continue;
		box(slide, { x: x + k * bw + 0.01, y: y + h - bh, w: bw - 0.02, h: bh, fill: { color: Math.abs(z) > 1.6 ? C.accent3 : baseColor } });
	}
	seg(slide, x, y + h, x + w, y + h, C.accent4, 1);
}

function slide(master, title, notes) {
	const s = pres.addSlide({ masterName: master });
	if (title) s.addText(title, { placeholder: "title" });
	s.addNotes(notes);
	return s;
}

// 1. Title
{
	const s = slide("DARK", null, "Title. 20 seconds: who I am, what the thesis is about in one sentence.");
	txt(s, "ENGINEERING THESIS · AGH UNIVERSITY OF KRAKOW", { x: 0.6, y: 0.7, w: 6, h: 0.3, fontSize: 11, color: C.accent3, bold: true, charSpacing: 2 });
	txt(s, "What happens when language models learn from language models?", { x: 0.6, y: 1.2, w: 5.6, h: 2.0, fontSize: 34, bold: true, color: C.background1 });
	txt(s, "Empirical Analysis of Degradation of Language Models Trained on AI-Generated Data Using Low-Rank Adaptation",
		{ x: 0.6, y: 3.35, w: 5.4, h: 0.7, fontSize: 13, color: C.accent4 });
	[[1.0, 0.55], [0.6, 0.95], [0.32, 1.7]].forEach(([sigma, ps], i) =>
		histogram(s, { x: 6.7 + i * 0.0, y: 0.9 + i * 1.45, w: 2.7, h: 1.15, sigma, peakScale: ps * 0.55 }));
	txt(s, "gen 0", { x: 9.45, y: 1.85, w: 0.5, h: 0.2, fontSize: 9, color: C.accent4 });
	txt(s, "gen 2", { x: 9.45, y: 3.3, w: 0.5, h: 0.2, fontSize: 9, color: C.accent4 });
	txt(s, "gen 5", { x: 9.45, y: 4.75, w: 0.5, h: 0.2, fontSize: 9, color: C.accent4 });
}

// 2. Hook: the loop
{
	const s = slide("DARK", null,
		"This loop is already closed: a growing share of web text is machine-written, and the next models are trained on the web. " +
		"The question is no longer whether this happens, but what breaks and how fast.");
	txt(s, "The next models will learn from an internet that earlier models wrote.", { x: 0.6, y: 1.5, w: 4.2, h: 2.2, fontSize: 30, bold: true, color: C.background1 });
	txt(s, "This loop is already closed.", { x: 0.6, y: 3.9, w: 4.2, h: 0.4, fontSize: 16, italic: true, color: C.accent3 });
	const nodes = [
		{ t: "People write", x: 6.55, y: 0.55, c: C.accent1 },
		{ t: "Model trains on the web", x: 8.05, y: 2.3, c: C.accent4 },
		{ t: "Model writes", x: 6.55, y: 4.05, c: C.accent2 },
		{ t: "Text goes online", x: 5.05, y: 2.3, c: C.accent4 },
	];
	nodes.forEach((n) => {
		rbox(s, { x: n.x, y: n.y, w: 1.75, h: 0.8, fill: { color: n.c } });
		txt(s, n.t, { x: n.x, y: n.y, w: 1.75, h: 0.8, fontSize: 13, bold: true, color: C.background1, align: "center", valign: "middle" });
	});
	arrow(s, 8.3, 1.4, 8.75, 2.25, C.background1);
	arrow(s, 8.75, 3.15, 8.3, 4.0, C.background1);
	arrow(s, 6.5, 4.0, 6.05, 3.15, C.background1);
	arrow(s, 6.05, 2.25, 6.5, 1.4, C.background1);
}

// 3. Model collapse
{
	const s = slide("CONTENT", "Trained on its own output, a model loses its rare cases, one generation at a time",
		"Shumailov et al., Nature 2024: models fine-tuned recursively on their own text. The rare words and unusual answers go first; " +
		"the drop in quality becomes visible only later. Keep this picture in mind: it comes back when I talk about how I measure collapse.");
	[["Generation 0", 1.0, 0.5], ["Generation 2", 0.62, 0.5], ["Generation 5", 0.33, 0.5]].forEach(([label, sigma, ps], i) => {
		const x = 0.6 + i * 3.1;
		histogram(s, { x, y: 1.75, w: 2.6, h: 2.3, sigma, peakScale: ps * 0.6 });
		txt(s, label, { x, y: 4.15, w: 2.6, h: 0.3, fontSize: 14, bold: true, align: "center" });
		if (i < 2) arrow(s, x + 2.68, 2.9, x + 3.02, 2.9, C.accent2, 2);
	});
	box(s, { x: 0.6, y: 4.68, w: 0.18, h: 0.18, fill: { color: C.accent3 } });
	txt(s, "rare cases (distribution tails)", { x: 0.85, y: 4.65, w: 3, h: 0.25, fontSize: 11, color: C.accent4 });
	txt(s, "Illustration after Shumailov et al., Nature 2024; not my data", { x: 5.3, y: 4.65, w: 4.1, h: 0.25, fontSize: 10, italic: true, color: C.accent4, align: "right" });
}

// 4. LoRA
{
	const { lora, base, pct } = loraShare();
	const s = slide("CONTENT", "LoRA keeps the model frozen and trains only a small low-rank correction",
		`Instead of updating the weight matrix W, LoRA learns two thin matrices B and A whose product is added to W. ` +
		`For my setup, rank 16 on all seven projections, that is ${(lora / 1e6).toFixed(1)} M of ${(base / 1e9).toFixed(2)} B parameters. ` +
		`It is cheap, so it is how most people fine-tune today, and exactly the path synthetic data will flow through.`);
	box(s, { x: 0.6, y: 1.65, w: 2.3, h: 2.3, fill: { color: C.background2 }, line: { color: C.accent4, width: 1 } });
	txt(s, "W", { x: 0.6, y: 2.35, w: 2.3, h: 0.6, fontSize: 36, bold: true, color: C.accent4, align: "center" });
	txt(s, "frozen · d × d", { x: 0.6, y: 3.0, w: 2.3, h: 0.3, fontSize: 11, color: C.accent4, align: "center" });
	txt(s, "+", { x: 3.0, y: 2.45, w: 0.45, h: 0.6, fontSize: 32, bold: true, align: "center" });
	box(s, { x: 3.6, y: 1.65, w: 0.35, h: 2.3, fill: { color: C.accent2 } });
	txt(s, "B", { x: 3.6, y: 2.5, w: 0.35, h: 0.5, fontSize: 18, bold: true, color: C.background1, align: "center" });
	txt(s, "×", { x: 4.05, y: 1.6, w: 0.35, h: 0.4, fontSize: 20, bold: true, align: "center" });
	box(s, { x: 4.5, y: 1.65, w: 2.3, h: 0.35, fill: { color: C.accent2 } });
	txt(s, "A", { x: 4.5, y: 1.65, w: 2.3, h: 0.35, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
	txt(s, "trained · d × r and r × d, r = 16", { x: 3.6, y: 4.1, w: 3.3, h: 0.3, fontSize: 11, color: C.accent2 });
	txt(s, `${pct.toFixed(2)}%`, { x: 7.1, y: 1.85, w: 2.5, h: 1.0, fontSize: 54, bold: true, color: C.accent2 });
	txt(s, "of Llama 3.2 3B's weights are trained", { x: 7.1, y: 2.9, w: 2.4, h: 0.6, fontSize: 14, bold: true });
	txt(s, `${(lora / 1e6).toFixed(1)} M of ${(base / 1e9).toFixed(2)} B parameters (rank 16, all 7 linear projections)`,
		{ x: 7.1, y: 3.55, w: 2.4, h: 0.6, fontSize: 11, color: C.accent4 });
}

// 5. The gap
{
	const s = slide("CONTENT", "LoRA doesn't stop collapse; nobody has measured the safe dose, or whether adapter size matters",
		"I am not claiming to discover collapse under LoRA: three recent papers show it. What nobody has isolated is the dose at constant data size, " +
		"adapter capacity as a controlled variable, code with execution-based tests, and mitigations compared under the same protocol. That is the contribution.");
	const col = (x, head, color, items) => {
		box(s, { x, y: 1.6, w: 4.3, h: 2.9, fill: { color, transparency: 88 } });
		txt(s, head, { x: x + 0.3, y: 1.8, w: 3.8, h: 0.4, fontSize: 18, bold: true, color });
		txt(s, items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, paraSpaceAfter: 8 } })),
			{ x: x + 0.3, y: 2.35, w: 3.8, h: 2.4, fontSize: 13 });
	};
	col(0.5, "We know", C.accent1, [
		"QLoRA r = 16 still collapses over 6 generations (Mitchell 2026)",
		"LoRA collapses over 20 generations (Kovač et al., EMNLP 2025)",
		"Same on Llama 3.2 3B Instruct itself (Luo et al., 2026)",
	]);
	col(5.2, "We don't know", C.accent2, [
		"How much synthetic data hurts at constant dataset size",
		"Whether adapter rank changes the damage",
		"What happens on code, measured by running tests",
		"Which mitigation works under one protocol",
	]);
}

// 6. Four questions
{
	const s = slide("CONTENT", "Four questions: how much hurts, how fast it compounds, does adapter size matter, and what helps",
		"Each tile is one stage of the experiment. They come back on the grid slide and in the hypotheses.");
	[["01", "Dose", "0 to 100% synthetic data"], ["02", "Generations", "model trains on model, 5 times"],
		["03", "Capacity", "LoRA rank 4 · 16 · 64"], ["04", "Mitigation", "can we win the loss back?"]].forEach(([n, word, sub], i) => {
		const x = 0.5 + i * 2.3;
		rbox(s, { x, y: 1.75, w: 2.1, h: 2.9, fill: { color: i === 3 ? C.accent1 : C.background2 } });
		const fg = i === 3 ? C.background1 : C.text1;
		txt(s, n, { x: x + 0.25, y: 1.95, w: 1.6, h: 0.5, fontSize: 28, bold: true, color: i === 3 ? C.background1 : C.accent2 });
		txt(s, word, { x: x + 0.25, y: 3.0, w: 1.8, h: 0.5, fontSize: 20, bold: true, color: fg });
		txt(s, sub, { x: x + 0.25, y: 3.55, w: 1.65, h: 0.8, fontSize: 12, color: fg });
	});
}

// 7. What stays fixed
{
	const s = slide("CONTENT", "Only one factor changes at a time; everything else is identical in every run",
		"The key detail is the constant dataset size: 10,000 examples in every condition, with synthetic replacing human answers. " +
		"Otherwise I couldn't tell whether synthetic data hurts or simply less human data hurts. Prompts are always human; only the answers are synthetic.");
	const steps = [
		["Human prompts", "oasst1 instructions · Python code", C.accent1],
		["Mix f% synthetic answers", "N = 10,000, always", C.accent2],
		["QLoRA on Llama 3.2 3B", "r = 16 · 3 epochs · fresh adapter", C.accent4],
		["Same evaluation", "same prompts, seeds, harness", C.accent4],
	];
	steps.forEach(([h, sub, c], i) => {
		const x = 0.5 + i * 2.35;
		rbox(s, { x, y: 1.8, w: 1.95, h: 1.35, fill: { color: c } });
		txt(s, h, { x: x + 0.12, y: 1.9, w: 1.71, h: 0.7, fontSize: 14, bold: true, color: C.background1, valign: "middle" });
		txt(s, sub, { x: x + 0.12, y: 2.6, w: 1.71, h: 0.5, fontSize: 10.5, color: C.background1 });
		if (i < 3) arrow(s, x + 2.0, 2.47, x + 2.3, 2.47, C.text1, 1.5);
	});
	txt(s, "▲ the only thing that changes", { x: 2.85, y: 3.25, w: 2.5, h: 0.3, fontSize: 11, bold: true, color: C.accent2 });
	box(s, { x: 0.5, y: 3.95, w: 9.0, h: 0.85, fill: { color: C.background2 } });
	txt(s, [
		{ text: "Why a fixed size?  ", options: { bold: true } },
		{ text: "If synthetic data were added on top, a worse model could mean \"synthetic hurts\" or just \"different amount of data\". Fixed N removes that doubt." },
	], { x: 0.75, y: 4.05, w: 8.5, h: 0.65, fontSize: 13, valign: "middle" });
}

// 8. The grid
{
	const s = slide("CONTENT", "Every cell is a separate adapter, trained with 3 seeds: about 120–150 adapters in total",
		"Dose-response is 2 tasks × 6 fractions × 3 seeds = 36 adapters. Then recursion over 5 generations, rank 4 and 64, and the mitigations. " +
		"The minimum that still answers the core questions is 40 adapters, about 40 to 60 GPU-hours; the rest depends on GPU time.");
	const fr = [0, 10, 25, 50, 75, 100];
	const gx = 1.75, gy = 1.95, cw = 0.68, ch = 0.75;
	txt(s, "% synthetic answers →", { x: gx, y: 1.55, w: 4, h: 0.3, fontSize: 11, color: C.accent4 });
	fr.forEach((f, j) => txt(s, `${f}%`, { x: gx + j * cw, y: gy + 2 * ch + 0.08, w: cw, h: 0.3, fontSize: 11, bold: true, align: "center" }));
	["General", "Code"].forEach((t, r) => {
		txt(s, t, { x: 0.5, y: gy + r * ch, w: 1.15, h: ch, fontSize: 13, bold: true, valign: "middle" });
		fr.forEach((f, j) => {
			box(s, { x: gx + j * cw + 0.03, y: gy + r * ch + 0.03, w: cw - 0.06, h: ch - 0.06,
				fill: f === 0 ? { color: C.accent1 } : { color: C.accent2, transparency: Math.round(85 - f * 0.75) } });
			txt(s, "×3", { x: gx + j * cw, y: gy + r * ch, w: cw, h: ch, fontSize: 11, align: "center", valign: "middle",
				color: f >= 50 || f === 0 ? C.background1 : C.text1 });
		});
	});
	txt(s, "36 adapters: the dose-response", { x: 0.5, y: 3.95, w: 5.6, h: 0.3, fontSize: 13, bold: true, color: C.accent2 });
	txt(s, "Minimum viable: 40 adapters, ~40–60 GPU-hours", { x: 0.5, y: 4.3, w: 5.6, h: 0.3, fontSize: 11, color: C.accent4 });
	[["Recursion", "5 generations · replace vs accumulate", "30–60"], ["Capacity", "rank 4 · 16 · 64, attention-only", "24"],
		["Mitigations", "filter · human floor · temperature", "30"]].forEach(([h, sub, n], i) => {
		const y = 1.55 + i * 1.1;
		box(s, { x: 6.4, y, w: 3.1, h: 0.95, fill: { color: C.background2 } });
		txt(s, n, { x: 6.55, y, w: 0.9, h: 0.95, fontSize: 20, bold: true, color: C.accent2, valign: "middle" });
		txt(s, h, { x: 7.45, y: y + 0.12, w: 2.0, h: 0.35, fontSize: 13, bold: true });
		txt(s, sub, { x: 7.45, y: y + 0.47, w: 2.0, h: 0.4, fontSize: 10 });
	});
}

// 9. Metrics
{
	const s = slide("CONTENT", "I measure collapse three ways: surprise at human text, variety of answers, and the task score",
		"Every metric is compared with the adapter trained on 0% synthetic data, averaged over seeds, with a bootstrap confidence interval. " +
		"The middle one, variety, is the narrowing histogram from the start of the talk.");
	const rows = [
		["Surprise", "Perplexity on held-out human text", "Does the model still expect the way people write?", C.accent1],
		["Variety", "Distinct-2 and entropy over 1,000 answers", "Are its answers narrowing to a few safe phrasings?", C.accent2],
		["Skill", "IFEval (general) · HumanEval+ pass@1 (code)", "Can it still follow instructions and write working code?", C.accent5],
	];
	rows.forEach(([word, metric, q, c], i) => {
		const y = 1.6 + i * 1.12;
		s.addShape(S.ellipse, { x: 0.5, y: y + 0.12, w: 0.7, h: 0.7, fill: { color: c }, line: { type: "none" } });
		txt(s, String(i + 1), { x: 0.5, y: y + 0.12, w: 0.7, h: 0.7, fontSize: 20, bold: true, color: C.background1, align: "center", valign: "middle" });
		txt(s, word, { x: 1.45, y: y + 0.1, w: 1.6, h: 0.4, fontSize: 18, bold: true, color: c });
		txt(s, metric, { x: 3.1, y: y + 0.1, w: 4.0, h: 0.35, fontSize: 13, bold: true });
		txt(s, q, { x: 3.1, y: y + 0.47, w: 4.0, h: 0.35, fontSize: 12, color: C.accent4 });
	});
	histogram(s, { x: 7.6, y: 2.72, w: 0.85, h: 0.7, sigma: 1.0, peakScale: 0.5, bars: 9 });
	arrow(s, 8.5, 3.07, 8.7, 3.07, C.accent2, 1.5);
	histogram(s, { x: 8.75, y: 2.72, w: 0.85, h: 0.7, sigma: 0.4, peakScale: 0.55, bars: 9, baseColor: C.accent2 });
}

// 10. Hypotheses
{
	const s = slide("CONTENT", "I expect variety to drop before the task score does: benchmarks notice the problem last",
		"This is a sketch of the hypothesis, not a result. Diversity should start falling early, with a knee around 20 to 30 percent synthetic, " +
		"while the benchmark score holds until much later. Two more hypotheses: accumulating data instead of replacing it slows collapse, " +
		"and larger adapters degrade more. All hypotheses and decision rules were written down before any results.");
	const ox = 0.9, oy = 4.5, aw = 5.4, ah = 2.7;
	const px = (f) => ox + (f / 100) * aw, py = (v) => oy - v * ah;
	box(s, { x: px(20), y: oy - ah, w: px(30) - px(20), h: ah, fill: { color: C.accent3, transparency: 70 } });
	txt(s, "expected knee", { x: px(20) - 0.3, y: oy - ah - 0.28, w: 1.4, h: 0.25, fontSize: 10, color: C.accent3, bold: true });
	seg(s, ox, oy, ox + aw, oy, C.text1, 1.25);
	seg(s, ox, oy, ox, oy - ah, C.text1, 1.25);
	const curve = (pts, color) => pts.slice(1).forEach(([f, v], k) => seg(s, px(pts[k][0]), py(pts[k][1]), px(f), py(v), color, 3.5));
	curve([[0, 0.92], [10, 0.88], [20, 0.8], [30, 0.6], [50, 0.42], [75, 0.3], [100, 0.22]], C.accent2);
	curve([[0, 0.95], [25, 0.94], [50, 0.9], [75, 0.75], [100, 0.5]], C.accent1);
	txt(s, "variety", { x: px(100) + 0.08, y: py(0.22) - 0.12, w: 1, h: 0.25, fontSize: 12, bold: true, color: C.accent2 });
	txt(s, "task score", { x: px(100) + 0.08, y: py(0.5) - 0.12, w: 1, h: 0.25, fontSize: 12, bold: true, color: C.accent1 });
	txt(s, "0%", { x: ox - 0.2, y: oy + 0.05, w: 0.5, h: 0.25, fontSize: 10, align: "center" });
	txt(s, "100% synthetic", { x: px(100) - 1.2, y: oy + 0.05, w: 1.4, h: 0.25, fontSize: 10, align: "right" });
	txt(s, "quality vs 0% adapter", { x: ox - 0.95, y: oy - ah / 2 - 0.15, w: 1.5, h: 0.3, fontSize: 10, rotate: 270, align: "center" });
	rbox(s, { x: ox + 0.15, y: oy - 0.45, w: 1.35, h: 0.32, fill: { color: C.text1 } });
	txt(s, "HYPOTHESIS", { x: ox + 0.15, y: oy - 0.45, w: 1.35, h: 0.32, fontSize: 10, bold: true, color: C.background1, align: "center", valign: "middle", charSpacing: 1.5 });
	txt(s, "Also expected", { x: 7.3, y: 1.8, w: 2.3, h: 0.35, fontSize: 14, bold: true });
	[["Accumulating", "keeping old data slows collapse vs replacing it"], ["Bigger adapters", "rank 64 degrades more than rank 4 at 100%"]].forEach(([h, t], i) => {
		txt(s, h, { x: 7.3, y: 2.3 + i * 1.05, w: 2.3, h: 0.3, fontSize: 13, bold: true, color: C.accent2 });
		txt(s, t, { x: 7.3, y: 2.62 + i * 1.05, w: 2.3, h: 0.6, fontSize: 12 });
	});
}

// 11. Mitigation
{
	const s = slide("CONTENT", "A fix counts only if it wins back at least half of what 100% synthetic data took away",
		"Two main candidates. A perplexity filter: generate three times more answers and keep the ones the base model finds most natural. " +
		"It needs no external model, so it is free. And a floor of 20% human data inside every generation. " +
		"A fix counts if it recovers half the gap on two of the three primary metrics.");
	const lx = 3.3, full = 5.6;
	const bars = [
		["0% synthetic", 1.0, { color: C.accent1 }, null],
		["100% synthetic", 0.45, { color: C.accent2 }, null],
		["+ perplexity filter", 0.62, null, "?"],
		["+ 20% human floor", 0.75, null, "?"],
	];
	bars.forEach(([label, v, fill, q], i) => {
		const y = 1.7 + i * 0.75;
		txt(s, label, { x: 0.5, y, w: 2.6, h: 0.5, fontSize: 14, bold: i < 2, valign: "middle", align: "right" });
		if (fill) box(s, { x: lx, y, w: full * v, h: 0.5, fill });
		else {
			box(s, { x: lx, y, w: full * 0.45, h: 0.5, fill: { color: C.accent2, transparency: 40 } });
			box(s, { x: lx + full * 0.45, y, w: full * (v - 0.45), h: 0.5, fill: { color: C.background1 }, line: { color: C.accent2, width: 1.5, dashType: "dash" } });
			txt(s, q, { x: lx + full * v + 0.1, y, w: 0.4, h: 0.5, fontSize: 20, bold: true, color: C.accent2, valign: "middle" });
		}
	});
	const thr = lx + full * (0.45 + 0.55 / 2);
	seg(s, thr, 1.55, thr, 4.85, C.text1, 1.5, "dash");
	txt(s, "half the gap", { x: thr - 0.8, y: 4.9, w: 1.6, h: 0.3, fontSize: 11, bold: true, align: "center" });
	txt(s, "bar lengths illustrative", { x: 0.5, y: 4.9, w: 2.6, h: 0.3, fontSize: 10, italic: true, color: C.accent4, align: "right" });
}

// 12. Limits and plan
{
	const s = slide("CONTENT", "One 3B model and two tasks: this tests a mechanism, not every LLM",
		"Honest limits: one model size, two tasks, synthetic answers but human prompts. The plan goes in this order; the pilot comes first " +
		"and fixes throughput and the evaluation mode before the full grid.");
	txt(s, "Limits", { x: 0.5, y: 1.6, w: 3.6, h: 0.4, fontSize: 18, bold: true, color: C.accent2 });
	txt(s, [
		"One base model (Llama 3.2 3B)",
		"Two tasks: instructions and Python code",
		"Prompts stay human; only answers are synthetic",
	].map((t, i, a) => ({ text: t, options: { bullet: true, breakLine: i < a.length - 1, paraSpaceAfter: 10 } })),
		{ x: 0.5, y: 2.15, w: 3.8, h: 2.0, fontSize: 14 });
	txt(s, "Plan", { x: 4.9, y: 1.6, w: 3, h: 0.4, fontSize: 18, bold: true, color: C.accent1 });
	const steps = ["Pilot", "Dose", "Generations", "Capacity", "Mitigation"];
	const tx = 5.15, step = 1.03, ty = 2.75;
	seg(s, tx, ty, tx + step * 4, ty, C.accent4, 2);
	steps.forEach((t, i) => {
		const now = i === 0;
		s.addShape(S.ellipse, { x: tx + i * step - 0.15, y: ty - 0.15, w: 0.3, h: 0.3, fill: { color: now ? C.accent2 : C.background1 }, line: { color: now ? C.accent2 : C.accent4, width: 2 } });
		txt(s, t, { x: tx + i * step - 0.5, y: ty + 0.25, w: 1.0, h: 0.3, fontSize: 11, bold: now, align: "center" });
	});
	txt(s, "▲ now: pipeline built, pilot runs", { x: tx - 0.15, y: ty + 0.65, w: 3.5, h: 0.3, fontSize: 11, bold: true, color: C.accent2 });
}

// 13. Closing
{
	const s = slide("DARK", null, "End on this sentence. No 'thank you' slide; take questions from here.");
	txt(s, "If synthetic data ends up in fine-tuning, we should know how much is too much, and what to watch to catch it early.",
		{ x: 0.6, y: 1.3, w: 5.8, h: 2.6, fontSize: 28, bold: true, color: C.background1 });
	txt(s, "Michał Rawski  ·  AGH University of Krakow", { x: 0.6, y: 4.7, w: 6, h: 0.3, fontSize: 12, color: C.accent4 });
	histogram(s, { x: 7.0, y: 1.6, w: 2.4, h: 1.2, sigma: 1.0, peakScale: 0.3 });
	histogram(s, { x: 7.0, y: 3.2, w: 2.4, h: 1.2, sigma: 0.33, peakScale: 0.9, baseColor: C.accent2 });
	txt(s, "what we keep", { x: 7.0, y: 2.85, w: 2.4, h: 0.25, fontSize: 10, color: C.accent4, align: "center" });
	txt(s, "what we risk", { x: 7.0, y: 4.45, w: 2.4, h: 0.25, fontSize: 10, color: C.accent4, align: "center" });
}

(async () => {
	const out = path.join(__dirname, "model-collapse-lora.pptx");
	await pres.writeFile({ fileName: out });
	await applyTheme(out, THEME);
	const { lora, base, pct } = loraShare();
	console.log(out, { lora, base, pct: pct.toFixed(3) });
})();
