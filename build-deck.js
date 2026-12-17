// Builds model-collapse-lora.pptx. Content source: plan-slajdow.md, prompt.txt and docs/experimental-design.md.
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
const C = pres.SchemeColor;
const S = pres.ShapeType;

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
	const s = slide("DARK", null, "Title, 20 seconds: what the thesis is about in one sentence.");
	txt(s, "ENGINEERING THESIS · AGH UNIVERSITY OF KRAKOW", { x: 0.6, y: 0.7, w: 6, h: 0.3, fontSize: 11, color: C.accent3, bold: true, charSpacing: 2 });
	txt(s, "What happens when language models learn from language models?", { x: 0.6, y: 1.2, w: 5.6, h: 2.0, fontSize: 34, bold: true, color: C.background1 });
	txt(s, "Empirical Analysis of Degradation of Language Models Trained on AI-Generated Data Using Low-Rank Adaptation",
		{ x: 0.6, y: 3.35, w: 5.4, h: 0.7, fontSize: 13, color: C.accent4 });
	[[1.0, 0.55], [0.6, 0.95], [0.32, 1.7]].forEach(([sigma, ps], i) =>
		histogram(s, { x: 6.7, y: 0.9 + i * 1.45, w: 2.7, h: 1.15, sigma, peakScale: ps * 0.55 }));
	["gen 0", "gen 2", "gen 5"].forEach((t, i) => txt(s, t, { x: 9.45, y: 1.85 + i * 1.45, w: 0.5, h: 0.2, fontSize: 9, color: C.accent4 }));
}

// 2. Hook: the loop
{
	const s = slide("DARK", null,
		"40 seconds. This loop is already closed: a growing share of web text is machine-written, and the next models are trained on the web. " +
		"So the question is what this does to the models.");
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

// 3. Creativity: common pieces in, unique combinations out
{
	const s = slide("CONTENT", "Creativity is turning common pieces into combinations nobody has made before",
		"50 seconds. The pieces we communicate with are not unique: the same words, themes and ideas appear everywhere. " +
		"Books share their themes, yet each specific combination is new. Creativity, in this view, is understanding common inputs well enough " +
		"to build unique outputs from them. Models retrained on their own text seem to drift the other way, toward the same generic combinations.");
	const words = { love: C.accent1, loss: C.accent3, home: C.accent5, journey: C.accent6, secret: C.accent4, war: C.accent2 };
	const cw = 0.72, ch = 0.3, gap = 0.08;
	const chip = (x, y, w) => {
		rbox(s, { x, y, w: cw, h: ch, fill: { color: words[w], transparency: 55 } });
		txt(s, w, { x, y, w: cw, h: ch, fontSize: 10, bold: true, align: "center", valign: "middle" });
	};
	const line = (x, y, ws) => ws.forEach((w, k) => chip(x + k * (cw + gap), y, w));
	const row = (y, head, sub, color, proc, outs, caption) => {
		txt(s, head, { x: 0.5, y: y + 0.1, w: 1.5, h: 0.6, fontSize: 15, bold: true, color });
		txt(s, sub, { x: 0.5, y: y + 0.72, w: 1.4, h: 0.45, fontSize: 10, color: C.accent4 });
		line(2.0, y + 0.18, ["love", "loss", "home"]);
		line(2.0, y + 0.58, ["journey", "secret", "war"]);
		arrow(s, 4.4, y + 0.53, 4.72, y + 0.53, C.text1, 1.5);
		rbox(s, { x: 4.8, y: y + 0.15, w: 1.35, h: 0.76, fill: { color } });
		txt(s, proc, { x: 4.8, y: y + 0.15, w: 1.35, h: 0.76, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle" });
		arrow(s, 6.2, y + 0.53, 6.52, y + 0.53, C.text1, 1.5);
		outs.forEach((ws, i) => line(6.65, y + i * (ch + gap), ws));
		txt(s, caption, { x: 6.65, y: y + 1.12, w: 2.4, h: 0.25, fontSize: 10, bold: true, color });
	};
	box(s, { x: 0.35, y: 1.45, w: 9.3, h: 1.6, fill: { color: C.accent1, transparency: 92 } });
	row(1.55, "Creativity", "common pieces in, unique combinations out", C.accent1, "understanding",
		[["loss", "home", "secret"], ["war", "love", "journey"], ["secret", "journey", "loss"]], "every combination is new");
	box(s, { x: 0.35, y: 3.2, w: 9.3, h: 1.6, fill: { color: C.accent2, transparency: 92 } });
	row(3.3, "Model on its own output", "same pieces in, increasingly similar output", C.accent2, "model, trained on own text",
		[["love", "home", "journey"], ["love", "home", "journey"], ["love", "home", "journey"]], "drifts toward the same combination");
}

// 4. Model collapse, with readable axes
{
	const s = slide("CONTENT", "A model trained on its own text loses exactly those rare combinations, one generation at a time",
		"60 seconds. How to read this: each bar is a way of saying something. In the middle are the common, safe phrasings; at the edges, the rare ones. " +
		"The height is how often the model uses it. Each generation trains on the previous one's text, and the edges disappear first. " +
		"That is Shumailov et al., Nature 2024. This picture comes back several times.");
	[["Generation 0", 1.0], ["Generation 2", 0.62], ["Generation 5", 0.33]].forEach(([label, sigma], i) => {
		const x = 1.0 + i * 2.95;
		histogram(s, { x, y: 1.85, w: 2.5, h: 2.1, sigma, peakScale: 0.3 });
		txt(s, "common", { x: x + 0.75, y: 4.0, w: 1.0, h: 0.22, fontSize: 9, color: C.accent4, align: "center" });
		txt(s, "rare", { x, y: 4.0, w: 0.5, h: 0.22, fontSize: 9, color: C.accent3, bold: true });
		txt(s, "rare", { x: x + 2.0, y: 4.0, w: 0.5, h: 0.22, fontSize: 9, color: C.accent3, bold: true, align: "right" });
		txt(s, label, { x, y: 4.28, w: 2.5, h: 0.3, fontSize: 14, bold: true, align: "center" });
		if (i < 2) arrow(s, x + 2.55, 3.0, x + 2.9, 3.0, C.accent2, 2);
	});
	txt(s, "how often the model says it", { x: -0.55, y: 2.75, w: 2.2, h: 0.3, fontSize: 10, color: C.accent4, rotate: 270, align: "center" });
	txt(s, "← ways of saying something →", { x: 1.0, y: 4.62, w: 2.5, h: 0.25, fontSize: 10, color: C.accent4, align: "center" });
	txt(s, "orange = rare phrasings: they vanish first", { x: 4.3, y: 4.62, w: 3.5, h: 0.25, fontSize: 11, bold: true, color: C.accent3 });
	txt(s, "Illustration after Shumailov et al., Nature 2024", { x: 6.9, y: 4.95, w: 2.6, h: 0.22, fontSize: 9, italic: true, color: C.accent4, align: "right" });
}

// 5. Flattening, and the motivation
{
	const s = slide("CONTENT", "In principle, retraining on its own output could keep the variety. So far, studies see it shrink",
		"50 seconds. A system that recombines well could, in principle, learn from its own output and stay just as varied. " +
		"The studies so far observe the opposite: each round tends to be more generic. That fits the idea that the loop averages the data, " +
		"but it does not prove why. The motivation behind this work is an intuition, not a result: models may not yet handle language well enough " +
		"to avoid flattening it. The thesis does not answer that; it measures one concrete piece of it.");
	rbox(s, { x: 0.5, y: 2.05, w: 2.2, h: 0.8, fill: { color: C.text1 } });
	txt(s, "Train on own output", { x: 0.5, y: 2.05, w: 2.2, h: 0.8, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle" });
	arrow(s, 2.75, 2.3, 3.55, 1.75, C.accent4, 2);
	arrow(s, 2.75, 2.6, 3.55, 3.15, C.accent4, 2);
	txt(s, "Possible in principle", { x: 3.7, y: 1.4, w: 3.0, h: 0.3, fontSize: 13, bold: true, color: C.accent1 });
	txt(s, "variety is preserved", { x: 3.7, y: 1.72, w: 3.0, h: 0.3, fontSize: 12, color: C.accent4 });
	histogram(s, { x: 6.9, y: 1.3, w: 2.5, h: 0.8, sigma: 1.0, peakScale: 0.3 });
	txt(s, "What studies observe so far", { x: 3.7, y: 2.95, w: 3.0, h: 0.3, fontSize: 13, bold: true, color: C.accent2 });
	txt(s, "variety shrinks, output gets more generic", { x: 3.7, y: 3.27, w: 3.0, h: 0.3, fontSize: 12, color: C.accent4 });
	histogram(s, { x: 6.9, y: 2.85, w: 2.5, h: 0.8, sigma: 0.38, peakScale: 0.3, baseColor: C.accent2 });
	box(s, { x: 0.5, y: 3.95, w: 9.0, h: 0.85, fill: { color: C.background2 } });
	txt(s, [
		{ text: "The motivation:  ", options: { bold: true, color: C.accent2 } },
		{ text: "is this a limit of how well models handle language? That question stays open, but how fast the flattening goes, and what slows it, can be measured." },
	], { x: 0.75, y: 4.0, w: 8.5, h: 0.75, fontSize: 13, valign: "middle" });
	txt(s, "Shumailov et al. 2024; Guo et al. 2024; Briesch et al. 2024", { x: 5.4, y: 4.95, w: 4.1, h: 0.22, fontSize: 9, italic: true, color: C.accent4, align: "right" });
}

// 7. LoRA on seven matrices
{
	const { lora, base, pct } = loraShare();
	const s = slide("CONTENT", "LoRA freezes the model and attaches a small trainable side path to each of its seven matrices",
		`50 seconds. Every transformer layer has four attention matrices (query, key, value, output) and three in the feed-forward part (gate, up, down). ` +
		`They stay frozen. Next to each, LoRA adds two thin matrices, B times A, and only those are trained. Repeated over all 28 layers, that is ` +
		`${(lora / 1e6).toFixed(1)} M of ${(base / 1e9).toFixed(2)} B parameters. Cheap, so it is how most people fine-tune today, and exactly the path synthetic data will flow through.`);
	const group = (x, w, label) => {
		box(s, { x, y: 1.55, w, h: 2.75, fill: { color: C.background2 } });
		txt(s, label, { x: x + 0.15, y: 1.65, w: w - 0.3, h: 0.3, fontSize: 13, bold: true });
	};
	group(0.5, 3.75, "Attention");
	group(4.4, 2.9, "Feed-forward (MLP)");
	const mat = (x, name) => {
		box(s, { x, y: 2.15, w: 0.7, h: 1.1, fill: { color: C.accent4 } });
		txt(s, name, { x, y: 2.15, w: 0.7, h: 1.1, fontSize: 13, bold: true, color: C.background1, align: "center", valign: "middle" });
		txt(s, "+", { x, y: 3.28, w: 0.7, h: 0.2, fontSize: 12, bold: true, align: "center", color: C.accent2 });
		box(s, { x: x + 0.12, y: 3.5, w: 0.12, h: 0.55, fill: { color: C.accent2 } });
		box(s, { x: x + 0.3, y: 3.5, w: 0.3, h: 0.12, fill: { color: C.accent2 } });
		txt(s, "BA", { x: x + 0.3, y: 3.68, w: 0.35, h: 0.25, fontSize: 9, bold: true, color: C.accent2 });
	};
	["q", "k", "v", "o"].forEach((n, i) => mat(0.7 + i * 0.88, n));
	["gate", "up", "down"].forEach((n, i) => mat(4.6 + i * 0.88, n));
	txt(s, "× 28 layers", { x: 0.5, y: 4.4, w: 2, h: 0.3, fontSize: 12, bold: true, color: C.accent4 });
	box(s, { x: 2.6, y: 4.47, w: 0.18, h: 0.18, fill: { color: C.accent4 } });
	txt(s, "frozen", { x: 2.85, y: 4.43, w: 0.8, h: 0.25, fontSize: 11, color: C.accent4 });
	box(s, { x: 3.65, y: 4.47, w: 0.18, h: 0.18, fill: { color: C.accent2 } });
	txt(s, "trained (rank 16)", { x: 3.9, y: 4.43, w: 1.6, h: 0.25, fontSize: 11, color: C.accent2 });
	txt(s, `${pct.toFixed(2)}%`, { x: 7.6, y: 1.9, w: 2.0, h: 0.8, fontSize: 40, bold: true, color: C.accent2 });
	txt(s, "of the weights are trained", { x: 7.6, y: 2.7, w: 1.9, h: 0.5, fontSize: 13, bold: true });
	txt(s, `${(lora / 1e6).toFixed(1)} M of ${(base / 1e9).toFixed(2)} B parameters in Llama 3.2 3B`, { x: 7.6, y: 3.25, w: 1.9, h: 0.6, fontSize: 10, color: C.accent4 });
}

// 8. The gap
{
	const s = slide("CONTENT", "LoRA doesn't stop collapse; nobody has measured the safe dose, or whether adapter size matters",
		"40 seconds. This work does not claim to discover collapse under LoRA: recent papers show it. What nobody has isolated is the dose at constant data size, " +
		"adapter capacity as a controlled variable, code checked by running tests, and mitigations compared under one protocol.");
	const col = (x, head, color, items) => {
		box(s, { x, y: 1.6, w: 4.3, h: 2.9, fill: { color, transparency: 88 } });
		txt(s, head, { x: x + 0.3, y: 1.8, w: 3.8, h: 0.4, fontSize: 18, bold: true, color });
		txt(s, items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, paraSpaceAfter: 8 } })),
			{ x: x + 0.3, y: 2.35, w: 3.8, h: 2.0, fontSize: 13 });
	};
	col(0.5, "We know", C.accent1, [
		"QLoRA r = 16 still collapses over 6 generations (Mitchell 2026)",
		"LoRA collapses over 20 generations (Kovač et al., EMNLP 2025)",
		"Same on Llama 3.2 3B Instruct itself (Luo et al., 2026)",
	]);
	col(5.2, "We don't know", C.accent2, [
		"How much synthetic data hurts at constant dataset size",
		"Whether adapter size changes the damage",
		"What happens on code, measured by running tests",
		"Which mitigation works under one protocol",
	]);
}

// 9. What stays fixed
{
	const s = slide("CONTENT", "Only one factor changes at a time; everything else is identical in every run",
		"40 seconds. Prompts are always human; only the answers are synthetic. The dataset is always 3,288 examples, the whole oasst1 training split; code is cut to the same size. " +
		"Otherwise there is no way to tell whether synthetic data hurts or simply less human data hurts.");
	const steps = [
		["Human prompts", "oasst1 instructions · Python code", C.accent1],
		["Mix f% synthetic answers", "N = 3,288, always", C.accent2],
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

// 10. Step 1: dose
{
	const s = slide("CONTENT", "Step 1: swap human answers for synthetic ones, keeping the dataset the same size",
		"40 seconds. Six mixtures, from all human to all synthetic. The bar is always the same length: 3,288 examples. " +
		"Each mixture is trained for two tasks with three seeds, so 36 adapters. This shows how much synthetic data it takes before things break.");
	const fr = [0, 10, 25, 50, 75, 100], lx = 1.4, bw = 6.6;
	box(s, { x: lx, y: 1.5, w: 0.2, h: 0.2, fill: { color: C.accent1 } });
	txt(s, "human answers", { x: lx + 0.28, y: 1.47, w: 1.5, h: 0.25, fontSize: 11 });
	box(s, { x: lx + 1.9, y: 1.5, w: 0.2, h: 0.2, fill: { color: C.accent2 } });
	txt(s, "synthetic answers (from the base model)", { x: lx + 2.18, y: 1.47, w: 3.5, h: 0.25, fontSize: 11 });
	fr.forEach((f, i) => {
		const y = 1.95 + i * 0.48;
		txt(s, `${f}%`, { x: 0.5, y, w: 0.75, h: 0.36, fontSize: 14, bold: true, align: "right", valign: "middle", color: f ? C.accent2 : C.accent1 });
		const hw = bw * (1 - f / 100);
		if (hw > 0) box(s, { x: lx, y, w: hw, h: 0.36, fill: { color: C.accent1 } });
		if (f > 0) box(s, { x: lx + hw, y, w: bw - hw, h: 0.36, fill: { color: C.accent2 } });
	});
	txt(s, "always\n3,288\nexamples", { x: lx + bw + 0.2, y: 2.9, w: 1.3, h: 0.9, fontSize: 13, bold: true, color: C.accent4 });
	txt(s, "2 tasks × 6 mixtures × 3 seeds = 36 adapters", { x: lx, y: 4.9, w: 6, h: 0.3, fontSize: 12, color: C.accent4 });
}

// 11. Step 2: generations
{
	const s = slide("CONTENT", "Step 2: each generation learns only from the one before",
		"40 seconds. Generation zero is the adapter trained on human data. It answers the human prompts; generation one trains on those answers, and so on, five times. " +
		"Underneath is the same picture as before: the expected outcome is the edges disappearing.");
	const names = ["Gen 0", "Gen 1", "Gen 2", "Gen 3", "Gen 4", "Gen 5"];
	names.forEach((n, i) => {
		const x = 0.5 + i * 1.55;
		rbox(s, { x, y: 1.7, w: 1.2, h: 0.7, fill: { color: i === 0 ? C.accent1 : C.accent2 } });
		txt(s, n, { x, y: 1.7, w: 1.2, h: 0.7, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle" });
		if (i < 5) arrow(s, x + 1.24, 2.05, x + 1.51, 2.05, C.text1, 1.5);
		histogram(s, { x: x + 0.05, y: 2.8, w: 1.1, h: 1.15, sigma: 1.0 - i * 0.13, peakScale: 0.32, bars: 13, baseColor: i === 0 ? C.accent1 : C.accent2 });
	});
	txt(s, "trained on human data", { x: 0.3, y: 4.1, w: 1.6, h: 0.3, fontSize: 10, color: C.accent1, align: "center" });
	txt(s, "each trained on the previous generation's answers →", { x: 2.05, y: 4.1, w: 5, h: 0.3, fontSize: 10, color: C.accent2 });
	txt(s, "Expected picture, not results", { x: 6.9, y: 4.95, w: 2.6, h: 0.22, fontSize: 9, italic: true, color: C.accent4, align: "right" });
}

// 12. Step 3: replace vs accumulate
{
	const s = slide("CONTENT", "Step 3: does keeping older data slow the collapse?",
		"40 seconds. Two ways to feed the next generation. Replace: only the previous generation's answers. Accumulate: the human data and every earlier generation stay in the pool, " +
		"and the same 3,288 are sampled from it. Same size in both, so only the mix differs. The literature suggests accumulating slows collapse (Gerstgrasser 2024, Kazdan 2025); this is tested under LoRA.");
	const cx = 2.6, cw = 1.6, rh = 1.05;
	["Gen 1", "Gen 2", "Gen 3", "Gen 4"].forEach((g, j) => txt(s, g, { x: cx + j * cw, y: 1.5, w: cw - 0.2, h: 0.3, fontSize: 12, bold: true, align: "center" }));
	const row = (y, head, sub) => {
		txt(s, head, { x: 0.5, y: y + 0.12, w: 1.9, h: 0.35, fontSize: 16, bold: true });
		txt(s, sub, { x: 0.5, y: y + 0.5, w: 1.9, h: 0.5, fontSize: 10, color: C.accent4 });
	};
	row(1.9, "Replace", "only the previous generation");
	row(3.25, "Accumulate", "everything so far, resampled to the same size");
	const shade = (k) => Math.max(0, 70 - k * 22);
	for (let j = 0; j < 4; j++) {
		const x = cx + j * cw;
		box(s, { x, y: 1.9, w: cw - 0.2, h: rh, fill: { color: C.accent2, transparency: shade(j) } });
		txt(s, `Gen ${j} answers`, { x, y: 1.9, w: cw - 0.2, h: rh, fontSize: 10, bold: true, align: "center", valign: "middle", color: C.text1 });
		const parts = j + 2, ph = rh / parts;
		for (let p = 0; p < parts; p++) {
			box(s, { x, y: 3.25 + p * ph, w: cw - 0.2, h: ph - 0.02, fill: p === 0 ? { color: C.accent1 } : { color: C.accent2, transparency: shade(p - 1) } });
		}
	}
	box(s, { x: cx, y: 4.6, w: 0.2, h: 0.2, fill: { color: C.accent1 } });
	txt(s, "human", { x: cx + 0.28, y: 4.57, w: 0.8, h: 0.25, fontSize: 11 });
	box(s, { x: cx + 1.1, y: 4.6, w: 0.2, h: 0.2, fill: { color: C.accent2 } });
	txt(s, "synthetic, darker = later generation", { x: cx + 1.38, y: 4.57, w: 3.2, h: 0.25, fontSize: 11 });
	txt(s, "every block = 3,288 examples", { x: 6.4, y: 4.57, w: 3.1, h: 0.25, fontSize: 11, bold: true, color: C.accent4, align: "right" });
}

// 13. Metrics
{
	const s = slide("CONTENT", "Collapse is measured three ways: surprise at human text, variety of answers, and the task score",
		"40 seconds. Every metric is compared with the adapter trained on 0% synthetic data, averaged over seeds, with a bootstrap confidence interval. " +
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

// 14. Hypothesis
{
	const s = slide("CONTENT", "Variety is expected to drop before the task score does: benchmarks notice the problem last",
		"50 seconds. A sketch of the hypothesis, not a result. Diversity should start falling early, with a knee around 20 to 30 percent synthetic, " +
		"while the benchmark score holds until much later. Accumulating data is also expected to slow collapse compared with replacing it. " +
		"If resources allow, a further test is whether larger adapters degrade more. All hypotheses and decision rules were written down before any results.");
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
	txt(s, "Accumulating", { x: 7.3, y: 2.3, w: 2.3, h: 0.3, fontSize: 13, bold: true, color: C.accent2 });
	txt(s, "keeping old data slows collapse vs replacing it", { x: 7.3, y: 2.62, w: 2.3, h: 0.6, fontSize: 12 });
}

// 15. Mitigation
{
	const s = slide("CONTENT", "A fix counts only if it wins back at least half of what 100% synthetic data took away",
		"40 seconds. Two candidates. A perplexity filter: generate three times more answers and keep the ones the base model finds most natural; " +
		"it needs no external model, so it is free. And a floor of 20% human data inside every generation. " +
		"A fix counts if it recovers half the gap on two of the three main metrics.");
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

// Infrastructure: configs and plug-in modules (diploma-thesis/)
{
	const s = slide("CONTENT", "Runs are YAML configs; datasets and metrics are plugins the config picks by name",
		"50 seconds. One settings file lists the grid: tasks, seeds, synthetic shares, generations and regimes. " +
		"A script turns it into 48 run configs: 36 dose-response runs and 12 recursion runs of five generations, so 96 adapters in total. " +
		"One entry point runs a config: for each generation it produces the synthetic answers, trains the adapter and evaluates it; finished steps are skipped on restart. " +
		"Datasets and metrics are modules behind two small interfaces. A dataset only has to load conversations; a metric only has to score a model on the test split " +
		"and return one raw record per item, never a summary. Each is registered under a name, and the config lists those names. " +
		"Adding a dataset or a metric means one new class and one registry line; the pipeline itself does not change.");
	box(s, { x: 0.5, y: 1.55, w: 2.75, h: 2.6, fill: { color: C.text2 } });
	txt(s, "configs/general.yaml", { x: 0.62, y: 1.63, w: 2.55, h: 0.25, fontSize: 9, bold: true, color: C.accent3, fontFace: "Courier New" });
	txt(s, [
		"model_id: …3B-Instruct", "train_size: 3288", "seed: 1", "synthetic_fraction: 0.0", "generations: 0",
		{ t: "dataset: oasst1", hl: true }, { t: "evaluations:", hl: true }, { t: " [perplexity,", hl: true }, { t: "  diversity, ifeval]", hl: true },
	].map((t, i, arr) => ({ text: t.t ?? t, options: { breakLine: i < arr.length - 1, paraSpaceAfter: 2, ...(t.hl ? { color: C.accent3, bold: true } : {}) } })),
		{ x: 0.62, y: 1.95, w: 2.6, h: 2.15, fontSize: 9, color: C.background1, fontFace: "Courier New" });
	const stepBox = (y, head, sub, color) => {
		rbox(s, { x: 3.5, y, w: 1.85, h: 1.2, fill: { color } });
		txt(s, head, { x: 3.6, y: y + 0.1, w: 1.7, h: 0.3, fontSize: 10.5, bold: true, color: C.background1, fontFace: "Courier New" });
		txt(s, sub, { x: 3.6, y: y + 0.42, w: 1.7, h: 0.75, fontSize: 10, color: C.background1 });
	};
	stepBox(1.55, "make_configs.py", ".env grid → 48 configs, 96 adapters", C.accent5);
	arrow(s, 4.42, 2.78, 4.42, 2.9, C.text1, 1.5);
	stepBox(2.95, "main.py", "per generation: answers → train → evaluate", C.accent1);
	arrow(s, 3.28, 2.15, 3.47, 2.15, C.text1, 1.5);
	const registry = (y, h, head, proto, items) => {
		box(s, { x: 5.7, y, w: 3.8, h, fill: { color: C.background2 } });
		txt(s, head, { x: 5.85, y: y + 0.08, w: 3.5, h: 0.28, fontSize: 11, bold: true, color: C.accent2, fontFace: "Courier New" });
		txt(s, proto, { x: 5.85, y: y + 0.38, w: 3.5, h: 0.3, fontSize: 10 });
		let x = 5.85, row = 0;
		items.forEach((it) => {
			const w = 0.16 + it.length * 0.085;
			if (x + w > 9.4) { x = 5.85; row++; }
			rbox(s, { x, y: y + 0.75 + row * 0.36, w, h: 0.28, fill: { color: C.background1 }, line: { color: C.accent4, width: 0.75 } });
			txt(s, it, { x, y: y + 0.75 + row * 0.36, w, h: 0.28, fontSize: 9, align: "center", valign: "middle", fontFace: "Courier New" });
			x += w + 0.08;
		});
	};
	registry(1.55, 1.15, "DATASETS", "load() → conversations", ["oasst1", "code_search_net"]);
	registry(2.85, 1.45, "EVALUATIONS", "run(model, test) → one raw record per item", ["perplexity", "diversity", "ifeval", "humaneval_plus", "mbpp_plus"]);
	arrow(s, 5.4, 3.5, 5.67, 3.5, C.text1, 1.5);
	arrow(s, 5.4, 3.3, 5.67, 2.2, C.text1, 1.5);
	box(s, { x: 0.5, y: 4.45, w: 9.0, h: 0.5, fill: { color: C.accent1, transparency: 88 } });
	txt(s, [
		{ text: "New dataset or metric = one class + one registry line", options: { bold: true, color: C.accent1 } },
		{ text: "   ·   the pipeline itself stays unchanged" },
	], { x: 0.7, y: 4.45, w: 8.6, h: 0.5, fontSize: 11.5, valign: "middle" });
}

// 16. Status
{
	const s = slide("CONTENT", "The setup is ready: once lab GPUs are granted, every training run starts and analysis follows",
		"40 seconds. The whole pipeline, from data preparation through training to evaluation, is built, and a smoke run on the 1B model has passed. " +
		"Every run is one config file and resumes where it stopped. As soon as lab machines are granted, all trainings start, and results can be analysed as they come in. " +
		"The full grid is 96 adapters: 36 for the dose-response and 60 for the recursion; extensions depend on the resources. Scope: one 3B model and two tasks, so this tests a mechanism, not every LLM.");
	const steps = [["Pipeline built, smoke run passed", true], ["Lab GPU access", false], ["All training runs", false], ["Analysis", false]];
	const tx = 1.2, step = 2.4, ty = 2.3;
	seg(s, tx, ty, tx + step * 3, ty, C.accent4, 2.5);
	steps.forEach(([t, done], i) => {
		const x = tx + i * step;
		s.addShape(S.ellipse, { x: x - 0.28, y: ty - 0.28, w: 0.56, h: 0.56, fill: { color: done ? C.accent1 : C.background1 }, line: { color: done ? C.accent1 : C.accent4, width: 2.5 } });
		if (done) txt(s, "✓", { x: x - 0.28, y: ty - 0.28, w: 0.56, h: 0.56, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle" });
		txt(s, t, { x: x - 0.9, y: ty + 0.42, w: 1.8, h: 0.55, fontSize: 13, bold: true, align: "center", color: done ? C.accent1 : C.text1 });
	});
	box(s, { x: 0.5, y: 3.75, w: 9.0, h: 1.05, fill: { color: C.background2 } });
	txt(s, [
		{ text: "Core: ", options: { bold: true, color: C.accent1 } },
		{ text: "dose-response and generations (replace and accumulate) on both tasks.   ", options: {} },
		{ text: "If resources allow: ", options: { bold: true, color: C.accent2 } },
		{ text: "adapter ranks 4 and 64, mitigations." },
	], { x: 0.75, y: 3.85, w: 8.5, h: 0.85, fontSize: 13, valign: "middle" });
}

// 17. Closing: the open question
{
	const s = slide("DARK", null,
		"30 seconds. The bigger question behind all this: will AI keep improving at its current pace, or will relying on AI-generated text instead of human writing " +
		"create a bottleneck that is hard to get around? This thesis measures one small piece of that. End here; take questions.");
	txt(s, "Will AI keep its curve, or will learning from its own output become the bottleneck?",
		{ x: 0.6, y: 1.3, w: 5.2, h: 2.6, fontSize: 28, bold: true, color: C.background1 });
	const ox = 6.2, oy = 4.3;
	seg(s, ox, oy, ox + 3.3, oy, C.accent4, 1);
	seg(s, ox, oy, ox, 1.2, C.accent4, 1);
	[[0, 0], [0.5, 0.1], [1.0, 0.3], [1.5, 0.65], [1.8, 1.0]].reduce((a, b) => (seg(s, ox + a[0], oy - a[1], ox + b[0], oy - b[1], C.accent1, 3.5), b));
	[[1.8, 1.0], [2.3, 1.8], [2.8, 2.9]].reduce((a, b) => (seg(s, ox + a[0], oy - a[1], ox + b[0], oy - b[1], C.accent1, 2.5, "dash"), b));
	[[1.8, 1.0], [2.3, 1.3], [2.8, 1.4], [3.2, 1.42]].reduce((a, b) => (seg(s, ox + a[0], oy - a[1], ox + b[0], oy - b[1], C.accent2, 2.5, "dash"), b));
	txt(s, "?", { x: ox + 1.5, y: 1.6, w: 0.6, h: 0.8, fontSize: 40, bold: true, color: C.accent3, align: "center" });
	txt(s, "keeps climbing", { x: ox + 2.0, y: 1.05, w: 1.5, h: 0.25, fontSize: 10, color: C.accent1, bold: true });
	txt(s, "data bottleneck", { x: ox + 2.2, y: oy - 1.25, w: 1.5, h: 0.25, fontSize: 10, color: C.accent2, bold: true });
	txt(s, "time →", { x: ox + 2.5, y: oy + 0.08, w: 0.8, h: 0.25, fontSize: 10, color: C.accent4, align: "right" });
	txt(s, "capability", { x: ox - 0.15, y: 0.9, w: 1.2, h: 0.25, fontSize: 10, color: C.accent4 });
}

(async () => {
	const out = path.join(__dirname, "model-collapse-lora.pptx");
	await pres.writeFile({ fileName: out });
	await applyTheme(out, THEME);
	console.log(out);
})();
