const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "SpeakX";
pres.title = "SpeakX Adaptive Learning System";

// ============================================================
// COLOR PALETTE — Deep navy + orange accent + teal secondary
// ============================================================
const C = {
  bg:        "0D1B2A",  // deep navy
  bgLight:   "1B2838",  // slightly lighter navy for cards
  bgCard:    "162032",  // card background
  white:     "FFFFFF",
  offWhite:  "E0E6ED",
  muted:     "A0B0C0",  // muted text (brighter for projection readability)
  accent:    "FF6B35",  // vibrant orange
  teal:      "00B4D8",  // teal
  tealDark:  "0077B6",  // darker teal
  green:     "06D6A0",  // success green
  red:       "EF476F",  // warning red
  yellow:    "FFD166",  // yellow highlight
  purple:    "7B61FF",  // purple
};

// ============================================================
// HELPER FUNCTIONS
// ============================================================
function makeShadow(opacity = 0.3) {
  return { type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity };
}

function addSlideNumber(slide, num) {
  slide.addText(String(num), {
    x: 9.2, y: 5.15, w: 0.5, h: 0.3,
    fontSize: 9, color: C.muted, align: "right", fontFace: "Calibri",
  });
}

function darkSlide(num) {
  const s = pres.addSlide();
  s.background = { color: C.bg };
  if (num) addSlideNumber(s, num);
  return s;
}

// ============================================================
// SLIDE 1 — Title
// ============================================================
let s1 = darkSlide();
// Top accent line
s1.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.accent } });
// Title
s1.addText("SpeakX", {
  x: 0.8, y: 1.3, w: 8.4, h: 0.9, fontSize: 52, fontFace: "Arial Black",
  color: C.accent, bold: true, margin: 0,
});
s1.addText("Adaptive Learning", {
  x: 0.8, y: 2.1, w: 8.4, h: 0.8, fontSize: 44, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s1.addText("Same Story. Personalized Journey.", {
  x: 0.8, y: 3.1, w: 8.4, h: 0.5, fontSize: 20, fontFace: "Calibri",
  color: C.teal, italic: true, margin: 0,
});
s1.addText("How our AI adapts to every learner \u2014 in real time", {
  x: 0.8, y: 4.6, w: 8.4, h: 0.4, fontSize: 13, fontFace: "Calibri",
  color: C.muted, margin: 0,
});
// Bottom accent line
s1.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.565, w: 10, h: 0.06, fill: { color: C.accent } });

// ============================================================
// SLIDE 2 — Meet Rahul
// ============================================================
let s2 = darkSlide(2);
s2.addText("Meet Rahul", {
  x: 0.8, y: 0.4, w: 8.4, h: 0.7, fontSize: 36, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// Story card
s2.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.4, w: 8.4, h: 3.5, fill: { color: C.bgCard },
  shadow: makeShadow(0.2),
});
// Orange left border on card
s2.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.4, w: 0.06, h: 3.5, fill: { color: C.accent },
});
s2.addText([
  { text: "28 years old, runs a small electronics shop in Lucknow", options: { bullet: true, breakLine: true, color: C.offWhite } },
  { text: "His new supplier speaks only English", options: { bullet: true, breakLine: true, color: C.offWhite } },
  { text: "Rahul understands bits of English but is scared to speak", options: { bullet: true, breakLine: true, color: C.offWhite } },
  { text: 'He downloaded 3 English apps \u2014 all start with "The cat sat on the mat"', options: { bullet: true, breakLine: true, color: C.offWhite } },
  { text: "Rahul deleted all 3 within a week", options: { bullet: true, breakLine: true, color: C.red } },
  { text: "Then Rahul found SpeakX", options: { bullet: true, color: C.accent, bold: true } },
], {
  x: 1.2, y: 1.6, w: 7.6, h: 3.1, fontSize: 16, fontFace: "Calibri",
  paraSpaceAfter: 10, valign: "middle",
});

// ============================================================
// SLIDE 3 — The Problem
// ============================================================
let s3 = darkSlide(3);
s3.addText("The One-Size-Fits-All Problem", {
  x: 0.8, y: 0.4, w: 8.4, h: 0.7, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// Left card — Too Hard
s3.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.4, w: 4.0, h: 3.0, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s3.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.4, w: 4.0, h: 0.06, fill: { color: C.red },
});
s3.addText("Too Hard \u2192 User Feels Stupid", {
  x: 1.1, y: 1.6, w: 3.5, h: 0.4, fontSize: 15, fontFace: "Calibri",
  color: C.red, bold: true, margin: 0,
});
s3.addText([
  { text: "App speaks full English from Day 1", options: { bullet: true, breakLine: true } },
  { text: "Rahul understands 10%", options: { bullet: true, breakLine: true } },
  { text: "Fails every exercise", options: { bullet: true, breakLine: true } },
  { text: "Deletes app in 5 days", options: { bullet: true, bold: true } },
], {
  x: 1.1, y: 2.2, w: 3.5, h: 1.8, fontSize: 13, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 6,
});
// Right card — Too Easy
s3.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.4, w: 4.0, h: 3.0, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s3.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.4, w: 4.0, h: 0.06, fill: { color: C.yellow },
});
s3.addText("Too Easy \u2192 User Gets Bored", {
  x: 5.5, y: 1.6, w: 3.5, h: 0.4, fontSize: 15, fontFace: "Calibri",
  color: C.yellow, bold: true, margin: 0,
});
s3.addText([
  { text: "Priya, MBA from Delhi, same app", options: { bullet: true, breakLine: true } },
  { text: "Everything feels childish", options: { bullet: true, breakLine: true } },
  { text: "No challenge, no growth", options: { bullet: true, breakLine: true } },
  { text: "Deletes app in 3 days", options: { bullet: true, bold: true } },
], {
  x: 5.5, y: 2.2, w: 3.5, h: 1.8, fontSize: 13, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 6,
});
// Bottom stat
s3.addText("70% of language app users quit within the first week", {
  x: 0.8, y: 4.7, w: 8.4, h: 0.4, fontSize: 16, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", margin: 0,
});

// ============================================================
// SLIDE 4 — The SpeakX Difference
// ============================================================
let s4 = darkSlide(4);
s4.addText("What If The App Adapted To You?", {
  x: 0.8, y: 0.6, w: 8.4, h: 0.7, fontSize: 32, fontFace: "Arial Black",
  color: C.white, bold: true, align: "center", margin: 0,
});
s4.addText("Same story. Same characters. Same journey.", {
  x: 0.8, y: 1.8, w: 8.4, h: 0.6, fontSize: 24, fontFace: "Calibri",
  color: C.teal, bold: true, align: "center", margin: 0,
});
s4.addText('But Sia \u2014 our AI mentor \u2014 teaches differently\nbased on YOUR level', {
  x: 0.8, y: 2.7, w: 8.4, h: 0.8, fontSize: 18, fontFace: "Calibri",
  color: C.offWhite, align: "center", margin: 0,
});
// Divider line
s4.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 3.9, w: 3.0, h: 0.03, fill: { color: C.accent },
});
s4.addText("The story never changes. The teaching does.", {
  x: 0.8, y: 4.2, w: 8.4, h: 0.6, fontSize: 20, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", italic: true, margin: 0,
});

// ============================================================
// SLIDE 5 — Section Divider: Rahul's Journey
// ============================================================
let s5 = darkSlide();
s5.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 1.8, w: 3.0, h: 0.04, fill: { color: C.accent },
});
s5.addText("Rahul's Journey", {
  x: 0.8, y: 2.0, w: 8.4, h: 1.0, fontSize: 44, fontFace: "Arial Black",
  color: C.white, bold: true, align: "center", margin: 0,
});
s5.addText("Watch the same app transform across 3 levels", {
  x: 0.8, y: 3.1, w: 8.4, h: 0.5, fontSize: 18, fontFace: "Calibri",
  color: C.muted, align: "center", margin: 0,
});
s5.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 3.8, w: 3.0, h: 0.04, fill: { color: C.accent },
});

// ============================================================
// SLIDE 6 — Pre-A1 Header
// ============================================================
let s6 = darkSlide(6);
s6.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 5.625, fill: { color: "1a0a00", transparency: 70 },
});
s6.addText("WEEK 1", {
  x: 0.8, y: 1.0, w: 8.4, h: 0.6, fontSize: 18, fontFace: "Calibri",
  color: C.accent, bold: true, charSpacing: 6, margin: 0,
});
s6.addText("Pre-A1", {
  x: 0.8, y: 1.6, w: 8.4, h: 1.2, fontSize: 56, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s6.addText("Rahul can barely say 'Hello'", {
  x: 0.8, y: 2.8, w: 8.4, h: 0.5, fontSize: 20, fontFace: "Calibri",
  color: C.offWhite, italic: true, margin: 0,
});
// Badge
s6.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 3.7, w: 3.8, h: 0.45, fill: { color: C.accent }, shadow: makeShadow(0.15),
});
s6.addText("Sia speaks 90% Hindi, 10% English", {
  x: 0.8, y: 3.7, w: 3.8, h: 0.45, fontSize: 13, fontFace: "Calibri",
  color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
});

// ============================================================
// SLIDE 7 — Pre-A1: Sia Teaching
// ============================================================
let s7 = darkSlide(7);
s7.addText("Pre-A1: How Sia Teaches", {
  x: 0.8, y: 0.3, w: 5.5, h: 0.6, fontSize: 28, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// App mockup card
s7.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 3.9, fill: { color: C.bgCard }, shadow: makeShadow(0.25),
});
s7.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 0.04, fill: { color: C.teal },
});
// Sia dialogue
s7.addText([
  { text: "Sia:", options: { bold: true, color: C.teal, breakLine: false } },
  { text: ' "Rahul! \u0926\u0947\u0916\u094B, \u090F\u0915 customer \u0906\u092F\u093E \u0939\u0948 \u0924\u0941\u092E\u094D\u0939\u093E\u0930\u0940 shop \u092E\u0947\u0902! \u0909\u0938\u0915\u094B greet \u0915\u0930\u0928\u093E \u0939\u0948\u0964 \u092C\u0938 \u0907\u0924\u0928\u093E \u092C\u094B\u0932\u094B \u2014 \'Hello!\' \u092E\u0947\u0930\u0947 \u0938\u093E\u0925 \u092C\u094B\u0932\u094B \u2014 \'He-llo!\'"', options: { breakLine: true, color: C.offWhite } },
], {
  x: 1.1, y: 1.3, w: 5.0, h: 1.2, fontSize: 12, fontFace: "Calibri", margin: 0,
});
// User speaks
s7.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 2.6, w: 5.0, h: 0.4, fill: { color: "0D2818" },
});
s7.addText('\uD83C\uDF99 User speaks: "Hello"', {
  x: 1.3, y: 2.6, w: 4.6, h: 0.4, fontSize: 12, fontFace: "Calibri",
  color: C.green, valign: "middle", margin: 0,
});
// Sia response
s7.addText([
  { text: "Sia:", options: { bold: true, color: C.teal, breakLine: false } },
  { text: ' "\u092C\u0939\u0941\u0924 \u0905\u091A\u094D\u091B\u093E! \u0905\u092C \u092C\u094B\u0932\u094B \'Welcome!\' \u2014 \u0938\u0941\u0928\u094B \u092E\u0948\u0902 \u0915\u0948\u0938\u0947 \u092C\u094B\u0932\u0924\u0940 \u0939\u0942\u0901 \u2014 \'Wel-come!\' \u0905\u092C \u0924\u0941\u092E try \u0915\u0930\u094B!"', options: { color: C.offWhite } },
], {
  x: 1.1, y: 3.2, w: 5.0, h: 1.0, fontSize: 12, fontFace: "Calibri", margin: 0,
});
// Right side callouts
s7.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.1, w: 2.6, h: 3.9, fill: { color: C.bgLight },
});
s7.addText("Key Signals", {
  x: 7.0, y: 1.3, w: 2.2, h: 0.35, fontSize: 13, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s7.addText([
  { text: "90% Hindi \u2014 user feels safe", options: { bullet: true, breakLine: true } },
  { text: "One word at a time", options: { bullet: true, breakLine: true } },
  { text: "Syllable breakdown", options: { bullet: true, breakLine: true } },
  { text: "Celebrates every attempt", options: { bullet: true } },
], {
  x: 7.0, y: 1.7, w: 2.2, h: 2.9, fontSize: 11, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});

// ============================================================
// SLIDE 8 — Pre-A1: NPC Conversation
// ============================================================
let s8 = darkSlide(8);
s8.addText("Pre-A1: Customer Conversation", {
  x: 0.8, y: 0.3, w: 6.0, h: 0.6, fontSize: 26, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// Conversation card
s8.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 3.9, fill: { color: C.bgCard }, shadow: makeShadow(0.25),
});
s8.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 0.04, fill: { color: C.purple },
});
// NPC line
s8.addText([
  { text: "Customer (slowly):", options: { bold: true, color: C.purple } },
  { text: ' "Hello... I need... help."', options: { color: C.offWhite } },
], { x: 1.1, y: 1.35, w: 5.0, h: 0.4, fontSize: 13, fontFace: "Calibri", margin: 0 });
s8.addText("\u092E\u0941\u091D\u0947 \u092E\u0926\u0926 \u091A\u093E\u0939\u093F\u090F", {
  x: 1.1, y: 1.75, w: 5.0, h: 0.3, fontSize: 11, fontFace: "Calibri",
  color: C.muted, italic: true, margin: 0,
});
// Sia whisper
s8.addText([
  { text: "Sia whispers:", options: { bold: true, color: C.teal } },
  { text: " \"\u092C\u094B\u0932\u094B \u2014 'Yes! How can I help?'\"", options: { color: C.offWhite } },
], { x: 1.1, y: 2.2, w: 5.0, h: 0.4, fontSize: 13, fontFace: "Calibri", margin: 0 });
// User speaks
s8.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 2.75, w: 5.0, h: 0.4, fill: { color: "0D2818" },
});
s8.addText('\uD83C\uDF99 User: "Yes... how can I help"', {
  x: 1.3, y: 2.75, w: 4.6, h: 0.4, fontSize: 12, fontFace: "Calibri",
  color: C.green, valign: "middle", margin: 0,
});
// NPC response
s8.addText([
  { text: "Customer:", options: { bold: true, color: C.purple } },
  { text: ' "Thank you!"', options: { color: C.offWhite } },
], { x: 1.1, y: 3.35, w: 5.0, h: 0.4, fontSize: 13, fontFace: "Calibri", margin: 0 });
// Sia celebration
s8.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 3.9, w: 5.0, h: 0.5, fill: { color: "1a2a10" },
});
s8.addText([
  { text: "Sia:", options: { bold: true, color: C.teal } },
  { text: " \"\u0924\u0941\u092E\u0928\u0947 \u0905\u092A\u0928\u0940 \u092A\u0939\u0932\u0940 English conversation \u0915\u0930 \u0932\u0940!\"", options: { color: C.green } },
], { x: 1.3, y: 3.9, w: 4.6, h: 0.5, fontSize: 12, fontFace: "Calibri", valign: "middle", margin: 0 });
// Right callouts
s8.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.1, w: 2.6, h: 3.9, fill: { color: C.bgLight },
});
s8.addText("Key Signals", {
  x: 7.0, y: 1.3, w: 2.2, h: 0.35, fontSize: 13, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s8.addText([
  { text: "NPC speaks very slowly", options: { bullet: true, breakLine: true } },
  { text: "Hindi subtitles available", options: { bullet: true, breakLine: true } },
  { text: "Sia feeds exact words", options: { bullet: true, breakLine: true } },
  { text: "Only 3-4 turns total", options: { bullet: true, breakLine: true } },
  { text: "Massive celebration at end", options: { bullet: true } },
], {
  x: 7.0, y: 1.7, w: 2.2, h: 2.9, fontSize: 11, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});

// ============================================================
// SLIDE 9 — A1 Header
// ============================================================
let s9 = darkSlide(9);
s9.addText("WEEK 4", {
  x: 0.8, y: 1.0, w: 8.4, h: 0.6, fontSize: 18, fontFace: "Calibri",
  color: C.teal, bold: true, charSpacing: 6, margin: 0,
});
s9.addText("A1", {
  x: 0.8, y: 1.6, w: 8.4, h: 1.2, fontSize: 56, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s9.addText("Rahul speaks in short phrases now", {
  x: 0.8, y: 2.8, w: 8.4, h: 0.5, fontSize: 20, fontFace: "Calibri",
  color: C.offWhite, italic: true, margin: 0,
});
s9.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 3.7, w: 3.8, h: 0.45, fill: { color: C.teal }, shadow: makeShadow(0.15),
});
s9.addText("Sia speaks 50% Hindi, 50% English", {
  x: 0.8, y: 3.7, w: 3.8, h: 0.45, fontSize: 13, fontFace: "Calibri",
  color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
});

// ============================================================
// SLIDE 10 — A1: Sia Teaching
// ============================================================
let s10 = darkSlide(10);
s10.addText("A1: How Sia Teaches", {
  x: 0.8, y: 0.3, w: 5.5, h: 0.6, fontSize: 28, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// App mockup
s10.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 3.9, fill: { color: C.bgCard }, shadow: makeShadow(0.25),
});
s10.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 0.04, fill: { color: C.teal },
});
s10.addText([
  { text: "Sia:", options: { bold: true, color: C.teal, breakLine: false } },
  { text: " \"A new customer is here! You need to greet them and ask what they need. Try saying \u2014 'Hello, welcome! How can I help you?' Go ahead!\"", options: { color: C.offWhite, breakLine: true } },
], { x: 1.1, y: 1.3, w: 5.0, h: 1.0, fontSize: 12, fontFace: "Calibri", margin: 0 });
// User speaks
s10.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 2.45, w: 5.0, h: 0.4, fill: { color: "0D2818" },
});
s10.addText('\uD83C\uDF99 User speaks the full phrase', {
  x: 1.3, y: 2.45, w: 4.6, h: 0.4, fontSize: 12, fontFace: "Calibri",
  color: C.green, valign: "middle", margin: 0,
});
// Sia feedback
s10.addText([
  { text: "Sia:", options: { bold: true, color: C.teal, breakLine: false } },
  { text: " \"Good job! Pronunciation of 'welcome' was great! 'Help' \u092E\u0947\u0902 'h' sound \u092A\u0930 \u0925\u094B\u0921\u093C\u093E \u0927\u094D\u092F\u093E\u0928 \u0926\u094B \u2014 'hhhelp' \u2014 try once more!\"", options: { color: C.offWhite } },
], { x: 1.1, y: 3.1, w: 5.0, h: 1.0, fontSize: 12, fontFace: "Calibri", margin: 0 });
// Right callouts
s10.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.1, w: 2.6, h: 3.9, fill: { color: C.bgLight },
});
s10.addText("Key Signals", {
  x: 7.0, y: 1.3, w: 2.2, h: 0.35, fontSize: 13, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s10.addText([
  { text: "50-50 Hindi-English", options: { bullet: true, breakLine: true } },
  { text: "Full phrases, not words", options: { bullet: true, breakLine: true } },
  { text: "Specific pronunciation tips", options: { bullet: true, breakLine: true } },
  { text: "Gentle correction style", options: { bullet: true } },
], {
  x: 7.0, y: 1.7, w: 2.2, h: 2.9, fontSize: 11, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});

// ============================================================
// SLIDE 11 — A1: NPC Conversation
// ============================================================
let s11 = darkSlide(11);
s11.addText("A1: Customer Conversation", {
  x: 0.8, y: 0.3, w: 6.0, h: 0.6, fontSize: 26, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s11.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 3.9, fill: { color: C.bgCard }, shadow: makeShadow(0.25),
});
s11.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 0.04, fill: { color: C.purple },
});
// Conversation flow
s11.addText([
  { text: "Customer:", options: { bold: true, color: C.purple } },
  { text: " \"Hi! I'm looking for a good mixer grinder. Something under 3000 rupees?\"", options: { color: C.offWhite } },
], { x: 1.1, y: 1.3, w: 5.0, h: 0.5, fontSize: 12, fontFace: "Calibri", margin: 0 });
s11.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 1.9, w: 5.0, h: 0.4, fill: { color: "0D2818" },
});
s11.addText('\uD83C\uDF99 User: "Yes, I can help. We have... good mixer."', {
  x: 1.3, y: 1.9, w: 4.6, h: 0.4, fontSize: 12, fontFace: "Calibri",
  color: C.green, valign: "middle", margin: 0,
});
s11.addText([
  { text: "Customer:", options: { bold: true, color: C.purple } },
  { text: " \"Great! Can you show me?\"", options: { color: C.offWhite } },
], { x: 1.1, y: 2.5, w: 5.0, h: 0.4, fontSize: 12, fontFace: "Calibri", margin: 0 });
s11.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 3.0, w: 5.0, h: 0.4, fill: { color: "0D2818" },
});
s11.addText('\uD83C\uDF99 User: "Yes, come this side please."', {
  x: 1.3, y: 3.0, w: 4.6, h: 0.4, fontSize: 12, fontFace: "Calibri",
  color: C.green, valign: "middle", margin: 0,
});
// Sia after-feedback
s11.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 3.65, w: 5.0, h: 0.8, fill: { color: "0a1a2a" },
});
s11.addText([
  { text: "Sia (after):", options: { bold: true, color: C.teal } },
  { text: " \"Bahut accha Rahul! You handled 6 turns! 'Come this side please' \u2014 very natural! Next time try 'right this way' \u2014 sounds more professional.\"", options: { color: C.offWhite } },
], { x: 1.3, y: 3.7, w: 4.6, h: 0.7, fontSize: 11, fontFace: "Calibri", margin: 0 });
// Right callouts
s11.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.1, w: 2.6, h: 3.9, fill: { color: C.bgLight },
});
s11.addText("Key Signals", {
  x: 7.0, y: 1.3, w: 2.2, h: 0.35, fontSize: 13, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s11.addText([
  { text: "NPC at normal speed", options: { bullet: true, breakLine: true } },
  { text: "No subtitles", options: { bullet: true, breakLine: true } },
  { text: "User speaks full sentences", options: { bullet: true, breakLine: true } },
  { text: "6-8 turns of dialogue", options: { bullet: true, breakLine: true } },
  { text: "Sia gives tips after", options: { bullet: true } },
], {
  x: 7.0, y: 1.7, w: 2.2, h: 2.9, fontSize: 11, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});

// ============================================================
// SLIDE 12 — A2 Header
// ============================================================
let s12 = darkSlide(12);
s12.addText("WEEK 10", {
  x: 0.8, y: 1.0, w: 8.4, h: 0.6, fontSize: 18, fontFace: "Calibri",
  color: C.green, bold: true, charSpacing: 6, margin: 0,
});
s12.addText("A2", {
  x: 0.8, y: 1.6, w: 8.4, h: 1.2, fontSize: 56, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s12.addText("Rahul handles real business conversations", {
  x: 0.8, y: 2.8, w: 8.4, h: 0.5, fontSize: 20, fontFace: "Calibri",
  color: C.offWhite, italic: true, margin: 0,
});
s12.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 3.7, w: 3.4, h: 0.45, fill: { color: C.green }, shadow: makeShadow(0.15),
});
s12.addText("Sia speaks 95% English", {
  x: 0.8, y: 3.7, w: 3.4, h: 0.45, fontSize: 13, fontFace: "Calibri",
  color: C.bg, bold: true, align: "center", valign: "middle", margin: 0,
});

// ============================================================
// SLIDE 13 — A2: Sia Teaching
// ============================================================
let s13 = darkSlide(13);
s13.addText("A2: How Sia Teaches", {
  x: 0.8, y: 0.3, w: 5.5, h: 0.6, fontSize: 28, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s13.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 2.2, fill: { color: C.bgCard }, shadow: makeShadow(0.25),
});
s13.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 0.04, fill: { color: C.green },
});
s13.addText([
  { text: "Sia:", options: { bold: true, color: C.teal } },
  { text: " \"An important client just walked in. He was referred by Mr. Kumar and wants to discuss bulk orders. Make a great impression \u2014 you've got this! Go ahead!\"", options: { color: C.offWhite } },
], { x: 1.1, y: 1.3, w: 5.0, h: 1.0, fontSize: 13, fontFace: "Calibri", margin: 0 });
s13.addText("No word-by-word teaching. No phrases given.\nJust the situation.", {
  x: 1.1, y: 2.3, w: 5.0, h: 0.7, fontSize: 12, fontFace: "Calibri",
  color: C.muted, italic: true, margin: 0,
});
// Right callouts
s13.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.1, w: 2.6, h: 2.2, fill: { color: C.bgLight },
});
s13.addText("Key Signals", {
  x: 7.0, y: 1.3, w: 2.2, h: 0.35, fontSize: 13, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s13.addText([
  { text: "Almost no Hindi", options: { bullet: true, breakLine: true } },
  { text: "No teaching \u2014 just context", options: { bullet: true, breakLine: true } },
  { text: "Sia trusts Rahul", options: { bullet: true, breakLine: true } },
  { text: "Coach mode, not teacher", options: { bullet: true } },
], {
  x: 7.0, y: 1.7, w: 2.2, h: 1.3, fontSize: 11, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 6,
});
// Big quote at bottom
s13.addText("From hand-holding to coaching \u2014 in 10 weeks", {
  x: 0.8, y: 4.2, w: 8.4, h: 0.5, fontSize: 18, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", italic: true, margin: 0,
});

// ============================================================
// SLIDE 14 — A2: NPC Conversation
// ============================================================
let s14 = darkSlide(14);
s14.addText("A2: Client Conversation", {
  x: 0.8, y: 0.3, w: 6.0, h: 0.6, fontSize: 26, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s14.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 3.9, fill: { color: C.bgCard }, shadow: makeShadow(0.25),
});
s14.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.1, w: 5.6, h: 0.04, fill: { color: C.purple },
});
s14.addText([
  { text: "Client:", options: { bold: true, color: C.purple } },
  { text: " \"Hello! Mr. Kumar recommended your shop. I run a chain of kitchen stores and I'm looking for a reliable supplier. Bulk orders, 50-100 units per month. Can you walk me through what you have?\"", options: { color: C.offWhite } },
], { x: 1.1, y: 1.3, w: 5.0, h: 1.0, fontSize: 12, fontFace: "Calibri", margin: 0 });
s14.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 2.4, w: 5.0, h: 0.9, fill: { color: "0D2818" },
});
s14.addText('\uD83C\uDF99 User: "Thank you for coming! Yes, we have several options. For mixer grinders, our best seller is the PowerMax 3000. For bulk orders, I can offer you a special price. Would you like to see our catalogue?"', {
  x: 1.3, y: 2.4, w: 4.6, h: 0.9, fontSize: 11, fontFace: "Calibri",
  color: C.green, margin: 0,
});
// Sia strategic feedback
s14.addShape(pres.shapes.RECTANGLE, {
  x: 1.1, y: 3.55, w: 5.0, h: 0.7, fill: { color: "0a1a2a" },
});
s14.addText([
  { text: "Sia:", options: { bold: true, color: C.teal } },
  { text: " \"Excellent! You used 'Would you like to' \u2014 very professional. Try 'competitive pricing' instead of 'special price' for business contexts.\"", options: { color: C.offWhite } },
], { x: 1.3, y: 3.6, w: 4.6, h: 0.6, fontSize: 11, fontFace: "Calibri", margin: 0 });
// Right callouts
s14.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.1, w: 2.6, h: 3.9, fill: { color: C.bgLight },
});
s14.addText("Key Signals", {
  x: 7.0, y: 1.3, w: 2.2, h: 0.35, fontSize: 13, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s14.addText([
  { text: "NPC fast, business English", options: { bullet: true, breakLine: true } },
  { text: "Unexpected details", options: { bullet: true, breakLine: true } },
  { text: "10-12 natural turns", options: { bullet: true, breakLine: true } },
  { text: "User constructs own words", options: { bullet: true, breakLine: true } },
  { text: "Strategic language coaching", options: { bullet: true } },
], {
  x: 7.0, y: 1.7, w: 2.2, h: 2.9, fontSize: 11, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});

// ============================================================
// SLIDE 15 — The Transformation
// ============================================================
let s15 = darkSlide(15);
s15.addText("Same Rahul. Same App. Same World.", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 26, fontFace: "Arial Black",
  color: C.white, bold: true, align: "center", margin: 0,
});
// Three columns
const colW = 2.7, colGap = 0.3, startX = 0.65;
// Pre-A1 column
s15.addShape(pres.shapes.RECTANGLE, {
  x: startX, y: 1.2, w: colW, h: 3.2, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s15.addShape(pres.shapes.RECTANGLE, {
  x: startX, y: 1.2, w: colW, h: 0.5, fill: { color: C.accent },
});
s15.addText("PRE-A1 \u2022 Week 1", {
  x: startX, y: 1.2, w: colW, h: 0.5, fontSize: 13, fontFace: "Calibri",
  color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
});
s15.addText('"He-llo!"', {
  x: startX + 0.2, y: 1.9, w: colW - 0.4, h: 0.4, fontSize: 18, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", margin: 0,
});
s15.addText([
  { text: "90% Hindi", options: { bullet: true, breakLine: true } },
  { text: "Word by word", options: { bullet: true, breakLine: true } },
  { text: "3 turns with NPC", options: { bullet: true } },
], {
  x: startX + 0.3, y: 2.5, w: colW - 0.6, h: 1.5, fontSize: 12, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 6,
});
// A1 column
const col2X = startX + colW + colGap;
s15.addShape(pres.shapes.RECTANGLE, {
  x: col2X, y: 1.2, w: colW, h: 3.2, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s15.addShape(pres.shapes.RECTANGLE, {
  x: col2X, y: 1.2, w: colW, h: 0.5, fill: { color: C.teal },
});
s15.addText("A1 \u2022 Week 4", {
  x: col2X, y: 1.2, w: colW, h: 0.5, fontSize: 13, fontFace: "Calibri",
  color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
});
s15.addText('"Hello, welcome!\nHow can I help you?"', {
  x: col2X + 0.2, y: 1.85, w: colW - 0.4, h: 0.55, fontSize: 15, fontFace: "Calibri",
  color: C.teal, bold: true, align: "center", margin: 0,
});
s15.addText([
  { text: "50% Hindi", options: { bullet: true, breakLine: true } },
  { text: "Full phrases", options: { bullet: true, breakLine: true } },
  { text: "6-8 turns with NPC", options: { bullet: true } },
], {
  x: col2X + 0.3, y: 2.5, w: colW - 0.6, h: 1.5, fontSize: 12, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 6,
});
// A2 column
const col3X = col2X + colW + colGap;
s15.addShape(pres.shapes.RECTANGLE, {
  x: col3X, y: 1.2, w: colW, h: 3.2, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s15.addShape(pres.shapes.RECTANGLE, {
  x: col3X, y: 1.2, w: colW, h: 0.5, fill: { color: C.green },
});
s15.addText("A2 \u2022 Week 10", {
  x: col3X, y: 1.2, w: colW, h: 0.5, fontSize: 13, fontFace: "Calibri",
  color: C.bg, bold: true, align: "center", valign: "middle", margin: 0,
});
s15.addText('"Would you like to\nsee our catalogue?"', {
  x: col3X + 0.2, y: 1.85, w: colW - 0.4, h: 0.55, fontSize: 15, fontFace: "Calibri",
  color: C.green, bold: true, align: "center", margin: 0,
});
s15.addText([
  { text: "95% English", options: { bullet: true, breakLine: true } },
  { text: "Free conversation", options: { bullet: true, breakLine: true } },
  { text: "10-12 turns with NPC", options: { bullet: true } },
], {
  x: col3X + 0.3, y: 2.5, w: colW - 0.6, h: 1.5, fontSize: 12, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 6,
});
// Bottom quote
s15.addText("He didn't notice the Hindi disappearing. He just noticed he could speak English.", {
  x: 0.8, y: 4.65, w: 8.4, h: 0.5, fontSize: 16, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", italic: true, margin: 0,
});

// ============================================================
// SLIDE 16 — How It Works
// ============================================================
let s16 = darkSlide(16);
s16.addText("How The Adaptive System Works", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// Flow boxes
const flowSteps = [
  { label: "User Speaks in Activity", color: C.teal, y: 1.15 },
  { label: "AI Scores: pronunciation, fluency,\ntask completion, response time", color: C.purple, y: 1.85 },
  { label: "Proficiency Profile Updates\n(rolling window of last 10 activities)", color: C.tealDark, y: 2.55 },
  { label: "Level Engine: Move up? Stay? More support?", color: C.accent, y: 3.25 },
  { label: "Next activity adjusts: language mix,\nteaching style, NPC behavior", color: C.green, y: 3.95 },
];
flowSteps.forEach((step, i) => {
  // Box
  s16.addShape(pres.shapes.RECTANGLE, {
    x: 1.5, y: step.y, w: 7.0, h: 0.55, fill: { color: C.bgCard },
    shadow: { type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.2 },
  });
  // Left accent bar
  s16.addShape(pres.shapes.RECTANGLE, {
    x: 1.5, y: step.y, w: 0.06, h: 0.55, fill: { color: step.color },
  });
  s16.addText(step.label, {
    x: 1.8, y: step.y, w: 6.5, h: 0.55, fontSize: 12, fontFace: "Calibri",
    color: C.offWhite, valign: "middle", margin: 0,
  });
  // Arrow between boxes
  if (i < flowSteps.length - 1) {
    s16.addText("\u25BC", {
      x: 4.7, y: step.y + 0.5, w: 0.6, h: 0.35, fontSize: 14,
      color: C.muted, align: "center", valign: "middle", fontFace: "Calibri", margin: 0,
    });
  }
});
s16.addText("Same story continues \u2014 only the DELIVERY changes", {
  x: 0.8, y: 4.8, w: 8.4, h: 0.4, fontSize: 15, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", margin: 0,
});

// ============================================================
// SLIDE 17 — What Adapts vs What Stays
// ============================================================
let s17 = darkSlide(17);
s17.addText("What Changes vs. What Stays", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
// Left card — Adapts
s17.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.15, w: 4.0, h: 3.8, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s17.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 1.15, w: 4.0, h: 0.5, fill: { color: C.accent },
});
s17.addText("ADAPTS AUTOMATICALLY", {
  x: 0.8, y: 1.15, w: 4.0, h: 0.5, fontSize: 13, fontFace: "Calibri",
  color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
});
s17.addText([
  { text: "Hindi-English language mix", options: { bullet: true, breakLine: true } },
  { text: "Sia's teaching style", options: { bullet: true, breakLine: true } },
  { text: "Dialogue complexity", options: { bullet: true, breakLine: true } },
  { text: "NPC behavior & speed", options: { bullet: true, breakLine: true } },
  { text: "Pronunciation tolerance", options: { bullet: true, breakLine: true } },
  { text: "Encouragement style", options: { bullet: true } },
], {
  x: 1.1, y: 1.85, w: 3.4, h: 2.8, fontSize: 13, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});
// Right card — Never Changes
s17.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.15, w: 4.0, h: 3.8, fill: { color: C.bgCard }, shadow: makeShadow(0.2),
});
s17.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.15, w: 4.0, h: 0.5, fill: { color: C.teal },
});
s17.addText("NEVER CHANGES", {
  x: 5.2, y: 1.15, w: 4.0, h: 0.5, fontSize: 13, fontFace: "Calibri",
  color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
});
s17.addText([
  { text: "The story and narrative arc", options: { bullet: true, breakLine: true } },
  { text: "Chapters, quests, activities", options: { bullet: true, breakLine: true } },
  { text: "Characters and relationships", options: { bullet: true, breakLine: true } },
  { text: "Learning tasks and objectives", options: { bullet: true, breakLine: true } },
  { text: "The emotional journey", options: { bullet: true } },
], {
  x: 5.5, y: 1.85, w: 3.4, h: 2.8, fontSize: 13, fontFace: "Calibri",
  color: C.offWhite, paraSpaceAfter: 8,
});

// ============================================================
// SLIDE 18 — 12 Sub-Levels
// ============================================================
let s18 = darkSlide(18);
s18.addText("12 Invisible Sub-Levels", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s18.addText("Users never see level changes \u2014 they feel a smooth gradient", {
  x: 0.8, y: 0.85, w: 8.4, h: 0.35, fontSize: 14, fontFace: "Calibri",
  color: C.muted, margin: 0,
});
// Gradient bar made of 12 segments
const levels = [
  { label: "Pre-A1.1", pct: "90%", color: C.accent },
  { label: "Pre-A1.2", pct: "85%", color: "E86530" },
  { label: "Pre-A1.3", pct: "80%", color: "D06030" },
  { label: "Pre-A1.4", pct: "70%", color: "B05A30" },
  { label: "A1.1", pct: "60%", color: "2090B0" },
  { label: "A1.2", pct: "50%", color: "00A0C0" },
  { label: "A1.3", pct: "40%", color: "00B0D0" },
  { label: "A1.4", pct: "30%", color: "00B4D8" },
  { label: "A2.1", pct: "20%", color: "10C090" },
  { label: "A2.2", pct: "15%", color: "08D0A0" },
  { label: "A2.3", pct: "10%", color: "06D6A0" },
  { label: "A2.4", pct: "5%", color: "04E8B0" },
];
const segW = 0.7, segStart = 0.6;
levels.forEach((lv, i) => {
  const x = segStart + i * (segW + 0.05);
  s18.addShape(pres.shapes.RECTANGLE, {
    x, y: 1.5, w: segW, h: 0.6, fill: { color: lv.color },
  });
  s18.addText(lv.label, {
    x, y: 1.5, w: segW, h: 0.35, fontSize: 8, fontFace: "Calibri",
    color: C.white, bold: true, align: "center", valign: "middle", margin: 0,
  });
  s18.addText(lv.pct + " Hi", {
    x, y: 1.85, w: segW, h: 0.25, fontSize: 7, fontFace: "Calibri",
    color: C.white, align: "center", valign: "middle", margin: 0,
  });
});
// Labels
s18.addText("90% Hindi", {
  x: 0.6, y: 2.3, w: 1.5, h: 0.3, fontSize: 11, fontFace: "Calibri",
  color: C.accent, bold: true, margin: 0,
});
s18.addText("95% English", {
  x: 7.8, y: 2.3, w: 1.5, h: 0.3, fontSize: 11, fontFace: "Calibri",
  color: C.green, bold: true, align: "right", margin: 0,
});
// Arrow
s18.addShape(pres.shapes.LINE, {
  x: 0.6, y: 2.8, w: 8.8, h: 0, line: { color: C.muted, width: 1.5, dashType: "dash" },
});
// Explanations
s18.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 3.3, w: 4.0, h: 1.0, fill: { color: C.bgCard },
});
s18.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 3.3, w: 0.06, h: 1.0, fill: { color: C.green },
});
s18.addText([
  { text: "Level Up", options: { bold: true, color: C.green, breakLine: true } },
  { text: "Consistently scoring well across 10 activities \u2192 Sia gradually uses more English", options: { color: C.offWhite } },
], { x: 1.1, y: 3.4, w: 3.4, h: 0.8, fontSize: 11, fontFace: "Calibri", margin: 0 });

s18.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 3.3, w: 4.0, h: 1.0, fill: { color: C.bgCard },
});
s18.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 3.3, w: 0.06, h: 1.0, fill: { color: C.yellow },
});
s18.addText([
  { text: "Struggling", options: { bold: true, color: C.yellow, breakLine: true } },
  { text: "Sia naturally shifts back to more Hindi \u2014 user never feels 'demoted'", options: { color: C.offWhite } },
], { x: 5.5, y: 3.4, w: 3.4, h: 0.8, fontSize: 11, fontFace: "Calibri", margin: 0 });

s18.addText("The transition is invisible. The growth is unmistakable.", {
  x: 0.8, y: 4.65, w: 8.4, h: 0.4, fontSize: 15, fontFace: "Calibri",
  color: C.accent, italic: true, bold: true, align: "center", margin: 0,
});

// ============================================================
// SLIDE 19 — Sia's Memory (Mem0)
// ============================================================
let s19 = darkSlide(19);
s19.addText("Sia Remembers Everything", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
s19.addText("Powered by Mem0 \u2014 AI Memory Layer", {
  x: 0.8, y: 0.85, w: 8.4, h: 0.35, fontSize: 14, fontFace: "Calibri",
  color: C.teal, margin: 0,
});
// Memory cards
const memories = [
  { text: "Rahul struggles with 'th' sounds \u2014 pronunciation score 42%. Responded well to syllable breakdown method.", color: C.accent, y: 1.5 },
  { text: "Rahul learns best through read-alongs, gets frustrated after 4th retry. Prefers encouragement in Hindi when stuck.", color: C.teal, y: 2.45 },
  { text: "Rahul's confidence is growing \u2014 started using new vocabulary words on his own in last 3 activities.", color: C.green, y: 3.4 },
];
memories.forEach(mem => {
  s19.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: mem.y, w: 8.4, h: 0.7, fill: { color: C.bgCard },
    shadow: { type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.15 },
  });
  s19.addShape(pres.shapes.RECTANGLE, {
    x: 0.8, y: mem.y, w: 0.06, h: 0.7, fill: { color: mem.color },
  });
  s19.addText(mem.text, {
    x: 1.15, y: mem.y, w: 7.8, h: 0.7, fontSize: 13, fontFace: "Calibri",
    color: C.offWhite, valign: "middle", margin: 0,
  });
});
s19.addText("Every time Rahul opens SpeakX, Sia knows exactly where he left off,\nwhat works for him, and what to focus on.", {
  x: 0.8, y: 4.4, w: 8.4, h: 0.6, fontSize: 14, fontFace: "Calibri",
  color: C.muted, align: "center", margin: 0,
});

// ============================================================
// SLIDE 20 — Tech Architecture
// ============================================================
let s20 = darkSlide(20);
s20.addText("Under The Hood", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
const techSteps = [
  { label: "Speech API (Azure / ELSA)", desc: "Scores pronunciation & fluency", color: C.teal },
  { label: "Bayesian Knowledge Tracing", desc: "Tracks mastery per skill", color: C.purple },
  { label: "Spaced Repetition (FSRS)", desc: "Schedules reviews across quests", color: C.tealDark },
  { label: "Mem0", desc: "Sia's persistent memory per user", color: C.accent },
  { label: "Neo4j", desc: "Skill prerequisite graph", color: C.yellow },
  { label: "Level Engine", desc: "12 sub-level parameter table", color: C.green },
  { label: "LLM (Sia & NPC)", desc: "Generates adaptive dialogue in real-time", color: C.red },
];
techSteps.forEach((step, i) => {
  const y = 1.1 + i * 0.58;
  s20.addShape(pres.shapes.RECTANGLE, {
    x: 1.5, y, w: 7.0, h: 0.45, fill: { color: C.bgCard },
  });
  s20.addShape(pres.shapes.RECTANGLE, {
    x: 1.5, y, w: 0.06, h: 0.45, fill: { color: step.color },
  });
  s20.addText(step.label, {
    x: 1.8, y, w: 3.0, h: 0.45, fontSize: 12, fontFace: "Calibri",
    color: step.color, bold: true, valign: "middle", margin: 0,
  });
  s20.addText(step.desc, {
    x: 4.8, y, w: 3.5, h: 0.45, fontSize: 11, fontFace: "Calibri",
    color: C.muted, valign: "middle", margin: 0,
  });
  if (i < techSteps.length - 1) {
    s20.addText("\u25BC", {
      x: 4.7, y: y + 0.38, w: 0.6, h: 0.22, fontSize: 10,
      color: C.muted, align: "center", fontFace: "Calibri", margin: 0,
    });
  }
});
s20.addText("One blueprint  \u2192  AI adapts delivery  \u2192  Infinite personalization", {
  x: 0.8, y: 4.85, w: 7.8, h: 0.35, fontSize: 12, fontFace: "Calibri",
  color: C.accent, bold: true, align: "center", margin: 0,
});

// ============================================================
// SLIDE 21 — Why This Matters
// ============================================================
let s21 = darkSlide(21);
s21.addText("Why Adaptive Matters", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.6, fontSize: 30, fontFace: "Arial Black",
  color: C.white, bold: true, margin: 0,
});
const stats = [
  { big: "70%", sub: "of language app users quit in week 1", detail: "Because the app doesn't meet them where they are", color: C.red, x: 0.5 },
  { big: "0%", sub: "users feel stuck or bored", detail: "The app is never too hard or too easy", color: C.teal, x: 3.55 },
  { big: "1\u00D7", sub: "content, infinite versions", detail: "One blueprint. AI does the rest. Scales to millions.", color: C.green, x: 6.6 },
];
stats.forEach(st => {
  s21.addShape(pres.shapes.RECTANGLE, {
    x: st.x, y: 1.2, w: 2.9, h: 3.4, fill: { color: C.bgCard },
    shadow: { type: "outer", blur: 4, offset: 2, angle: 135, color: "000000", opacity: 0.15 },
  });
  s21.addText(st.big, {
    x: st.x, y: 1.4, w: 2.9, h: 1.0, fontSize: 48, fontFace: "Arial Black",
    color: st.color, bold: true, align: "center", valign: "middle", margin: 0,
  });
  s21.addText(st.sub, {
    x: st.x + 0.2, y: 2.5, w: 2.5, h: 0.6, fontSize: 14, fontFace: "Calibri",
    color: C.white, bold: true, align: "center", margin: 0,
  });
  s21.addShape(pres.shapes.RECTANGLE, {
    x: st.x + 0.8, y: 3.2, w: 1.3, h: 0.03, fill: { color: st.color },
  });
  s21.addText(st.detail, {
    x: st.x + 0.2, y: 3.4, w: 2.5, h: 0.8, fontSize: 11, fontFace: "Calibri",
    color: C.muted, align: "center", margin: 0,
  });
});

// ============================================================
// SLIDE 22 — The Close (Rahul's Story)
// ============================================================
let s22 = darkSlide();
s22.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 0.3, w: 3.0, h: 0.04, fill: { color: C.accent },
});
s22.addText("Rahul's Story", {
  x: 0.8, y: 0.45, w: 8.4, h: 0.55, fontSize: 28, fontFace: "Arial Black",
  color: C.white, bold: true, align: "center", margin: 0,
});
s22.addText([
  { text: "10 weeks ago, Rahul was scared to say 'Hello' in English.", options: { breakLine: true, color: C.offWhite } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Sia started in Hindi. One word at a time.", options: { breakLine: true, color: C.offWhite } },
  { text: "Celebrating every attempt.", options: { breakLine: true, color: C.offWhite } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Slowly \u2014 so slowly he didn't even notice \u2014", options: { breakLine: true, color: C.muted, italic: true } },
  { text: "the Hindi faded. The English grew.", options: { breakLine: true, color: C.muted, italic: true } },
  { text: "The conversations got real.", options: { breakLine: true, color: C.muted, italic: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Today, Rahul handled his first supplier call.", options: { breakLine: true, color: C.white, bold: true } },
  { text: "In English. On his own.", options: { breakLine: true, color: C.accent, bold: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "He didn't learn English from a textbook.", options: { breakLine: true, color: C.offWhite } },
  { text: "He lived a story.", options: { breakLine: true, color: C.teal, bold: true } },
  { text: "And the story met him exactly where he was.", options: { color: C.teal, bold: true } },
], {
  x: 1.5, y: 1.2, w: 7.0, h: 4.0, fontSize: 15, fontFace: "Calibri",
  align: "center", paraSpaceAfter: 2, margin: 0,
});

// ============================================================
// SLIDE 23 — Final
// ============================================================
let s23 = darkSlide();
s23.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.accent } });
s23.addText("SpeakX", {
  x: 0.8, y: 1.5, w: 8.4, h: 1.0, fontSize: 56, fontFace: "Arial Black",
  color: C.accent, bold: true, align: "center", margin: 0,
});
s23.addText("Every learner's level. One powerful story.", {
  x: 0.8, y: 2.6, w: 8.4, h: 0.6, fontSize: 22, fontFace: "Calibri",
  color: C.white, align: "center", margin: 0,
});
s23.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 3.4, w: 3.0, h: 0.04, fill: { color: C.teal },
});
s23.addText("Adaptive Learning System \u2014 2026", {
  x: 0.8, y: 3.7, w: 8.4, h: 0.4, fontSize: 14, fontFace: "Calibri",
  color: C.muted, align: "center", margin: 0,
});
s23.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.565, w: 10, h: 0.06, fill: { color: C.accent } });

// ============================================================
// EXPORT
// ============================================================
pres.writeFile({ fileName: "/Users/supriya/Documents/New project/SpeakX-Adaptive-Learning.pptx" })
  .then(() => console.log("Presentation saved: SpeakX-Adaptive-Learning.pptx"))
  .catch(err => console.error("Error:", err));
