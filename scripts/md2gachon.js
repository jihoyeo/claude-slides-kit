#!/usr/bin/env node
/**
 * md2gachon.js — Markdown → 가천대학교 강의 PPT 변환기
 * 
 * Usage: node md2gachon.js input.md [output.pptx]
 * 
 * Reads a markdown file following SLIDE_CONVENTION.md and generates
 * a styled PPTX using the Gachon University lecture template.
 */

const fs = require("fs");
const pptxgen = require("pptxgenjs");

// ============================================================
// DESIGN TOKENS
// ============================================================
const C = {
  primary: "003B6F", secondary: "0068B7", accent: "00A0E9",
  lightBg: "F0F5FA", white: "FFFFFF", offWhite: "F7F9FC",
  text: "1A1A2E", subtext: "5A6577", lightGray: "E2E8F0", midGray: "94A3B8",
};
const FONT = { title: "맑은 고딕", eng: "Calibri" };
const B = { indent: 10 }; // bullet style

// ============================================================
// MARKDOWN PARSER
// ============================================================
function parseMd(mdText) {
  const lines = mdText.split("\n");
  
  // Parse YAML front matter
  const meta = {};
  let i = 0;
  if (lines[0].trim() === "---") {
    i = 1;
    while (i < lines.length && lines[i].trim() !== "---") {
      const m = lines[i].match(/^(\w+):\s*(.+)/);
      if (m) meta[m[1]] = m[2].trim();
      i++;
    }
    i++; // skip closing ---
  }

  const chapters = [];
  let currentChapter = null;
  let currentSlide = null;

  for (; i < lines.length; i++) {
    const line = lines[i];

    // ## Chapter heading
    const chMatch = line.match(/^##\s+(\d+)\s+(.+)/);
    if (chMatch) {
      const num = chMatch[1].padStart(2, "0");
      let title = chMatch[2].trim();
      let eng = "";
      if (title.includes("|")) {
        [title, eng] = title.split("|").map(s => s.trim());
      }
      currentChapter = { num, title, eng, slides: [] };
      chapters.push(currentChapter);
      currentSlide = null;
      continue;
    }

    // ### Slide heading
    const slMatch = line.match(/^###\s+(.+)/);
    if (slMatch) {
      const raw = slMatch[1].trim();
      let type = "text";
      let slideTitle = raw;

      // Detect slide type from tag
      const tagMatch = raw.match(/^\[(\w+(?:-\w+)?)\]\s*(.*)/);
      if (tagMatch) {
        type = tagMatch[1]; // image, compare, stats, table, fullscreen, fullscreen-caption, quote
        slideTitle = tagMatch[2];
      }

      currentSlide = { type, title: slideTitle, bullets: [], leftBullets: [], rightBullets: [], rows: [], quote: "", source: "" };
      if (currentChapter) {
        currentChapter.slides.push(currentSlide);
      }
      continue;
    }

    if (!currentSlide) continue;

    // #### Sub-heading for compare cards
    const h4Match = line.match(/^####\s+(.+)/);
    if (h4Match && currentSlide.type === "compare") {
      const label = h4Match[1].trim();
      if (!currentSlide.leftLabel) {
        currentSlide.leftLabel = label.replace(/^개념\s*[AB]:\s*/, "").replace(/^[^:]+:\s*/, "") || label;
        currentSlide._side = "left";
      } else {
        currentSlide.rightLabel = label.replace(/^개념\s*[AB]:\s*/, "").replace(/^[^:]+:\s*/, "") || label;
        currentSlide._side = "right";
      }
      continue;
    }

    // > blockquote (source for quote/fullscreen-caption)
    const bqMatch = line.match(/^>\s*(.*)/);
    if (bqMatch) {
      currentSlide.source = bqMatch[1].trim();
      continue;
    }

    // Table rows
    if (currentSlide.type === "table" && line.includes("|")) {
      const cells = line.split("|").map(c => c.trim()).filter(c => c);
      if (cells.some(c => /^-+$/.test(c))) continue; // separator
      currentSlide.rows.push(cells);
      continue;
    }

    // Stats items
    if (currentSlide.type === "stats" && line.match(/^-\s+.+\|/)) {
      const parts = line.replace(/^-\s+/, "").split("|").map(s => s.trim());
      currentSlide.bullets.push({ num: parts[0], label: parts[1] || "", desc: parts[2] || "" });
      continue;
    }

    // Bullet items
    const b1Match = line.match(/^-\s+(.+)/);
    if (b1Match) {
      const text = b1Match[1].trim();
      const target = (currentSlide.type === "compare" && currentSlide._side === "right") ? currentSlide.rightBullets : (currentSlide.type === "compare" ? currentSlide.leftBullets : currentSlide.bullets);
      target.push({ level: 0, text });
      continue;
    }
    const b2Match = line.match(/^\s{2,}-\s+(.+)/);
    if (b2Match) {
      const text = b2Match[1].trim();
      const target = (currentSlide.type === "compare" && currentSlide._side === "right") ? currentSlide.rightBullets : (currentSlide.type === "compare" ? currentSlide.leftBullets : currentSlide.bullets);
      target.push({ level: 1, text });
      continue;
    }
  }

  return { meta, chapters };
}

// ============================================================
// PPTX GENERATOR
// ============================================================
function generatePptx(parsed, outputPath) {
  const { meta, chapters } = parsed;
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = meta.instructor || "Gachon University";
  pres.title = meta.title || "Lecture";

  const makeShadow = () => ({ type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.10 });
  let pageNum = 1;

  // --- Helpers ---
  function addChapterNav(slide, chIdx) {
    const ch = chapters[chIdx];
    slide.addText([
      { text: ch.num + " ", options: { fontSize: 9, color: C.accent, fontFace: FONT.eng, bold: true } },
      { text: ch.title, options: { fontSize: 9, color: C.midGray, fontFace: FONT.title } },
    ], { x: 5.5, y: 0.32, w: 4.1, h: 0.4, margin: 0, valign: "middle", align: "right" });
  }

  function addHeader(slide, titleText) {
    slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.primary } });
    slide.addText(titleText, { x: 0.6, y: 0.3, w: 5.8, h: 0.6, fontFace: FONT.title, fontSize: 26, color: C.primary, bold: true, margin: 0 });
    slide.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.95, w: 1.8, h: 0.035, fill: { color: C.accent } });
  }

  function addFooter(slide) {
    slide.addText("GACHON UNIVERSITY", { x: 0.6, y: 5.2, w: 3, h: 0.3, fontFace: FONT.eng, fontSize: 8, color: C.midGray, margin: 0 });
    slide.addText(String(pageNum), { x: 8.5, y: 5.2, w: 1, h: 0.3, fontFace: FONT.eng, fontSize: 8, color: C.midGray, align: "right", margin: 0 });
  }

  function parseBoldText(text) {
    // Returns true if text has **bold** markers
    return /\*\*(.+?)\*\*/.test(text);
  }
  function cleanBold(text) {
    return text.replace(/\*\*(.+?)\*\*/g, "$1");
  }
  function hasBold(text) {
    return /\*\*/.test(text);
  }

  function makeBulletArray(bullets, { fontSize0 = 14, fontSize1 = 12 } = {}) {
    const arr = [];
    bullets.forEach((b, idx) => {
      const isLast = idx === bullets.length - 1;
      const text = cleanBold(b.text);
      const bold = hasBold(b.text) || b.level === 0;
      if (b.level === 0) {
        arr.push({ text, options: { bullet: B, fontSize: fontSize0, color: bold ? C.text : C.subtext, fontFace: FONT.title, breakLine: !isLast, bold: hasBold(b.text), paraSpaceAfter: 4 } });
      } else {
        arr.push({ text, options: { bullet: B, indentLevel: 1, fontSize: fontSize1, color: C.subtext, fontFace: FONT.title, breakLine: !isLast, paraSpaceAfter: 2 } });
      }
    });
    return arr;
  }

  // ============================================================
  // SLIDE 1: Title
  // ============================================================
  const s1 = pres.addSlide();
  s1.background = { color: C.primary };
  s1.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.accent } });
  s1.addText("GACHON UNIVERSITY", { x: 0.7, y: 0.4, w: 5, h: 0.4, fontFace: FONT.eng, fontSize: 11, color: C.accent, charSpacing: 4, margin: 0 });
  s1.addText(meta.title || "강의 제목", { x: 0.7, y: 1.6, w: 8.6, h: 1.2, fontFace: FONT.title, fontSize: 38, color: C.white, bold: true, margin: 0, valign: "bottom" });
  s1.addText(meta.subtitle || "", { x: 0.7, y: 2.9, w: 8.6, h: 0.6, fontFace: FONT.eng, fontSize: 20, color: C.accent, margin: 0 });
  s1.addShape(pres.shapes.RECTANGLE, { x: 0.7, y: 3.8, w: 2.5, h: 0.04, fill: { color: C.accent } });
  s1.addText([
    { text: meta.instructor || "교수명 | 학과명", options: { fontSize: 14, color: "B0C4DE", fontFace: FONT.title, breakLine: true } },
    { text: meta.semester || "", options: { fontSize: 12, color: "7A8FA6", fontFace: FONT.title } }
  ], { x: 0.7, y: 4.1, w: 8, h: 0.9, margin: 0 });
  s1.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.35, w: 10, h: 0.28, fill: { color: C.secondary } });
  pageNum++;

  // ============================================================
  // SLIDE 2: Agenda
  // ============================================================
  const s2 = pres.addSlide();
  s2.background = { color: C.white };
  s2.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.2, h: 5.625, fill: { color: C.primary } });
  s2.addText("목차", { x: 0.4, y: 1.5, w: 2.4, h: 0.7, fontFace: FONT.title, fontSize: 32, color: C.white, bold: true, margin: 0 });
  s2.addText("CONTENTS", { x: 0.4, y: 2.2, w: 2.4, h: 0.5, fontFace: FONT.eng, fontSize: 13, color: C.accent, charSpacing: 3, margin: 0 });

  chapters.forEach((ch, idx) => {
    const yPos = 0.8 + idx * 1.1;
    s2.addShape(pres.shapes.OVAL, { x: 3.8, y: yPos + 0.05, w: 0.55, h: 0.55, fill: { color: idx === 0 ? C.secondary : C.lightBg } });
    s2.addText(ch.num, { x: 3.8, y: yPos + 0.05, w: 0.55, h: 0.55, fontFace: FONT.eng, fontSize: 14, color: idx === 0 ? C.white : C.secondary, bold: true, align: "center", valign: "middle", margin: 0 });
    s2.addText([
      { text: ch.title, options: { fontSize: 18, color: C.text, bold: true, fontFace: FONT.title, breakLine: true } },
      { text: ch.eng, options: { fontSize: 12, color: C.subtext, fontFace: FONT.eng } }
    ], { x: 4.6, y: yPos, w: 4.8, h: 0.65, margin: 0 });
    if (idx < chapters.length - 1) {
      s2.addShape(pres.shapes.RECTANGLE, { x: 4.6, y: yPos + 0.8, w: 4.5, h: 0.01, fill: { color: C.lightGray } });
    }
  });
  pageNum++;

  // ============================================================
  // CHAPTER SLIDES
  // ============================================================
  chapters.forEach((ch, chIdx) => {
    // Section Divider
    const sd = pres.addSlide();
    sd.background = { color: C.primary };
    sd.addText(ch.num, { x: 0.7, y: 0.8, w: 3, h: 1.5, fontFace: FONT.eng, fontSize: 72, color: C.accent, bold: true, margin: 0, transparency: 30 });
    sd.addText(ch.title, { x: 0.7, y: 2.2, w: 8.6, h: 1.0, fontFace: FONT.title, fontSize: 36, color: C.white, bold: true, margin: 0 });
    sd.addText(ch.eng, { x: 0.7, y: 3.3, w: 8.6, h: 0.5, fontFace: FONT.eng, fontSize: 16, color: C.accent, margin: 0 });
    sd.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.1, w: 10, h: 0.525, fill: { color: C.secondary, transparency: 40 } });
    pageNum++;

    // Content slides
    ch.slides.forEach(sl => {
      const s = pres.addSlide();

      switch (sl.type) {

        case "text": {
          s.background = { color: C.offWhite };
          addHeader(s, sl.title);
          addChapterNav(s, chIdx);
          s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 8.8, h: 3.7, fill: { color: C.white }, shadow: makeShadow() });
          const textArr = makeBulletArray(sl.bullets);
          s.addText(textArr, { x: 1.0, y: 1.6, w: 8.0, h: 3.1, margin: 0, valign: "top" });
          addFooter(s);
          break;
        }

        case "image": {
          s.background = { color: C.offWhite };
          addHeader(s, sl.title);
          addChapterNav(s, chIdx);
          s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 4.4, h: 3.3, fill: { color: C.lightGray }, shadow: makeShadow() });
          s.addText("이미지 / 차트 / 다이어그램\n(4:3)", { x: 0.6, y: 1.3, w: 4.4, h: 3.3, fontFace: FONT.title, fontSize: 14, color: C.midGray, align: "center", valign: "middle", margin: 0 });
          s.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 1.3, w: 4.1, h: 3.7, fill: { color: C.white }, shadow: makeShadow() });
          const imgBullets = makeBulletArray(sl.bullets, { fontSize0: 13, fontSize1: 11 });
          s.addText(imgBullets, { x: 5.6, y: 1.6, w: 3.5, h: 3.1, margin: 0, valign: "top" });
          addFooter(s);
          break;
        }

        case "compare": {
          s.background = { color: C.offWhite };
          addHeader(s, sl.title);
          addChapterNav(s, chIdx);
          // Left
          s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 4.2, h: 3.7, fill: { color: C.white }, shadow: makeShadow() });
          s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 4.2, h: 0.06, fill: { color: C.secondary } });
          s.addText(sl.leftLabel || "개념 A", { x: 1.0, y: 1.6, w: 3.4, h: 0.5, fontFace: FONT.title, fontSize: 20, color: C.secondary, bold: true, margin: 0 });
          s.addText(makeBulletArray(sl.leftBullets, { fontSize0: 13, fontSize1: 11 }), { x: 1.0, y: 2.1, w: 3.4, h: 2.6, margin: 0, valign: "top" });
          // Right
          s.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.3, w: 4.2, h: 3.7, fill: { color: C.white }, shadow: makeShadow() });
          s.addShape(pres.shapes.RECTANGLE, { x: 5.2, y: 1.3, w: 4.2, h: 0.06, fill: { color: C.accent } });
          s.addText(sl.rightLabel || "개념 B", { x: 5.6, y: 1.6, w: 3.4, h: 0.5, fontFace: FONT.title, fontSize: 20, color: C.accent, bold: true, margin: 0 });
          s.addText(makeBulletArray(sl.rightBullets, { fontSize0: 13, fontSize1: 11 }), { x: 5.6, y: 2.1, w: 3.4, h: 2.6, margin: 0, valign: "top" });
          addFooter(s);
          break;
        }

        case "stats": {
          s.background = { color: C.offWhite };
          addHeader(s, sl.title);
          addChapterNav(s, chIdx);
          const statColors = [C.primary, C.secondary, C.accent];
          sl.bullets.slice(0, 3).forEach((stat, si) => {
            const xPos = 0.6 + si * 3.1;
            s.addShape(pres.shapes.RECTANGLE, { x: xPos, y: 1.3, w: 2.8, h: 3.3, fill: { color: C.white }, shadow: makeShadow() });
            s.addShape(pres.shapes.RECTANGLE, { x: xPos, y: 1.3, w: 2.8, h: 0.06, fill: { color: statColors[si] } });
            s.addText(stat.num, { x: xPos, y: 1.8, w: 2.8, h: 1.0, fontFace: FONT.eng, fontSize: 44, color: statColors[si], bold: true, align: "center", valign: "middle", margin: 0 });
            s.addText(stat.label, { x: xPos, y: 2.9, w: 2.8, h: 0.5, fontFace: FONT.title, fontSize: 16, color: C.text, bold: true, align: "center", margin: 0 });
            s.addText(stat.desc, { x: xPos + 0.3, y: 3.4, w: 2.2, h: 0.8, fontFace: FONT.title, fontSize: 12, color: C.subtext, align: "center", margin: 0 });
          });
          addFooter(s);
          break;
        }

        case "table": {
          s.background = { color: C.offWhite };
          addHeader(s, sl.title);
          addChapterNav(s, chIdx);
          if (sl.rows.length > 0) {
            const header = sl.rows[0];
            const dataRows = sl.rows.slice(1);
            const tableData = [
              header.map(h => ({ text: h, options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: FONT.title, fontSize: 13, align: "center" } })),
              ...dataRows.map((row, ri) => row.map(cell => ({
                text: cell, options: { fill: { color: ri % 2 === 0 ? "F0F5FA" : "FFFFFF" }, fontFace: FONT.title, fontSize: 12, color: C.text }
              })))
            ];
            const colCount = header.length;
            const colW = Array(colCount).fill(8.8 / colCount);
            s.addTable(tableData, { x: 0.6, y: 1.3, w: 8.8, colW, border: { pt: 0.5, color: C.lightGray } });
          }
          addFooter(s);
          break;
        }

        case "fullscreen": {
          s.background = { color: "000000" };
          s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 5.625, fill: { color: C.lightGray } });
          s.addText(sl.title || "16:9 전체 화면 이미지", { x: 0, y: 0, w: 10, h: 5.625, fontFace: FONT.title, fontSize: 18, color: C.midGray, align: "center", valign: "middle", margin: 0 });
          break;
        }

        case "fullscreen-caption": {
          s.background = { color: "000000" };
          s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 5.625, fill: { color: C.lightGray } });
          s.addText(sl.title || "16:9 전체 화면 이미지", { x: 0, y: 0, w: 10, h: 4.2, fontFace: FONT.title, fontSize: 18, color: C.midGray, align: "center", valign: "middle", margin: 0 });
          s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 3.925, w: 10, h: 1.7, fill: { color: C.primary, transparency: 20 } });
          s.addText(sl.title, { x: 0.7, y: 4.1, w: 8.6, h: 0.5, fontFace: FONT.title, fontSize: 20, color: C.white, bold: true, margin: 0 });
          s.addText(sl.source || "", { x: 0.7, y: 4.65, w: 8.6, h: 0.4, fontFace: FONT.title, fontSize: 12, color: "B0C4DE", margin: 0 });
          break;
        }

        case "quote": {
          s.background = { color: C.primary };
          s.addText('"', { x: 0.5, y: 0.3, w: 2, h: 2, fontFace: "Georgia", fontSize: 120, color: C.accent, bold: true, margin: 0, transparency: 40 });
          s.addText(sl.title, { x: 1.2, y: 1.5, w: 7.6, h: 2.0, fontFace: FONT.title, fontSize: 26, color: C.white, margin: 0, valign: "middle" });
          s.addShape(pres.shapes.RECTANGLE, { x: 1.2, y: 3.7, w: 1.5, h: 0.03, fill: { color: C.accent } });
          s.addText(sl.source || "", { x: 1.2, y: 3.9, w: 7, h: 0.4, fontFace: FONT.title, fontSize: 14, color: C.accent, margin: 0 });
          s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.35, w: 10, h: 0.28, fill: { color: C.secondary } });
          break;
        }

        default: {
          // Fallback: treat as text slide
          s.background = { color: C.offWhite };
          addHeader(s, sl.title);
          addChapterNav(s, chIdx);
          s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.3, w: 8.8, h: 3.7, fill: { color: C.white }, shadow: makeShadow() });
          addFooter(s);
          break;
        }
      }
      pageNum++;
    });
  });

  // ============================================================
  // Thank You slide
  // ============================================================
  const sEnd = pres.addSlide();
  sEnd.background = { color: C.primary };
  sEnd.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.accent } });
  sEnd.addText("감사합니다", { x: 0.7, y: 1.4, w: 8.6, h: 1.0, fontFace: FONT.title, fontSize: 42, color: C.white, bold: true, margin: 0, align: "center" });
  sEnd.addText("Thank You & Q&A", { x: 0.7, y: 2.4, w: 8.6, h: 0.6, fontFace: FONT.eng, fontSize: 22, color: C.accent, margin: 0, align: "center" });
  sEnd.addShape(pres.shapes.RECTANGLE, { x: 4.2, y: 3.3, w: 1.6, h: 0.035, fill: { color: C.accent } });
  sEnd.addText([
    { text: meta.instructor || "교수명 | 학과명", options: { fontSize: 14, color: "B0C4DE", fontFace: FONT.title, breakLine: true } },
    { text: meta.email || "", options: { fontSize: 12, color: "7A8FA6", fontFace: FONT.eng } }
  ], { x: 0.7, y: 3.6, w: 8.6, h: 0.9, margin: 0, align: "center" });
  sEnd.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.35, w: 10, h: 0.28, fill: { color: C.secondary } });

  return pres.writeFile({ fileName: outputPath });
}

// ============================================================
// MAIN
// ============================================================
const args = process.argv.slice(2);
if (args.length === 0) {
  console.log("Usage: node md2gachon.js input.md [output.pptx]");
  process.exit(1);
}

const inputPath = args[0];
const outputPath = args[1] || inputPath.replace(/\.md$/, ".pptx");

const mdText = fs.readFileSync(inputPath, "utf-8");
const parsed = parseMd(mdText);

console.log(`📄 Parsed: ${parsed.chapters.length} chapters, ${parsed.chapters.reduce((s, c) => s + c.slides.length, 0)} slides`);

generatePptx(parsed, outputPath)
  .then(() => console.log(`✅ Generated: ${outputPath}`))
  .catch(err => console.error("Error:", err));
