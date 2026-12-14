import { GoogleGenAI } from "@google/genai";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  PageBreak,
  Table,
  TableRow,
  TableCell,
  WidthType,
} from "docx";
import PptxGenJS from "pptxgenjs";

const MODELS = [
  "gemini-2.5-flash",
  "gemini-2.5-flash-lite",
  "gemini-3.5-flash-lite",
];

function getAI() {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey || apiKey === "sizning_gemini_api_kalitingiz") {
    throw new Error("GEMINI_API_KEY .env faylida to'g'ri kiritilmagan.");
  }
  return new GoogleGenAI({ apiKey });
}

function cleanJson(rawText) {
  let text = (rawText || "").trim();
  text = text.replace(/^```(?:json)?\s*/i, "").replace(/\s*```$/i, "").trim();
  const firstBrace = text.indexOf("{");
  const lastBrace = text.lastIndexOf("}");
  if (firstBrace !== -1 && lastBrace !== -1) {
    text = text.slice(firstBrace, lastBrace + 1);
  }
  return JSON.parse(text);
}

function isRetryableError(err) {
  const msg = String(err?.message || err || "");
  return (
    msg.includes("503") ||
    msg.includes("UNAVAILABLE") ||
    msg.includes("429") ||
    msg.includes("RESOURCE_EXHAUSTED") ||
    msg.includes("high demand")
  );
}

async function generateJsonWithRetry(prompt, retriesPerModel = 2) {
  const ai = getAI();
  let lastError;

  for (const modelName of MODELS) {
    for (let attempt = 0; attempt <= retriesPerModel; attempt++) {
      try {
        const response = await ai.models.generateContent({
          model: modelName,
          contents: prompt,
          config: {
            responseMimeType: "application/json",
            temperature: 0.7,
          },
        });
        return cleanJson(response.text);
      } catch (err) {
        console.error("AI API asl xatosi:", err?.status, err?.message, err?.errorDetails || err);
        lastError = err;
        if (!isRetryableError(err) || attempt === retriesPerModel) {
          break;
        }
        const waitMs = 2000 * (attempt + 1) + Math.floor(Math.random() * 800);
        await new Promise((r) => setTimeout(r, waitMs));
      }
    }
  }

  throw new Error(
    "Hozir AI serverlarida vaqtinchalik yuklama juda yuqori. 1 daqiqadan so‘ng qayta urinib ko‘ring."
  );
}

const LANG_NAMES = {
  uz: "O'zbek tilida (lotin yozuvida)",
  ru: "Rus tilida",
  en: "Ingliz tilida",
};

function sanitizeFilename(name) {
  return (name || "hujjat")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "")
    .replace(/\s+/g, "_")
    .slice(0, 50);
}

async function createPresentationBuffer(data) {
  const slideCount = Number(data.size) || 8;
  const langLabel = LANG_NAMES[data.language] || LANG_NAMES.uz;

  const prompt = `
Sen professional akademik taqdimot dizaynerisan.
Mavzu: "${data.topic}"
Til: ${langLabel}
Slaydlar soni: ${slideCount} ta (1-slayd muqova, oxirgisi xulosa/e'tibor uchun rahmat).

Faqat quyidagi JSON formatida javob ber:
{
  "title": "Asosiy sarlavha",
  "subtitle": "Qisqa tavsif",
  "slides": [
    {
      "heading": "Slayd sarlavhasi",
      "bullets": ["1-punkt", "2-punkt", "3-punkt", "4-punkt"]
    }
  ]
}
Har bir punkt lo'nda, mazmunli va ilmiy uslubda bo'lsin.
`;

  const aiData = await generateJsonWithRetry(prompt);
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";

  const themes = {
    aurora: { bg: "0F172A", card: "1E293B", accent: "EC4899", title: "FFFFFF", text: "E2E8F0" },
    royal: { bg: "0B132B", card: "1C2541", accent: "F59E0B", title: "FFFFFF", text: "F1F5F9" },
    pure: { bg: "F8FAFC", card: "FFFFFF", accent: "6366F1", title: "0F172A", text: "334155" },
    botanical: { bg: "064E3B", card: "065F46", accent: "34D399", title: "FFFFFF", text: "ECFDF5" },
  };
  const theme = themes[data.design] || themes.aurora;

  // Muqova slayd
  const cover = pptx.addSlide();
  cover.background = { color: theme.bg };
  cover.addShape(pptx.ShapeType.rect, { x: 0.7, y: 1.4, w: 0.14, h: 3.6, fill: { color: theme.accent } });
  cover.addText(aiData.title || data.topic, {
    x: 1.1,
    y: 1.5,
    w: 11.2,
    h: 1.8,
    fontSize: 34,
    bold: true,
    color: theme.title,
  });
  cover.addText(aiData.subtitle || "", {
    x: 1.1,
    y: 3.4,
    w: 10.5,
    h: 0.9,
    fontSize: 18,
    color: theme.text,
  });
  if (data.author) {
    cover.addText(`Muallif: ${data.author}`, {
      x: 1.1,
      y: 5.5,
      w: 10,
      h: 0.5,
      fontSize: 15,
      bold: true,
      color: theme.accent,
    });
  }

  // Ichki slaydlar
  const slides = Array.isArray(aiData.slides) ? aiData.slides : [];
  slides.forEach((s, idx) => {
    const slide = pptx.addSlide();
    slide.background = { color: theme.bg };

    slide.addText(`${idx + 2}. ${s.heading || ""}`, {
      x: 0.7,
      y: 0.5,
      w: 11.8,
      h: 0.8,
      fontSize: 24,
      bold: true,
      color: theme.accent,
    });

    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.7,
      y: 1.45,
      w: 11.9,
      h: 5.3,
      fill: { color: theme.card },
      line: { color: theme.accent, width: 1 },
    });

    const bulletItems = (s.bullets || []).map((b) => ({
      text: String(b),
      options: { bullet: true, breakLine: true, fontSize: 18, color: theme.text, paraSpaceAfter: 12 },
    }));

    slide.addText(bulletItems, {
      x: 1.1,
      y: 1.8,
      w: 11.1,
      h: 4.7,
      valign: "top",
    });
  });

  const buffer = await pptx.write({ outputType: "nodebuffer" });
  return {
    buffer,
    filename: `${sanitizeFilename(data.topic)}.pptx`,
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  };
}

async function createDocxBuffer(data) {
  const langLabel = LANG_NAMES[data.language] || LANG_NAMES.uz;
  const sizeDetailMap = {
    small: "3-4 ta bo'lim, har birida 2-3 ta mazmunli xatboshi",
    medium: "4-5 ta bo'lim, har birida 3-4 ta batafsil xatboshi",
    large: "5-6 ta bo'lim, har birida 4-5 ta chuqur tahliliy xatboshi",
    10: "10 ta element",
    15: "15 ta element",
    20: "20 ta element",
    30: "30 ta element",
  };
  const detailText = sizeDetailMap[data.size] || "4 ta bo'lim";

  let specificInstruction = `
Bo'lim turi: ${data.categoryTitle}
Mavzu: "${data.topic}"
Til: ${langLabel}
Hajm talabi: ${detailText}

Faqat quyidagi JSON formatida javob ber:
{
  "title": "Hujjat sarlavhasi",
  "intro": "Kirish qismi (2 ta xatboshi)",
  "sections": [
    {
      "heading": "Bo'lim sarlavhasi",
      "paragraphs": ["1-xatboshi", "2-xatboshi"]
    }
  ],
  "conclusion": "Xulosa qismi",
  "references": ["1-manba", "2-manba", "3-manba"]
}`;

  if (data.category === "glossary") {
    specificInstruction = `
Mavzu bo'yicha "${data.topic}" ${detailText} dan iborat ilmiy glossary tuz.
Til: ${langLabel}.
Faqat JSON qaytar:
{
  "title": "${data.topic} — Atamalar lug'ati (Glossary)",
  "items": [
    { "term": "Atama", "definition": "Aniq va tushunarli ilmiy izoh" }
  ]
}`;
  } else if (data.category === "test") {
    specificInstruction = `
Mavzu bo'yicha "${data.topic}" ${detailText} dan iborat test savollari tuz.
Til: ${langLabel}.
Faqat JSON qaytar:
{
  "title": "${data.topic} — Test savollari",
  "questions": [
    {
      "question": "Savol matni?",
      "options": ["A) variant", "B) variant", "C) variant", "D) variant"],
      "answer": "A"
    }
  ]
}`;
  } else if (data.category === "crossword") {
    specificInstruction = `
Mavzu bo'yicha "${data.topic}" ${detailText} dan iborat krossvord savollari va javoblarini tuz.
Til: ${langLabel}.
Faqat JSON qaytar:
{
  "title": "${data.topic} — Krossvord",
  "clues": [
    { "number": 1, "clue": "Savol/ta'rif", "word": "JAVOB" }
  ]
}`;
  }

  const aiData = await generateJsonWithRetry(specificInstruction);
  const children = [];

  // Titul / Sarlavha
  if (data.author) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 1200, after: 400 },
        children: [new TextRun({ text: data.author.toUpperCase(), bold: true, size: 28 })],
      })
    );
  }

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: data.author ? 800 : 200, after: 300 },
      children: [new TextRun({ text: (data.categoryTitle || "").replace(/^[^\w\u0400-\u04FF]+/, ""), bold: true, size: 32 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 600 },
      children: [new TextRun({ text: `Mavzu: ${aiData.title || data.topic}`, bold: true, size: 36 })],
    })
  );

  if (data.author) {
    children.push(new Paragraph({ children: [new PageBreak()] }));
  }

  if (data.category === "glossary" && Array.isArray(aiData.items)) {
    const rows = [
      new TableRow({
        children: [
          new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: "Atama", bold: true, size: 26 })] })] }),
          new TableCell({ width: { size: 70, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: "Izoh", bold: true, size: 26 })] })] }),
        ],
      }),
      ...aiData.items.map(
        (item) =>
          new TableRow({
            children: [
              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: item.term || "", bold: true, size: 24 })] })] }),
              new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: item.definition || "", size: 24 })] })] }),
            ],
          })
      ),
    ];
    children.push(new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows }));
  } else if (data.category === "test" && Array.isArray(aiData.questions)) {
    aiData.questions.forEach((q, idx) => {
      children.push(
        new Paragraph({
          spacing: { before: 240, after: 100 },
          children: [new TextRun({ text: `${idx + 1}. ${q.question}`, bold: true, size: 26 })],
        })
      );
      (q.options || []).forEach((opt) => {
        children.push(
          new Paragraph({
            spacing: { after: 60 },
            children: [new TextRun({ text: `   ${opt}`, size: 24 })],
          })
        );
      });
    });

    children.push(
      new Paragraph({ children: [new PageBreak()] }),
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun({ text: "To'g'ri javoblar kaliti:", bold: true, size: 28 })],
      })
    );
    aiData.questions.forEach((q, idx) => {
      children.push(
        new Paragraph({
          children: [new TextRun({ text: `${idx + 1}-savol: ${q.answer}`, size: 24 })],
        })
      );
    });
  } else if (data.category === "crossword" && Array.isArray(aiData.clues)) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { after: 200 },
        children: [new TextRun({ text: "Savollar:", bold: true, size: 28 })],
      })
    );
    aiData.clues.forEach((c) => {
      const letters = (c.word || "").length;
      children.push(
        new Paragraph({
          spacing: { after: 120 },
          children: [new TextRun({ text: `${c.number}. ${c.clue} (${letters} ta harf)`, size: 26 })],
        })
      );
    });

    children.push(
      new Paragraph({ children: [new PageBreak()] }),
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { after: 200 },
        children: [new TextRun({ text: "Krossvord javoblari:", bold: true, size: 28 })],
      })
    );
    aiData.clues.forEach((c) => {
      children.push(
        new Paragraph({
          spacing: { after: 80 },
          children: [new TextRun({ text: `${c.number}. ${(c.word || "").toUpperCase()}`, bold: true, size: 26 })],
        })
      );
    });
  } else {
    // Referat, Kurs ishi, Mustaqil ish, Tezis, Maqola
    if (aiData.intro) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 200, after: 140 },
          children: [new TextRun({ text: "Kirish", bold: true, size: 28 })],
        }),
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          spacing: { after: 200, line: 340 },
          children: [new TextRun({ text: aiData.intro, size: 26 })],
        })
      );
    }

    (aiData.sections || []).forEach((sec, i) => {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 280, after: 140 },
          children: [new TextRun({ text: `${i + 1}. ${sec.heading || ""}`, bold: true, size: 28 })],
        })
      );
      (sec.paragraphs || []).forEach((p) => {
        children.push(
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            spacing: { after: 180, line: 340 },
            children: [new TextRun({ text: p, size: 26 })],
          })
        );
      });
    });

    if (aiData.conclusion) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 280, after: 140 },
          children: [new TextRun({ text: "Xulosa", bold: true, size: 28 })],
        }),
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          spacing: { after: 220, line: 340 },
          children: [new TextRun({ text: aiData.conclusion, size: 26 })],
        })
      );
    }

    if (Array.isArray(aiData.references) && aiData.references.length > 0) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 240, after: 120 },
          children: [new TextRun({ text: "Foydalanilgan adabiyotlar", bold: true, size: 28 })],
        })
      );
      aiData.references.forEach((ref, idx) => {
        children.push(
          new Paragraph({
            spacing: { after: 80 },
            children: [new TextRun({ text: `${idx + 1}. ${ref}`, size: 24 })],
          })
        );
      });
    }
  }

  const doc = new Document({
    sections: [{ children }],
  });

  const buffer = await Packer.toBuffer(doc);
  return {
    buffer,
    filename: `${sanitizeFilename(data.topic)}.docx`,
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildGeneratedDocument(payload) {
  if (!payload || !payload.topic || payload.topic.trim().length < 3) {
    throw new Error("Mavzu kamida 3 ta belgidan iborat bo'lishi kerak.");
  }
  if (payload.category === "presentation") {
    return createPresentationBuffer(payload);
  }
  return createDocxBuffer(payload);
}