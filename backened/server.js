import express from "express";
import cors from "cors";
import dotenv from "dotenv";
import { GoogleGenerativeAI } from "@google/generative-ai";
import {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  HeadingLevel,
  AlignmentType
} from "docx";
import fs from "fs";

dotenv.config();

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.text());
app.use(express.static("public"));

/* ================= AI ================= */

const genAI = new GoogleGenerativeAI(process.env.GEMINI_API_KEY);
const model = genAI.getGenerativeModel({ model: "gemini-2.5-flash" });

function parseTableRows(text) {
  const lines = text.split("\n");
  const rows = lines.filter(l => /^\d+\s*\|/.test(l));
  return rows.map(l => l.split("|").map(x => x.trim()));
}

/* ================= ROUTE ================= */

app.post("/generate-mom", async (req, res) => {
  try {

    const transcript = req.body?.transcript || req.body;

    if (!transcript || transcript.length < 20) {
      return res.status(400).json({ error: "Transcript too small" });
    }

    const prompt = `
Extract meeting decisions and tasks from transcript.

Return ONLY table rows:

TABLE:
Sr No | Discussion Point | Action Point | Person Responsible

Rules:
- derive only from transcript
- do not copy examples
- formal wording
- leave Person Responsible blank

Transcript:
${transcript}
`;

    const ai = await model.generateContent(prompt);
    const aiText = ai.response.text();
    const rows = parseTableRows(aiText);

    /* ================= HEADER BLOCK ================= */

    const metaTable = new Table({
      rows: [
        ["Minutes:", ""],
        ["Date:", ""],
        ["Time:", ""],
        ["Venue:", ""]
      ].map(row =>
        new TableRow({
          children: row.map((cell,i) =>
            new TableCell({
              children: [
                new Paragraph({
                  text: cell,
                  bold: i === 0
                })
              ]
            })
          )
        })
      ),
      width: { size: 100, type: "pct" }
    });

    /* ================= AI TABLE ================= */

    const actionRows = [
      new TableRow({
        children: ["Sr No","Discussion Point","Action Point","Person Responsible"]
          .map(h => new TableCell({
            children: [new Paragraph({ text: h, bold: true })]
          }))
      }),
      ...rows.map(r =>
        new TableRow({
          children: [
            new TableCell({ children: [new Paragraph(r[0] || "")] }),
            new TableCell({ children: [new Paragraph(r[1] || "")] }),
            new TableCell({ children: [new Paragraph(r[2] || "")] }),
            new TableCell({ children: [new Paragraph("")] })
          ]
        })
      )
    ];

    /* ================= DOCUMENT ================= */

    const doc = new Document({
      sections: [
        {
          children: [

            new Paragraph({
              text: "ITM Skills University",
              bold: true,
              size: 36,
              alignment: AlignmentType.CENTER
            }),

            new Paragraph({
              text: "School of Future Tech",
              bold: true,
              size: 28,
              alignment: AlignmentType.CENTER
            }),

            new Paragraph({
              text: "Kharghar, Navi Mumbai",
              alignment: AlignmentType.CENTER
            }),

            new Paragraph(""),

            new Paragraph({
              text: "FACULTY MEETING",
              heading: HeadingLevel.HEADING_1
            }),

            new Paragraph("Agenda: __________________"),

            new Paragraph("Venue: __________________"),

            new Paragraph(""),

            metaTable,

            new Paragraph(""),
            new Paragraph("Discussion & Action Items"),
            new Paragraph(""),

            new Table({
              rows: actionRows,
              width: { size: 100, type: "pct" }
            })

          ]
        }
      ]
    });

    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync("mom.docx", buffer);

    res.download("mom.docx");

  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

app.listen(3000, () => console.log("Server running on port 3000"));