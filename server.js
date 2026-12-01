const express = require("express");
const fs = require("fs");
const path = require("path");
const multer = require("multer");
const XLSX = require("xlsx");
const mammoth = require("mammoth");

const app = express();
const PORT = process.env.PORT || 10000;
const BOT_TOKEN = process.env.BOT_TOKEN;
const MONGODB_URI = process.env.MONGODB_URI;
const WEBAPP_URL = "https://testora-i2yy.onrender.com";

const DB_FILE = path.join(__dirname, "database.json");
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.json({ limit: "15mb" }));
app.use(express.urlencoded({ extended: true, limit: "15mb" }));
app.use(express.static(path.join(__dirname, "public")));

let mongoose = null;
let QuizModel = null;
let ResultModel = null;
let useMongo = false;

function loadLocalDb() {
  try {
    if (fs.existsSync(DB_FILE)) {
      const raw = fs.readFileSync(DB_FILE, "utf8");
      const parsed = JSON.parse(raw);
      return {
        quizzes: Array.isArray(parsed.quizzes) ? parsed.quizzes : [],
        results: Array.isArray(parsed.results) ? parsed.results : []
      };
    }
  } catch (err) {
    console.error("database.json o'qishda xato:", err.message);
  }
  return { quizzes: [], results: [] };
}

function saveLocalDb(data) {
  try {
    fs.writeFileSync(DB_FILE, JSON.stringify(data, null, 2), "utf8");
  } catch (err) {
    console.error("database.json yozishda xato:", err.message);
  }
}

let localDb = loadLocalDb();

async function initDatabase() {
  if (!MONGODB_URI) {
    console.log("MONGODB_URI ko'rsatilmagan. Zaxira sifatida database.json ishlatiladi.");
    return;
  }

  try {
    mongoose = require("mongoose");
    await mongoose.connect(MONGODB_URI, {
      serverSelectionTimeoutMS: 8000
    });

    const quizSchema = new mongoose.Schema(
      {
        code: { type: String, required: true, unique: true },
        ownerId: { type: String, default: "local_guest" },
        title: { type: String, required: true },
        description: { type: String, default: "" },
        solveCount: { type: Number, default: 10 },
        timeMinutes: { type: Number, default: 30 },
        showEndMistakes: { type: Boolean, default: true },
        showInstantAnswer: { type: Boolean, default: false },
        questions: { type: Array, default: [] },
        createdAt: { type: Date, default: Date.now }
      },
      { timestamps: true }
    );

    const resultSchema = new mongoose.Schema(
      {
        quizCode: { type: String, required: true },
        userName: { type: String, required: true },
        score: { type: Number, required: true },
        total: { type: Number, required: true },
        answers: { type: Array, default: [] },
        submittedAt: { type: Date, default: Date.now }
      },
      { timestamps: true }
    );

    QuizModel = mongoose.models.Quiz || mongoose.model("Quiz", quizSchema);
    ResultModel = mongoose.models.Result || mongoose.model("Result", resultSchema);
    useMongo = true;
    console.log("MongoDB Atlas muvaffaqiyatli ulandi!");
  } catch (err) {
    useMongo = false;
    console.error("MongoDB ulanishda xato:", err.message);
    console.log("Zaxira sifatida database.json ishlatiladi.");
  }
}

function generateQuizCode() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  let code = "";
  for (let i = 0; i < 6; i++) {
    code += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return code;
}

function normalizeQuestionItem(raw) {
  if (!raw || typeof raw !== "object") return null;
  const q = String(raw.q ?? raw.question ?? "").trim();
  const rawOpts = Array.isArray(raw.opts) ? raw.opts : Array.isArray(raw.options) ? raw.options : [];
  const opts = rawOpts.map((o) => String(o ?? "").trim()).filter(Boolean);
  let correct =
    typeof raw.correct === "number"
      ? raw.correct
      : typeof raw.correctIndex === "number"
      ? raw.correctIndex
      : 0;
  if (correct < 0 || correct >= opts.length) correct = 0;
  if (!q || opts.length < 2) return null;
  return { q, opts, correct };
}

function parseQuestionsFromText(text) {
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const questions = [];
  let current = null;

  for (const line of lines) {
    const qMatch = line.match(/^(?:\d+[\).\]]|savol\s*\d*[:.)]?|q\s*\d*[:.)]?)\s*(.+)/i);
    const optMatch = line.match(/^([*+]?)\s*(?:[a-dA-D]|[1-4])[\).\]]\s*(.+)/);
    const ansMatch = line.match(/^(?:javob|answer|correct|to['‘]?g['‘]?ri\s*javob)\s*[:=-]\s*(.+)/i);

    if (qMatch && !optMatch) {
      if (current && current.opts.length >= 2) {
        questions.push({
          q: current.q,
          opts: current.opts,
          correct: current.correct
        });
      }
      current = {
        q: qMatch[1].trim(),
        opts: [],
        correct: 0
      };
    } else if (optMatch && current) {
      const hasPrefixMark = Boolean(optMatch[1]);
      let optText = optMatch[2].trim();
      const hasSuffixMark = /(\*|\(\+\))$/.test(optText);
      if (hasPrefixMark || hasSuffixMark) {
        optText = optText.replace(/^\*|\+$|\*$|\(\+\)$/g, "").trim();
        current.correct = current.opts.length;
      }
      current.opts.push(optText);
    } else if (ansMatch && current) {
      const rawAns = ansMatch[1].trim().toUpperCase();
      const letterMap = { A: 0, B: 1, C: 2, D: 3, "1": 0, "2": 1, "3": 2, "4": 3 };
      if (rawAns in letterMap && letterMap[rawAns] < current.opts.length) {
        current.correct = letterMap[rawAns];
      } else {
        const idx = current.opts.findIndex((o) => o.toLowerCase() === rawAns.toLowerCase());
        if (idx >= 0) current.correct = idx;
      }
    } else if (!current && line.length > 3) {
      current = {
        q: line,
        opts: [],
        correct: 0
      };
    }
  }

  if (current && current.opts.length >= 2) {
    questions.push({
      q: current.q,
      opts: current.opts,
      correct: current.correct
    });
  }

  return questions;
}

function parseQuestionsFromSheetRows(rows) {
  const letterMap = { A: 0, B: 1, C: 2, D: 3, "1": 0, "2": 1, "3": 2, "4": 3 };
  const parsed = [];

  for (const row of rows) {
    if (!Array.isArray(row) || row.length < 3) continue;
    const q = String(row[0] ?? "").trim();
    const firstCell = q.toLowerCase();
    if (!q || firstCell === "savol" || firstCell === "question" || firstCell.startsWith("a (savol)")) {
      continue;
    }

    const rawOpts = [row[1], row[2], row[3], row[4]]
      .map((v) => String(v ?? "").trim())
      .filter(Boolean);
    if (rawOpts.length < 2) continue;

    const ansRaw = String(row[5] ?? "A").trim().toUpperCase();
    let correct = ansRaw in letterMap ? letterMap[ansRaw] : 0;
    if (correct < 0 || correct >= rawOpts.length) correct = 0;

    parsed.push({ q, opts: rawOpts, correct });
  }

  return parsed;
}

app.get("/api/health", (req, res) => {
  res.json({
    ok: true,
    success: true,
    database: useMongo ? "mongodb" : "database.json"
  });
});

app.get("/api/my-test/:ownerId", async (req, res) => {
  try {
    const ownerId = String(req.params.ownerId || "").trim();
    if (!ownerId) {
      return res.json({ ok: true, success: true, test: null });
    }

    if (useMongo && QuizModel) {
      const quiz = await QuizModel.findOne({ ownerId }).sort({ updatedAt: -1 }).lean();
      return res.json({ ok: true, success: true, test: quiz || null });
    }

    const found = localDb.quizzes
      .filter((q) => (q.ownerId || "local_guest") === ownerId)
      .slice()
      .reverse()[0];
    return res.json({ ok: true, success: true, test: found || null });
  } catch (err) {
    console.error("Foydalanuvchi testini olishda xato:", err);
    res.status(500).json({ ok: false, success: false, message: "Testni olishda xatolik." });
  }
});

app.post("/api/save-test", async (req, res) => {
  try {
    const {
      ownerId,
      code: existingCode,
      title,
      description,
      solveCount,
      timeMinutes,
      showEndMistakes,
      showInstantAnswer,
      questions
    } = req.body || {};

    const cleanTitle = String(title || "").trim();
    const cleanQuestions = Array.isArray(questions)
      ? questions.map(normalizeQuestionItem).filter(Boolean)
      : [];

    if (!cleanTitle || cleanQuestions.length === 0) {
      return res.status(400).json({
        ok: false,
        success: false,
        message: "Test nomi va kamida bitta to'liq savol majburiy."
      });
    }

    const cleanOwner = String(ownerId || "local_guest").trim() || "local_guest";
    const cleanSolveCount = Math.max(1, Math.min(Number(solveCount) || cleanQuestions.length, cleanQuestions.length));
    const cleanTimeMinutes = Math.max(1, Number(timeMinutes) || 30);

    let code = String(existingCode || "").trim().toUpperCase();
    if (!code) {
      code = generateQuizCode();
      if (useMongo && QuizModel) {
        while (await QuizModel.findOne({ code })) {
          code = generateQuizCode();
        }
      } else {
        while (localDb.quizzes.some((q) => String(q.code).toUpperCase() === code)) {
          code = generateQuizCode();
        }
      }
    }

    const docData = {
      code,
      ownerId: cleanOwner,
      title: cleanTitle,
      description: String(description || "").trim(),
      solveCount: cleanSolveCount,
      timeMinutes: cleanTimeMinutes,
      showEndMistakes: showEndMistakes !== false,
      showInstantAnswer: Boolean(showInstantAnswer),
      questions: cleanQuestions
    };

    if (useMongo && QuizModel) {
      const saved = await QuizModel.findOneAndUpdate(
        { code },
        { $set: docData },
        { upsert: true, new: true, setDefaultsOnInsert: true }
      ).lean();
      return res.json({ ok: true, success: true, code: saved.code, quiz: saved, test: saved });
    }

    const idx = localDb.quizzes.findIndex((q) => String(q.code).toUpperCase() === code);
    const localRecord = {
      ...docData,
      updatedAt: new Date().toISOString(),
      createdAt: idx >= 0 ? localDb.quizzes[idx].createdAt : new Date().toISOString()
    };
    if (idx >= 0) {
      localDb.quizzes[idx] = localRecord;
    } else {
      localDb.quizzes.push(localRecord);
    }
    saveLocalDb(localDb);

    return res.json({ ok: true, success: true, code: localRecord.code, quiz: localRecord, test: localRecord });
  } catch (err) {
    console.error("Testni saqlashda xato:", err);
    res.status(500).json({ ok: false, success: false, message: "Testni saqlashda xatolik yuz berdi." });
  }
});

app.get("/api/test/:code", async (req, res) => {
  try {
    const code = String(req.params.code || "").trim().toUpperCase();
    if (!code) {
      return res.status(400).json({ ok: false, success: false, message: "Test kodi kiritilmagan." });
    }

    if (useMongo && QuizModel) {
      const quiz = await QuizModel.findOne({ code }).lean();
      if (!quiz) {
        return res.status(404).json({ ok: false, success: false, message: "Bunday kodli test topilmadi." });
      }
      return res.json({ ok: true, success: true, quiz, test: quiz });
    }

    const quiz = localDb.quizzes.find((q) => String(q.code).toUpperCase() === code);
    if (!quiz) {
      return res.status(404).json({ ok: false, success: false, message: "Bunday kodli test topilmadi." });
    }
    return res.json({ ok: true, success: true, quiz, test: quiz });
  } catch (err) {
    console.error("Testni olishda xato:", err);
    res.status(500).json({ ok: false, success: false, message: "Testni yuklashda xatolik yuz berdi." });
  }
});

app.delete("/api/test/:code", async (req, res) => {
  try {
    const code = String(req.params.code || "").trim().toUpperCase();
    if (!code) {
      return res.status(400).json({ ok: false, success: false, message: "Test kodi kiritilmagan." });
    }

    if (useMongo && QuizModel) {
      await QuizModel.deleteOne({ code });
    }
    localDb.quizzes = localDb.quizzes.filter((q) => String(q.code).toUpperCase() !== code);
    saveLocalDb(localDb);

    res.json({ ok: true, success: true });
  } catch (err) {
    console.error("Testni o'chirishda xato:", err);
    res.status(500).json({ ok: false, success: false, message: "Testni o'chirishda xatolik." });
  }
});

async function handleImportedFileUpload(req, res) {
  try {
    if (!req.file) {
      return res.status(400).json({ ok: false, success: false, message: "Fayl tanlanmadi." });
    }

    const ext = path.extname(req.file.originalname || "").toLowerCase();
    let questions = [];

    if (ext === ".docx") {
      const docResult = await mammoth.extractRawText({ buffer: req.file.buffer });
      questions = parseQuestionsFromText(docResult.value || "");
    } else if (ext === ".xlsx" || ext === ".xls" || ext === ".csv") {
      const workbook = XLSX.read(req.file.buffer, { type: "buffer" });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
      questions = parseQuestionsFromSheetRows(rows);
      if (!questions.length) {
        const fallbackText = rows
          .map((row) => (Array.isArray(row) ? row.filter(Boolean).join(" | ") : ""))
          .filter(Boolean)
          .join("\n");
        questions = parseQuestionsFromText(fallbackText);
      }
    } else {
      questions = parseQuestionsFromText(req.file.buffer.toString("utf8"));
    }

    if (!questions.length) {
      return res.status(400).json({
        ok: false,
        success: false,
        message: "Fayldan savollarni ajratib bo'lmadi. Namuna tuzilmani tekshiring."
      });
    }

    res.json({ ok: true, success: true, questions });
  } catch (err) {
    console.error("Fayldan import qilishda xato:", err);
    res.status(500).json({ ok: false, success: false, message: "Faylni o'qishda xatolik yuz berdi." });
  }
}

app.post("/api/import-file", upload.single("file"), handleImportedFileUpload);
app.post("/api/import-questions", upload.single("file"), handleImportedFileUpload);

app.post("/api/quizzes", async (req, res) => {
  try {
    const { title, description, questions } = req.body;
    if (!title || !Array.isArray(questions) || questions.length === 0) {
      return res.status(400).json({ error: "Test nomi va kamida bitta savol majburiy." });
    }

    let code = generateQuizCode();
    if (useMongo && QuizModel) {
      while (await QuizModel.findOne({ code })) {
        code = generateQuizCode();
      }
      const created = await QuizModel.create({
        code,
        title: title.trim(),
        description: (description || "").trim(),
        questions
      });
      return res.json({ ok: true, code: created.code, quiz: created });
    }

    while (localDb.quizzes.some((q) => q.code === code)) {
      code = generateQuizCode();
    }
    const quiz = {
      code,
      title: title.trim(),
      description: (description || "").trim(),
      questions,
      createdAt: new Date().toISOString()
    };
    localDb.quizzes.push(quiz);
    saveLocalDb(localDb);
    return res.json({ ok: true, code: quiz.code, quiz });
  } catch (err) {
    console.error("Test yaratishda xato:", err);
    res.status(500).json({ error: "Testni saqlashda xatolik yuz berdi." });
  }
});

app.get("/api/quizzes/:code", async (req, res) => {
  try {
    const code = (req.params.code || "").trim().toUpperCase();
    if (!code) {
      return res.status(400).json({ error: "Test kodi kiritilmagan." });
    }

    if (useMongo && QuizModel) {
      const quiz = await QuizModel.findOne({ code }).lean();
      if (!quiz) return res.status(404).json({ error: "Bunday kodli test topilmadi." });
      return res.json({ ok: true, quiz });
    }

    const quiz = localDb.quizzes.find((q) => q.code.toUpperCase() === code);
    if (!quiz) return res.status(404).json({ error: "Bunday kodli test topilmadi." });
    return res.json({ ok: true, quiz });
  } catch (err) {
    console.error("Testni olishda xato:", err);
    res.status(500).json({ error: "Testni yuklashda xatolik yuz berdi." });
  }
});

app.post("/api/results", async (req, res) => {
  try {
    const { quizCode, userName, score, total, answers } = req.body;
    const normalizedCode = (quizCode || "").trim().toUpperCase();
    if (!normalizedCode || typeof score !== "number" || typeof total !== "number") {
      return res.status(400).json({ error: "Natija ma'lumotlari to'liq emas." });
    }

    const cleanName = (userName || "Foydalanuvchi").trim() || "Foydalanuvchi";

    if (useMongo && ResultModel) {
      const saved = await ResultModel.create({
        quizCode: normalizedCode,
        userName: cleanName,
        score,
        total,
        answers: Array.isArray(answers) ? answers : []
      });
      return res.json({ ok: true, result: saved });
    }

    const result = {
      quizCode: normalizedCode,
      userName: cleanName,
      score,
      total,
      answers: Array.isArray(answers) ? answers : [],
      submittedAt: new Date().toISOString()
    };
    localDb.results.push(result);
    saveLocalDb(localDb);
    return res.json({ ok: true, result });
  } catch (err) {
    console.error("Natijani saqlashda xato:", err);
    res.status(500).json({ error: "Natijani saqlashda xatolik yuz berdi." });
  }
});

app.get("/api/results/:code", async (req, res) => {
  try {
    const code = (req.params.code || "").trim().toUpperCase();
    if (useMongo && ResultModel) {
      const list = await ResultModel.find({ quizCode: code }).sort({ submittedAt: -1 }).lean();
      return res.json({ ok: true, results: list });
    }

    const list = localDb.results
      .filter((r) => r.quizCode.toUpperCase() === code)
      .slice()
      .reverse();
    return res.json({ ok: true, results: list });
  } catch (err) {
    console.error("Natijalarni olishda xato:", err);
    res.status(500).json({ error: "Natijalarni olishda xatolik yuz berdi." });
  }
});

const botTexts = {
  uz: {
    welcome:
      "Assalomu alaykum! Testora platformasiga xush kelibsiz.\n\nTest tuzish yoki 6 xonali kod orqali test ishlash uchun quyidagi tugmalardan foydalaning. Tilni o'zgartirish uchun pastdagi til tugmalarini bosing:",
    openApp: "🚀 Testora Web App",
    openBrowser: "🌐 Brauzerda ochish",
    langChanged: "Til o'zbek tiliga o'zgartirildi."
  },
  ru: {
    welcome:
      "Здравствуйте! Добро пожаловать на платформу Testora.\n\nИспользуйте кнопки ниже, чтобы создать тест или пройти его по 6-значному коду. Чтобы сменить язык, нажмите кнопку языка ниже:",
    openApp: "🚀 Testora Web App",
    openBrowser: "🌐 Открыть в браузере",
    langChanged: "Язык изменён на русский."
  },
  en: {
    welcome:
      "Hello! Welcome to the Testora platform.\n\nUse the buttons below to create a test or take one using a 6-digit code. Tap a language button below to switch language:",
    openApp: "🚀 Testora Web App",
    openBrowser: "🌐 Open in browser",
    langChanged: "Language switched to English."
  }
};

function getStartKeyboard(lang = "uz") {
  const t = botTexts[lang] || botTexts.uz;
  const localizedUrl = `${WEBAPP_URL}/?lang=${lang}`;
  return {
    inline_keyboard: [
      [
        { text: t.openApp, web_app: { url: localizedUrl } }
      ],
      [
        { text: t.openBrowser, url: localizedUrl }
      ],
      [
        { text: "🇺🇿 O'Z", callback_data: "lang_uz" },
        { text: "🇷🇺 RU", callback_data: "lang_ru" },
        { text: "🇬🇧 EN", callback_data: "lang_en" }
      ]
    ]
  };
}

async function telegramRequest(method, payload) {
  if (!BOT_TOKEN) return;
  await fetch(`https://api.telegram.org/bot${BOT_TOKEN}/${method}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload)
  });
}

app.post("/webhook", async (req, res) => {
  try {
    const update = req.body;

    if (update.message && update.message.text) {
      const chatId = update.message.chat.id;
      const text = update.message.text.trim();

      if (text === "/start") {
        await telegramRequest("sendMessage", {
          chat_id: chatId,
          text: botTexts.uz.welcome,
          reply_markup: getStartKeyboard("uz")
        });
      }
    }

    if (update.callback_query) {
      const cb = update.callback_query;
      const data = cb.data || "";
      const chatId = cb.message?.chat?.id;
      const messageId = cb.message?.message_id;

      if (data.startsWith("lang_") && chatId && messageId) {
        const lang = data.replace("lang_", "");
        const t = botTexts[lang] || botTexts.uz;

        await telegramRequest("editMessageText", {
          chat_id: chatId,
          message_id: messageId,
          text: t.welcome,
          reply_markup: getStartKeyboard(lang)
        });

        await telegramRequest("answerCallbackQuery", {
          callback_query_id: cb.id,
          text: t.langChanged
        });
      }
    }

    res.sendStatus(200);
  } catch (err) {
    console.error("Webhook xatosi:", err);
    res.sendStatus(200);
  }
});

app.get("*", (req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

initDatabase().then(() => {
  app.listen(PORT, () => {
    console.log(`Testora serveri ${PORT}-portda ishga tushdi.`);
  });
});