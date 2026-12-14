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
const WEBAPP_URL = process.env.WEBAPP_URL || "https://testora-i2yy.onrender.com";
const BRAND_NAME = "Testora Quiz";

const MAX_QUESTIONS = 300;
const AUTO_DELETE_DAYS = 30;

// Tezkor xotira keshi (10 daqiqa saqlaydi)
const quizCache = new Map();
const CACHE_TTL_MS = 10 * 60 * 1000;

function getCachedQuiz(code) {
  const entry = quizCache.get(code);
  if (!entry) return null;
  if (Date.now() > entry.expiresAt) {
    quizCache.delete(code);
    return null;
  }
  return entry.data;
}

function setCachedQuiz(code, data) {
  if (quizCache.size > 200) {
    const firstKey = quizCache.keys().next().value;
    quizCache.delete(firstKey);
  }
  quizCache.set(code, { data, expiresAt: Date.now() + CACHE_TTL_MS });
}

function uzTime() {
  return new Date().toLocaleTimeString("uz-UZ", {
    timeZone: "Asia/Tashkent",
    hour12: false,
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit"
  });
}

function logUz(msg) {
  console.log(`[${uzTime()}] ${msg}`);
}

const DB_FILE = path.join(__dirname, "database.json");
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 }
});

app.use(express.json({ limit: "10mb" }));
app.use(express.urlencoded({ extended: true, limit: "10mb" }));
app.use(express.static(path.join(__dirname, "public"), { maxAge: "1h" }));

let mongoose = null;
let QuizModel = null;
let useMongo = false;

function loadLocalDb() {
  try {
    if (fs.existsSync(DB_FILE)) {
      const raw = fs.readFileSync(DB_FILE, "utf8");
      const parsed = JSON.parse(raw);
      return {
        quizzes: Array.isArray(parsed.quizzes) ? parsed.quizzes : []
      };
    }
  } catch (err) {
    console.error(`[${uzTime()}] database.json o'qishda xato:`, err.message);
  }
  return { quizzes: [] };
}

function saveLocalDb(data) {
  try {
    fs.writeFileSync(DB_FILE, JSON.stringify(data, null, 2), "utf8");
  } catch (err) {
    console.error(`[${uzTime()}] database.json yozishda xato:`, err.message);
  }
}

let localDb = loadLocalDb();

async function initDatabase() {
  if (!MONGODB_URI) {
    logUz("MONGODB_URI ko'rsatilmagan. Zaxira sifatida database.json ishlatiladi.");
    return;
  }

  try {
    mongoose = require("mongoose");
    await mongoose.connect(MONGODB_URI, {
      serverSelectionTimeoutMS: 8000,
      maxPoolSize: 10
    });

    const quizSchema = new mongoose.Schema(
      {
        code: { type: String, required: true, unique: true, index: true },
        ownerId: { type: String, default: "local_guest", index: true },
        title: { type: String, required: true },
        description: { type: String, default: "" },
        solveCount: { type: Number, default: 10 },
        timeMinutes: { type: Number, default: 30 },
        showEndMistakes: { type: Boolean, default: true },
        showInstantAnswer: { type: Boolean, default: false },
        questions: { type: Array, default: [] },
        lastActiveAt: {
          type: Date,
          default: Date.now,
          expires: AUTO_DELETE_DAYS * 24 * 60 * 60
        }
      },
      { timestamps: true }
    );

    QuizModel = mongoose.models.Quiz || mongoose.model("Quiz", quizSchema);
    useMongo = true;
    logUz("MongoDB Atlas muvaffaqiyatli ulandi!");
  } catch (err) {
    useMongo = false;
    console.error(`[${uzTime()}] MongoDB ulanishda xato:`, err.message);
    logUz("Zaxira sifatida database.json ishlatiladi.");
  }
}

function generateQuizCode() {
  const digits = "0123456789";
  let code = "";
  for (let i = 0; i < 6; i++) {
    code += digits.charAt(Math.floor(Math.random() * digits.length));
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
        questions.push({ q: current.q, opts: current.opts, correct: current.correct });
      }
      current = { q: qMatch[1].trim(), opts: [], correct: 0 };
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
      current = { q: line, opts: [], correct: 0 };
    }
  }

  if (current && current.opts.length >= 2) {
    questions.push({ q: current.q, opts: current.opts, correct: current.correct });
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

async function telegramRequest(method, payload) {
  if (!BOT_TOKEN) return { ok: false, reason: "BOT_TOKEN yo'q" };
  try {
    const resp = await fetch(`https://api.telegram.org/bot${BOT_TOKEN}/${method}`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });
    return await resp.json();
  } catch (err) {
    console.error(`[${uzTime()}] Telegram API so'rov xatosi:`, err.message);
    return { ok: false, reason: err.message };
  }
}

async function sendTestCodeNotification(ownerId, quiz) {
  const numericChatId = String(ownerId || "").trim();
  if (!/^\d+$/.test(numericChatId) || !BOT_TOKEN) return false;

  const messageText = [
    `✅ ${BRAND_NAME} — Yangi test jamlanmasi tayyor!`,
    ``,
    `📌 Test nomi: ${quiz.title}`,
    `🔑 Test kodi: ${quiz.code}`,
    `📝 Savollar: ${quiz.solveCount} / ${quiz.questions.length} ta`,
    `⏱ Vaqt: ${quiz.timeMinutes} daqiqa`,
    ``,
    `Ushbu 6 xonali kodni test ishlovchilarga yuboring.`
  ].join("\n");

  const result = await telegramRequest("sendMessage", {
    chat_id: numericChatId,
    text: messageText
  });
  return Boolean(result && result.ok);
}

app.get("/api/health", (req, res) => {
  res.json({
    ok: true,
    success: true,
    timeUz: uzTime(),
    cachedQuizzes: quizCache.size,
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
    console.error(`[${uzTime()}] Foydalanuvchi testini olishda xato:`, err.message);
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

    if (cleanQuestions.length > MAX_QUESTIONS) {
      return res.status(400).json({
        ok: false,
        success: false,
        message: `Maksimal savollar soni ${MAX_QUESTIONS} ta!`
      });
    }

    const cleanOwner = String(ownerId || "local_guest").trim() || "local_guest";
    const cleanSolveCount = Math.max(1, Math.min(Number(solveCount) || cleanQuestions.length, cleanQuestions.length));
    const cleanTimeMinutes = Math.max(1, Number(timeMinutes) || 30);

    let code = String(existingCode || "").replace(/\D/g, "").slice(0, 6);
    if (code.length !== 6) {
      code = generateQuizCode();
      if (useMongo && QuizModel) {
        while (await QuizModel.findOne({ code }).lean()) {
          code = generateQuizCode();
        }
      } else {
        while (localDb.quizzes.some((q) => String(q.code) === code)) {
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
      questions: cleanQuestions,
      lastActiveAt: new Date()
    };

    let savedRecord = null;

    if (useMongo && QuizModel) {
      savedRecord = await QuizModel.findOneAndUpdate(
        { code },
        { $set: docData },
        { upsert: true, new: true, setDefaultsOnInsert: true }
      ).lean();
    } else {
      const idx = localDb.quizzes.findIndex((q) => String(q.code) === code);
      savedRecord = {
        ...docData,
        updatedAt: new Date().toISOString(),
        createdAt: idx >= 0 ? localDb.quizzes[idx].createdAt : new Date().toISOString()
      };
      if (idx >= 0) {
        localDb.quizzes[idx] = savedRecord;
      } else {
        localDb.quizzes.push(savedRecord);
      }
      saveLocalDb(localDb);
    }

    // Yangilangan testni keshga yozamiz
    setCachedQuiz(savedRecord.code, savedRecord);

    const sentToBot = await sendTestCodeNotification(cleanOwner, savedRecord);
    logUz(`Test saqlandi | Kod: ${savedRecord.code} | Nomi: ${savedRecord.title}`);

    return res.json({
      ok: true,
      success: true,
      code: savedRecord.code,
      sentToBot,
      quiz: savedRecord,
      test: savedRecord
    });
  } catch (err) {
    console.error(`[${uzTime()}] Testni saqlashda xato:`, err.message);
    res.status(500).json({ ok: false, success: false, message: "Testni saqlashda xatolik yuz berdi." });
  }
});

app.get("/api/test/:code", async (req, res) => {
  try {
    const code = String(req.params.code || "").trim().toUpperCase();
    if (!code) {
      return res.status(400).json({ ok: false, success: false, message: "Test kodi kiritilmagan." });
    }

    // 1. Avval operativ xotira keshidan tekshiramiz (bazaga yuk tushirmaydi)
    const cached = getCachedQuiz(code);
    if (cached) {
      logUz(`Test ochildi (Kesh) | Kod: ${cached.code} | Nomi: ${cached.title}`);
      return res.json({ ok: true, success: true, quiz: cached, test: cached });
    }

    // 2. Keshda bo'lmasa MongoDB dan olamiz
    if (useMongo && QuizModel) {
      const quiz = await QuizModel.findOne({ code }).lean();
      if (!quiz) {
        return res.status(404).json({ ok: false, success: false, message: "Bunday kodli test topilmadi." });
      }
      setCachedQuiz(code, quiz);
      QuizModel.updateOne({ code }, { $set: { lastActiveAt: new Date() } }).catch(() => {});
      logUz(`Test ochildi | Kod: ${quiz.code} | Nomi: ${quiz.title}`);
      return res.json({ ok: true, success: true, quiz, test: quiz });
    }

    const quiz = localDb.quizzes.find((q) => String(q.code).toUpperCase() === code);
    if (!quiz) {
      return res.status(404).json({ ok: false, success: false, message: "Bunday kodli test topilmadi." });
    }
    setCachedQuiz(code, quiz);
    logUz(`Test ochildi | Kod: ${quiz.code} | Nomi: ${quiz.title}`);
    return res.json({ ok: true, success: true, quiz, test: quiz });
  } catch (err) {
    console.error(`[${uzTime()}] Testni olishda xato:`, err.message);
    res.status(500).json({ ok: false, success: false, message: "Testni yuklashda xatolik yuz berdi." });
  }
});

app.delete("/api/test/:code", async (req, res) => {
  try {
    const code = String(req.params.code || "").trim().toUpperCase();
    if (!code) {
      return res.status(400).json({ ok: false, success: false, message: "Test kodi kiritilmagan." });
    }

    quizCache.delete(code);
    if (useMongo && QuizModel) {
      await QuizModel.deleteOne({ code });
    }
    localDb.quizzes = localDb.quizzes.filter((q) => String(q.code).toUpperCase() !== code);
    saveLocalDb(localDb);
    logUz(`Test o'chirildi | Kod: ${code}`);

    res.json({ ok: true, success: true });
  } catch (err) {
    console.error(`[${uzTime()}] Testni o'chirishda xato:`, err.message);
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

    if (questions.length > MAX_QUESTIONS) {
      return res.status(400).json({
        ok: false,
        success: false,
        message: `Faylda ${questions.length} ta savol bor. Maksimal ruxsat etilgan son: ${MAX_QUESTIONS} ta!`
      });
    }

    res.json({ ok: true, success: true, questions });
  } catch (err) {
    console.error(`[${uzTime()}] Fayldan import qilishda xato:`, err.message);
    res.status(500).json({ ok: false, success: false, message: "Faylni o'qishda xatolik yuz berdi." });
  }
}

app.post("/api/import-file", upload.single("file"), handleImportedFileUpload);
app.post("/api/import-questions", upload.single("file"), handleImportedFileUpload);

const botTexts = {
  uz: {
    welcome:
      `Assalomu alaykum! ${BRAND_NAME} platformasiga xush kelibsiz.\n\n` +
      `Test tuzish yoki 6 xonali kod orqali test ishlash uchun quyidagi tugmalardan foydalaning. ` +
      `Tilni o'zgartirish uchun pastdagi til tugmalarini bosing:`,
    openApp: `🚀 ${BRAND_NAME} Web App`,
    openBrowser: "🌐 Brauzerda ochish",
    langChanged: "Til o'zbek tiliga o'zgartirildi."
  },
  ru: {
    welcome:
      `Здравствуйте! Добро пожаловать на платформу ${BRAND_NAME}.\n\n` +
      `Используйте кнопки ниже, чтобы создать тест или пройти его по 6-значному коду. ` +
      `Чтобы сменить язык, нажмите кнопку языка ниже:`,
    openApp: `🚀 ${BRAND_NAME} Web App`,
    openBrowser: "🌐 Открыть в браузере",
    langChanged: "Язык изменён на русский."
  },
  en: {
    welcome:
      `Hello! Welcome to the ${BRAND_NAME} platform.\n\n` +
      `Use the buttons below to create a test or take one using a 6-digit code. ` +
      `Tap a language button below to switch language:`,
    openApp: `🚀 ${BRAND_NAME} Web App`,
    openBrowser: "🌐 Open in browser",
    langChanged: "Language switched to English."
  }
};

function getStartKeyboard(lang = "uz", userId = "") {
  const t = botTexts[lang] || botTexts.uz;
  const webAppUrl = `${WEBAPP_URL}/?lang=${encodeURIComponent(lang)}`;
  const uidParam = userId ? `&uid=${encodeURIComponent(String(userId))}` : "";
  const browserUrl = `${WEBAPP_URL}/?lang=${encodeURIComponent(lang)}${uidParam}`;

  return {
    inline_keyboard: [
      [{ text: t.openApp, web_app: { url: webAppUrl } }],
      [{ text: t.openBrowser, url: browserUrl }],
      [
        { text: "🇺🇿 O'Z", callback_data: "lang_uz" },
        { text: "🇷🇺 RU", callback_data: "lang_ru" },
        { text: "🇬🇧 EN", callback_data: "lang_en" }
      ]
    ]
  };
}

app.post("/webhook", (req, res) => {
  // Telegram'ga darhol 200 qaytaramiz, shunda javob kechikmaydi
  res.sendStatus(200);

  const update = req.body;
  if (!update) return;

  if (update.message && update.message.text) {
    const chatId = update.message.chat.id;
    const fromId = update.message.from?.id || chatId;
    const text = update.message.text.trim();

    if (text === "/start") {
      logUz("Botga /start yuborildi");
      telegramRequest("sendMessage", {
        chat_id: chatId,
        text: botTexts.uz.welcome,
        reply_markup: getStartKeyboard("uz", fromId)
      }).catch(() => {});
    }
  }

  if (update.callback_query) {
    const cb = update.callback_query;
    const data = cb.data || "";
    const chatId = cb.message?.chat?.id;
    const messageId = cb.message?.message_id;
    const fromId = cb.from?.id || chatId;

    if (data.startsWith("lang_") && chatId && messageId) {
      const lang = data.replace("lang_", "");
      const t = botTexts[lang] || botTexts.uz;

      telegramRequest("editMessageText", {
        chat_id: chatId,
        message_id: messageId,
        text: t.welcome,
        reply_markup: getStartKeyboard(lang, fromId)
      }).catch(() => {});

      telegramRequest("answerCallbackQuery", {
        callback_query_id: cb.id,
        text: t.langChanged
      }).catch(() => {});
    }
  }
});

app.get("*", (req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

initDatabase().then(() => {
  app.listen(PORT, () => {
    logUz(`${BRAND_NAME} serveri ${PORT}-portda ishga tushdi.`);
  });
});
