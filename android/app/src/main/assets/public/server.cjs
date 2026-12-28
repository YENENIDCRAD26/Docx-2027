var __create = Object.create;
var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __getProtoOf = Object.getPrototypeOf;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __copyProps = (to, from, except, desc) => {
  if (from && typeof from === "object" || typeof from === "function") {
    for (let key of __getOwnPropNames(from))
      if (!__hasOwnProp.call(to, key) && key !== except)
        __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
  }
  return to;
};
var __toESM = (mod, isNodeMode, target) => (target = mod != null ? __create(__getProtoOf(mod)) : {}, __copyProps(
  // If the importer is in node compatibility mode or this is not an ESM
  // file that has been converted to a CommonJS file using a Babel-
  // compatible transform (i.e. "__esModule" has not been set), then set
  // "default" to the CommonJS "module.exports" for node compatibility.
  isNodeMode || !mod || !mod.__esModule ? __defProp(target, "default", { value: mod, enumerable: true }) : target,
  mod
));

// server.ts
var import_config = require("dotenv/config");
var import_http = __toESM(require("http"), 1);
var import_express = __toESM(require("express"), 1);
var import_path = __toESM(require("path"), 1);
var import_fs = __toESM(require("fs"), 1);
var import_jszip = __toESM(require("jszip"), 1);
var import_vite = require("vite");

// server/proofreadService.ts
var import_genai = require("@google/genai");
var ARABIC_WORD_RULES = [
  { word: "\u0647\u0627\u0630\u0627", replacement: "\u0647\u0630\u0627", type: "spelling", explanation: "\u062D\u0630\u0641 \u0623\u0644\u0641 \u0627\u0644\u062A\u0646\u0628\u064A\u0647 \u0627\u0644\u0632\u0627\u0626\u062F\u0629 \u0641\u064A \u0627\u0633\u0645 \u0627\u0644\u0625\u0634\u0627\u0631\u0629" },
  { word: "\u0647\u0627\u0630\u0647", replacement: "\u0647\u0630\u0647", type: "spelling", explanation: "\u062D\u0630\u0641 \u0623\u0644\u0641 \u0627\u0644\u062A\u0646\u0628\u064A\u0647 \u0627\u0644\u0632\u0627\u0626\u062F\u0629 \u0641\u064A \u0627\u0633\u0645 \u0627\u0644\u0625\u0634\u0627\u0631\u0629" },
  { word: "\u0647\u0627\u0624\u0644\u0627\u0621", replacement: "\u0647\u0624\u0644\u0627\u0621", type: "spelling", explanation: "\u062D\u0630\u0641 \u0623\u0644\u0641 \u0627\u0644\u062A\u0646\u0628\u064A\u0647 \u0627\u0644\u0632\u0627\u0626\u062F\u0629 \u0641\u064A \u0627\u0633\u0645 \u0627\u0644\u0625\u0634\u0627\u0631\u0629" },
  { word: "\u0647\u0627\u0643\u0630\u0627", replacement: "\u0647\u0643\u0630\u0627", type: "spelling", explanation: "\u0643\u062A\u0627\u0628\u0629 \u0627\u0633\u0645 \u0627\u0644\u0625\u0634\u0627\u0631\u0629 \u0627\u0644\u0635\u062D\u064A\u062D" },
  { word: "\u0630\u0627\u0644\u0643", replacement: "\u0630\u0644\u0643", type: "spelling", explanation: "\u062D\u0630\u0641 \u0627\u0644\u0623\u0644\u0641 \u0628\u0639\u062F \u0627\u0644\u0630\u0627\u0644 \u0641\u064A \u0627\u0633\u0645 \u0627\u0644\u0625\u0634\u0627\u0631\u0629" },
  { word: "\u0644\u0627\u0643\u0646", replacement: "\u0644\u0643\u0646", type: "spelling", explanation: "\u0643\u062A\u0627\u0628\u0629 \u062D\u0631\u0641 \u0627\u0644\u0627\u0633\u062A\u062F\u0631\u0627\u0643 \u0628\u062F\u0648\u0646 \u0623\u0644\u0641" },
  { word: "\u0627\u0644\u0649", replacement: "\u0625\u0644\u0649", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0643\u0633\u0648\u0631\u0629 \u0641\u064A \u062D\u0631\u0641 \u0627\u0644\u062C\u0631" },
  { word: "\u0627\u0646", replacement: "\u0623\u0646", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0641\u062A\u0648\u062D\u0629" },
  { word: "\u0627\u0646\u0645\u0627", replacement: "\u0625\u0646\u0645\u0627", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0643\u0633\u0648\u0631\u0629 \u0641\u064A \u0623\u062F\u0627\u0629 \u0627\u0644\u062D\u0635\u0631" },
  { word: "\u0627\u0630\u0627", replacement: "\u0625\u0630\u0627", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0643\u0633\u0648\u0631\u0629 \u0641\u064A \u0638\u0631\u0641\u064A\u0629 \u0627\u0644\u0634\u0631\u0637" },
  { word: "\u0627\u0643\u062B\u0631", replacement: "\u0623\u0643\u062B\u0631", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0649 \u0648\u0632\u0646 \u0623\u0641\u0639\u0644" },
  { word: "\u0627\u0643\u0628\u0631", replacement: "\u0623\u0643\u0628\u0631", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0649 \u0648\u0632\u0646 \u0623\u0641\u0639\u0644" },
  { word: "\u0627\u0635\u063A\u0631", replacement: "\u0623\u0635\u063A\u0631", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0649 \u0648\u0632\u0646 \u0623\u0641\u0639\u0644" },
  { word: "\u0627\u0641\u0636\u0644", replacement: "\u0623\u0641\u0636\u0644", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0649 \u0648\u0632\u0646 \u0623\u0641\u0639\u0644" },
  { word: "\u0627\u0648\u0644", replacement: "\u0623\u0648\u0644", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0641\u062A\u0648\u062D\u0629" },
  { word: "\u0627\u062E\u0631", replacement: "\u0622\u062E\u0631", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0645\u062F \u0645\u0645\u062F\u0648\u062F\u0629" },
  { word: "\u0627\u0646\u0633\u0627\u0646", replacement: "\u0625\u0646\u0633\u0627\u0646", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0643\u0633\u0648\u0631\u0629" },
  { word: "\u0627\u062D\u0633\u0627\u0646", replacement: "\u0625\u062D\u0633\u0627\u0646", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0645\u0635\u062F\u0631 \u0631\u0628\u0627\u0639\u064A" },
  { word: "\u0627\u0628\u0631\u0627\u0647\u064A\u0645", replacement: "\u0625\u0628\u0631\u0627\u0647\u064A\u0645", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0645 \u0623\u0639\u062C\u0645\u064A" },
  { word: "\u0627\u0633\u0645\u0627\u0639\u064A\u0644", replacement: "\u0625\u0633\u0645\u0627\u0639\u064A\u0644", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0645 \u0623\u0639\u062C\u0645\u064A" },
  { word: "\u0627\u0633\u062D\u0627\u0642", replacement: "\u0625\u0633\u062D\u0627\u0642", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0639\u0644\u0645 \u0623\u0639\u062C\u0645\u064A" },
  { word: "\u0627\u064A\u0636\u0627", replacement: "\u0623\u064A\u0636\u0627\u064B", type: "spelling", explanation: "\u0647\u0645\u0632\u0629 \u0642\u0637\u0639 \u0648\u062A\u0646\u0648\u064A\u0646 \u0646\u0635\u0628" },
  { word: "\u0645\u062F\u0631\u0633\u0647", replacement: "\u0645\u062F\u0631\u0633\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629 \u062A\u0646\u0637\u0642 \u0647\u0627\u0621 \u0639\u0646\u062F \u0627\u0644\u0648\u0642\u0641 \u0648\u062A\u0627\u0621 \u0639\u0646\u062F \u0627\u0644\u0648\u0635\u0644" },
  { word: "\u0645\u0643\u062A\u0628\u0647", replacement: "\u0645\u0643\u062A\u0628\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u062C\u0627\u0645\u0639\u0647", replacement: "\u062C\u0627\u0645\u0639\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u062D\u064A\u0627\u0647", replacement: "\u062D\u064A\u0627\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0648\u062B\u064A\u0642\u0647", replacement: "\u0648\u062B\u064A\u0642\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0634\u0631\u0639\u064A\u0647", replacement: "\u0634\u0631\u0639\u064A\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0642\u0636\u0627\u0626\u064A\u0647", replacement: "\u0642\u0636\u0627\u0626\u064A\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0631\u0633\u0645\u064A\u0647", replacement: "\u0631\u0633\u0645\u064A\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u062C\u0645\u0647\u0648\u0631\u064A\u0647", replacement: "\u062C\u0645\u0647\u0648\u0631\u064A\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0627\u0644\u064A\u0645\u0646\u064A\u0647", replacement: "\u0627\u0644\u064A\u0645\u0646\u064A\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u062E\u0627\u0635\u0647", replacement: "\u062E\u0627\u0635\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0639\u0627\u0645\u0647", replacement: "\u0639\u0627\u0645\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0642\u0648\u0647", replacement: "\u0642\u0648\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0635\u0648\u0631\u0647", replacement: "\u0635\u0648\u0631\u0629", type: "spelling", explanation: "\u062A\u0627\u0621 \u0645\u0631\u0628\u0648\u0637\u0629" },
  { word: "\u0645\u0633\u062A\u0634\u0641\u064A", replacement: "\u0645\u0633\u062A\u0634\u0641\u0649", type: "spelling", explanation: "\u0623\u0644\u0641 \u0645\u0642\u0635\u0648\u0631\u0629 \u0641\u064A \u0646\u0647\u0627\u064A\u0629 \u0627\u0644\u0627\u0633\u0645 \u0627\u0644\u0645\u0642\u0635\u0648\u0631" },
  { word: "\u0641\u062A\u0648\u064A", replacement: "\u0641\u062A\u0648\u0649", type: "spelling", explanation: "\u0623\u0644\u0641 \u0645\u0642\u0635\u0648\u0631\u0629" },
  { word: "\u062F\u0639\u0627\u0648\u064A", replacement: "\u062F\u0639\u0627\u0648\u0649", type: "spelling", explanation: "\u0623\u0644\u0641 \u0645\u0642\u0635\u0648\u0631\u0629 \u0641\u064A \u062C\u0645\u0639 \u062F\u0639\u0648\u0649" }
];
function ruleBasedArabicProofread(text) {
  const corrections = [];
  let corrected = text;
  corrected = corrected.replace(/\s+([،؛:؟!.\)])/g, (match, p1) => {
    corrections.push({
      original: match,
      suggestion: p1,
      type: "punctuation",
      explanation: "\u0625\u0632\u0627\u0644\u0629 \u0627\u0644\u0645\u0633\u0627\u0641\u0629 \u0627\u0644\u0632\u0627\u0626\u062F\u0629 \u0642\u0628\u0644 \u0639\u0644\u0627\u0645\u0629 \u0627\u0644\u062A\u0631\u0642\u064A\u0645"
    });
    return p1;
  });
  for (const item of ARABIC_WORD_RULES) {
    const regex = new RegExp(`(^|[^\\p{L}\\p{N}_])(${item.word})([^\\p{L}\\p{N}_]|$)`, "gu");
    if (regex.test(corrected)) {
      corrections.push({
        original: item.word,
        suggestion: item.replacement,
        type: item.type,
        explanation: item.explanation
      });
      corrected = corrected.replace(
        new RegExp(`(^|[^\\p{L}\\p{N}_])(${item.word})([^\\p{L}\\p{N}_]|$)`, "gu"),
        `$1${item.replacement}$3`
      );
    }
  }
  return {
    originalText: text,
    correctedText: corrected,
    corrections,
    source: "rules"
  };
}
async function proofreadWithGemini(text) {
  const rawApiKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
  const apiKey = rawApiKey && rawApiKey !== "MY_GEMINI_API_KEY" ? rawApiKey : "";
  if (!apiKey) {
    return ruleBasedArabicProofread(text);
  }
  try {
    const ai = new import_genai.GoogleGenAI({
      apiKey,
      httpOptions: {
        headers: {
          "User-Agent": "aistudio-build"
        }
      }
    });
    const prompt = `\u0623\u0646\u062A \u0645\u062F\u0642\u0642 \u0644\u063A\u0648\u064A \u0648\u0625\u0645\u0644\u0627\u0626\u064A \u0639\u0631\u0628\u064A \u0645\u062D\u062A\u0631\u0641. \u0642\u0645 \u0628\u0641\u062D\u0635 \u0627\u0644\u0646\u0635 \u0627\u0644\u0639\u0631\u0628\u064A \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u062D\u062B\u0627\u064B \u0639\u0646 \u0623\u064A \u0623\u062E\u0637\u0627\u0621 \u0625\u0645\u0644\u0627\u0626\u064A\u0629\u060C \u0623\u062E\u0637\u0627\u0621 \u0627\u0644\u0647\u0645\u0632\u0627\u062A\u060C \u0627\u0644\u062A\u0627\u0621 \u0627\u0644\u0645\u0631\u0628\u0648\u0637\u0629 \u0648\u0627\u0644\u0645\u0641\u062A\u0648\u062D\u0629\u060C \u0623\u0648 \u0627\u0644\u0623\u062E\u0637\u0627\u0621 \u0627\u0644\u0646\u062D\u0648\u064A\u0629.
\u0623\u0639\u0637\u0646\u064A \u0627\u0644\u0646\u062A\u064A\u062C\u0629 \u0628\u0635\u064A\u063A\u0629 JSON \u062D\u0635\u0631\u0627\u064B \u062A\u062D\u062A\u0648\u064A \u0639\u0644\u0649:
1. "correctedText": \u0627\u0644\u0646\u0635 \u0643\u0627\u0645\u0644\u0627\u064B \u0628\u0639\u062F \u0627\u0644\u062A\u0635\u062D\u064A\u062D.
2. "corrections": \u0645\u0635\u0641\u0648\u0641\u0629 \u062A\u062D\u062A\u0648\u064A \u0639\u0644\u0649 \u0627\u0644\u0643\u0627\u0626\u0646\u0627\u062A \u0628\u0643\u0644 \u062A\u0635\u062D\u064A\u062D \u0628\u0627\u0644\u0634\u0643\u0644:
   [{"original": "\u0627\u0644\u0643\u0644\u0645\u0629 \u0627\u0644\u062E\u0627\u0637\u0626\u0629", "suggestion": "\u0627\u0644\u0643\u0644\u0645\u0629 \u0627\u0644\u0635\u062D\u064A\u062D\u0629", "type": "spelling"|"grammar"|"punctuation"|"style", "explanation": "\u0633\u0628\u0628 \u0627\u0644\u062A\u0635\u062D\u064A\u062D"}]

\u0627\u0644\u0646\u0635 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u062A\u062F\u0642\u064A\u0642\u0647:
"""
${text}
"""`;
    const response = await ai.models.generateContent({
      model: "gemini-4-hydrogen",
      contents: prompt,
      config: {
        responseMimeType: "application/json"
      }
    });
    const parsed = JSON.parse(response.text || "{}");
    return {
      originalText: text,
      correctedText: parsed.correctedText || text,
      corrections: parsed.corrections || [],
      source: "gemini"
    };
  } catch (err) {
    console.error("Gemini proofread error:", err);
    return ruleBasedArabicProofread(text);
  }
}

// server/aiAssetsService.ts
var import_genai2 = require("@google/genai");
var VALID_CATEGORIES = /* @__PURE__ */ new Set(["symbols", "shapes", "images", "backgrounds", "themes"]);
function sanitizeHtmlOrSvg(raw) {
  if (!raw || typeof raw !== "string") return void 0;
  return raw.replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, "").replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, "").replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, "").replace(/javascript:/gi, "").trim();
}
function getAiClient() {
  const rawApiKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
  const apiKey = rawApiKey && rawApiKey !== "MY_GEMINI_API_KEY" ? rawApiKey : "";
  if (!apiKey) {
    const err = new Error("\u0645\u0641\u062A\u0627\u062D Gemini API \u063A\u064A\u0631 \u0645\u0647\u064A\u0623. \u064A\u0631\u062C\u0649 \u0627\u0644\u062A\u062D\u0642\u0642 \u0645\u0646 Settings > Secrets.");
    err.statusCode = 503;
    throw err;
  }
  return new import_genai2.GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        "User-Agent": "aistudio-build"
      }
    }
  });
}
function getFallbackAssets(category, mode) {
  const allFallback = [
    {
      id: "fallback_symbol_1",
      category: "symbols",
      label: "\u0645\u064A\u0632\u0627\u0646 \u0627\u0644\u0639\u062F\u0627\u0644\u0629 (\u2696\uFE0F)",
      description: "\u0631\u0645\u0632 \u0627\u0644\u0639\u062F\u0627\u0644\u0629 \u0627\u0644\u0642\u0636\u0627\u0626\u064A \u0627\u0644\u0631\u0633\u0645\u064A \u0644\u0644\u0625\u062F\u0631\u0627\u062C \u0627\u0644\u0641\u0648\u0631\u064A \u0641\u064A \u0627\u0644\u0645\u0630\u0643\u0631\u0627\u062A.",
      htmlContent: '<span style="font-size:16pt; color:#1d4ed8; font-weight:bold;">\u2696\uFE0F</span>',
      badgeColor: "#2563eb",
      cellValue: "\u2696\uFE0F \u0639\u062F\u0627\u0644\u0629"
    },
    {
      id: "fallback_symbol_2",
      category: "symbols",
      label: "\u0645\u0627\u062F\u0629 \u0642\u0627\u0646\u0648\u0646\u064A\u0629 (\xA7)",
      description: "\u0631\u0645\u0632 \u0627\u0644\u0625\u0634\u0627\u0631\u0629 \u0625\u0644\u0649 \u0627\u0644\u0645\u0648\u0627\u062F \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0648\u0627\u0644\u0644\u0648\u0627\u0626\u062D \u0627\u0644\u062A\u0646\u0641\u064A\u0630\u064A\u0629.",
      htmlContent: '<span style="font-weight:bold; color:#b91c1c;">\u0627\u0644\u0645\u0627\u062F\u0629 (\xA7): </span>',
      badgeColor: "#dc2626",
      cellValue: "\u0627\u0644\u0645\u0627\u062F\u0629 (\xA7)"
    },
    {
      id: "fallback_shape_1",
      category: "shapes",
      label: "\u0635\u0646\u062F\u0648\u0642 \u062A\u0646\u0628\u064A\u0647 \u0642\u0627\u0646\u0648\u0646\u064A",
      description: "\u0635\u0646\u062F\u0648\u0642 \u0625\u0637\u0627\u0631 \u0645\u0644\u0648\u0646 \u0644\u0644\u062A\u0646\u0628\u064A\u0647\u0627\u062A \u0648\u0627\u0644\u0623\u062D\u0643\u0627\u0645 \u0627\u0644\u0642\u0636\u0627\u0626\u064A\u0629 \u0627\u0644\u0647\u0627\u0645\u0629.",
      htmlContent: '<div style="background:#eff6ff; border-right:4px solid #2563eb; padding:10px 14px; margin:10px 0; border-radius:4px; font-weight:bold; color:#1e40af;">\u062A\u0646\u0628\u064A\u0647 \u0642\u0636\u0627\u0626\u064A \u0647\u0627\u0645: \u064A\u064F\u0639\u062A\u0628\u0631 \u0647\u0630\u0627 \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0633\u0646\u062F\u0627\u064B \u062A\u0646\u0641\u064A\u0630\u064A\u0627\u064B \u0645\u0639\u062A\u0645\u062F\u0627\u064B.</div>',
      badgeColor: "#3b82f6",
      cellValue: "\u062A\u0646\u0628\u064A\u0647 \u0642\u0636\u0627\u0626\u064A",
      cellBg: "#eff6ff",
      cellColor: "#1e40af"
    },
    {
      id: "fallback_image_1",
      category: "images",
      label: "\u062E\u062A\u0645 \u0634\u0639\u0627\u0631 \u0627\u0644\u0639\u062F\u0627\u0644\u0629 SVG",
      description: "\u0634\u0639\u0627\u0631 \u0631\u0633\u0645 \u062A\u0648\u0636\u064A\u062D\u064A \u0639\u062F\u0644\u064A \u0628\u0635\u064A\u063A\u0629 SVG \u0639\u0627\u0644\u064A\u0629 \u0627\u0644\u062F\u0642\u0629.",
      svgMarkup: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100"><rect width="200" height="100" rx="8" fill="#1e3a8a"/><text x="100" y="45" font-family="serif" font-size="16" fill="#ffffff" text-anchor="middle" font-weight="bold">\u0645\u062D\u0643\u0645\u0629 \u0627\u0644\u0627\u0633\u062A\u0626\u0646\u0627\u0641</text><text x="100" y="72" font-family="sans-serif" font-size="11" fill="#93c5fd" text-anchor="middle">\u0627\u0644\u062C\u0645\u0647\u0648\u0631\u064A\u0629 \u0627\u0644\u064A\u0645\u0646\u064A\u0629 - \u0627\u0644\u062F\u0627\u0626\u0631\u0629 \u0627\u0644\u0642\u0636\u0627\u0626\u064A\u0629</text></svg>',
      badgeColor: "#1d4ed8"
    },
    {
      id: "fallback_bg_1",
      category: "backgrounds",
      label: "\u062E\u0644\u0641\u064A\u0629 \u0643\u0631\u064A\u0645\u064A \u0645\u0633\u062A\u0646\u062F\u0627\u062A",
      description: "\u062E\u0644\u0641\u064A\u0629 \u0635\u0641\u062D\u0629 \u0647\u0627\u062F\u0626\u0629 \u0648\u0645\u0631\u064A\u062D\u0629 \u0644\u0644\u0639\u064A\u0646 \u0644\u0644\u0645\u0633\u062A\u0646\u062F\u0627\u062A \u0627\u0644\u0631\u0633\u0645\u064A\u0629.",
      pageBgColor: "#fdfbf7",
      watermarkText: "\u0633\u0646\u062F \u0631\u0633\u0645\u064A \u0645\u0639\u062A\u0645\u062F",
      badgeColor: "#d97706",
      cellBg: "#fdfbf7"
    },
    {
      id: "fallback_theme_1",
      category: "themes",
      label: "\u0633\u0645\u0629 \u0627\u0644\u0645\u062D\u0627\u0643\u0645 \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629",
      description: "\u062E\u0637 \u0623\u0645\u064A\u0631\u064A \u0623\u0635\u064A\u0644 \u0645\u0639 \u0623\u0632\u0631\u0642 \u0645\u0644\u0643\u064A \u0648\u0625\u0637\u0627\u0631 \u0642\u0636\u0627\u0626\u064A \u0631\u0633\u0645\u064A.",
      fontFamily: "'Amiri', serif",
      themeColor: "#1e3a8a",
      pageBgColor: "#ffffff",
      borderStyle: "court",
      badgeColor: "#1e3a8a",
      cellBg: "#1e3a8a",
      cellColor: "#ffffff"
    }
  ];
  if (category === "all") {
    return allFallback;
  }
  return allFallback.filter((a) => a.category === category);
}
async function withRetry(fn, maxAttempts = 2) {
  let lastError;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      return await fn();
    } catch (err) {
      lastError = err;
      const status = err?.status || err?.statusCode || 0;
      const isRetryable = status === 429 || status >= 500 || status === 0;
      if (!isRetryable || attempt === maxAttempts) {
        throw err;
      }
      await new Promise((r) => setTimeout(r, 400 * attempt));
    }
  }
  throw lastError;
}
async function generateAiAssets(params) {
  const category = params.category || "all";
  const mode = params.mode === "excel" ? "excel" : "word";
  try {
    const ai = getAiClient();
    const contextSnippet = (params.contextText || "").trim().slice(0, 600);
    const customPrompt = (params.prompt || "").trim().slice(0, 300);
    const categoryFocus = category === "all" ? "\u0648\u0644\u0651\u062F \u0645\u062C\u0645\u0648\u0639\u0629 \u0645\u062A\u0648\u0627\u0632\u0646\u0629 \u0645\u0643\u0648\u0646\u0629 \u0645\u0646 6 \u0639\u0646\u0627\u0635\u0631 \u062A\u063A\u0637\u064A: \u0627\u0644\u0631\u0645\u0648\u0632 \u0627\u0644\u0642\u0636\u0627\u0626\u064A\u0629 (symbols)\u060C \u0627\u0644\u0623\u0634\u0643\u0627\u0644 \u0627\u0644\u0630\u0643\u064A\u0629 \u0627\u0644\u062A\u0648\u0636\u064A\u062D\u064A\u0629 (shapes)\u060C \u0627\u0644\u0635\u0648\u0631 \u0648\u0627\u0644\u0634\u0627\u0631\u0627\u062A \u0627\u0644\u0631\u0633\u0648\u0645\u064A\u0629 SVG (images)\u060C \u062E\u0644\u0641\u064A\u0627\u062A \u0627\u0644\u0635\u0641\u062D\u0627\u062A \u0627\u0644\u0647\u0627\u062F\u0626\u0629 (backgrounds)\u060C \u0648\u0627\u0644\u0633\u0645\u0627\u062A \u0648\u0627\u0644\u0623\u0646\u0645\u0627\u0637 \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0627\u0644\u0645\u062A\u0643\u0627\u0645\u0644\u0629 (themes)." : `\u0648\u0644\u0651\u062F 5 \u0639\u0646\u0627\u0635\u0631 \u0645\u062A\u0646\u0648\u0639\u0629 \u0648\u0645\u0628\u062A\u0643\u0631\u0629 \u062D\u0635\u0631\u0627\u064B \u0645\u0646 \u0641\u0626\u0629 (${category}).`;
    const modeHint = mode === "excel" ? "\u0627\u0644\u0633\u064A\u0627\u0642 \u0627\u0644\u062D\u0627\u0644\u064A \u0647\u0648 \u0645\u0639\u0627\u0644\u062C \u062C\u062F\u0627\u0648\u0644 \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A (Excel). \u0644\u0644\u0631\u0645\u0648\u0632 \u0648\u0627\u0644\u0623\u0634\u0643\u0627\u0644 \u0642\u062F\u0651\u0645 \u0646\u0635\u0648\u0635\u0627\u064B \u0623\u0648 \u0634\u0627\u0631\u0627\u062A \u062E\u0644\u0648\u064A\u0629 \u0648\u0627\u0636\u062D\u0629 \u0641\u064A cellValue/cellBg/cellColor\u060C \u0648\u0644\u0644\u0635\u0648\u0631 \u0642\u062F\u0651\u0645 svgMarkup \u0631\u0633\u0648\u0645\u064A \u0648\u0627\u0636\u062D\u060C \u0648\u0644\u0644\u0633\u0645\u0627\u062A \u0642\u062F\u0651\u0645 \u0623\u0644\u0648\u0627\u0646 \u062E\u0644\u0627\u064A\u0627 \u0648\u0631\u0624\u0648\u0633 \u062C\u062F\u0627\u0648\u0644 \u0627\u062D\u062A\u0631\u0627\u0641\u064A\u0629." : "\u0627\u0644\u0633\u064A\u0627\u0642 \u0627\u0644\u062D\u0627\u0644\u064A \u0647\u0648 \u0645\u062D\u0631\u0631 \u0627\u0644\u0645\u0633\u062A\u0646\u062F\u0627\u062A \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0648\u0627\u0644\u0625\u062F\u0627\u0631\u064A\u0629 (Word). \u0627\u062C\u0639\u0644 htmlContent \u0645\u062A\u0648\u0627\u0641\u0642\u0627\u064B \u0645\u0639 RTL \u0648contentEditable \u0648\u0628\u0623\u0644\u0648\u0627\u0646 \u0648\u0627\u0636\u062D\u0629 \u0648\u062E\u0637\u0648\u0637 \u0639\u0631\u0628\u064A\u0629 \u0623\u0646\u064A\u0642\u0629 \u0628\u062F\u0648\u0646 <script>.";
    const userPrompt = `
${categoryFocus}
${modeHint}
${contextSnippet ? `
\u0645\u0642\u062A\u0637\u0641 \u0645\u0646 \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0627\u0644\u062D\u0627\u0644\u064A \u0644\u0644\u0627\u0633\u062A\u0644\u0647\u0627\u0645:
"""${contextSnippet}"""` : ""}
${customPrompt ? `
\u0637\u0644\u0628 \u0627\u0644\u0645\u0633\u062A\u062E\u062F\u0645 \u0627\u0644\u0645\u062D\u062F\u062F: "${customPrompt}"` : ""}

\u062A\u0623\u0643\u062F \u0645\u0646:
1. \u0643\u062A\u0627\u0628\u0629 label \u0642\u0635\u064A\u0631\u0627\u064B \u0648\u0645\u0628\u0627\u0634\u0631\u0627\u064B \u0628\u0627\u0644\u0639\u0631\u0628\u064A\u0629 (2 \u0625\u0644\u0649 4 \u0643\u0644\u0645\u0627\u062A) \u0644\u064A\u0646\u0627\u0633\u0628 \u0627\u0644\u0639\u0631\u0636 \u0643\u0632\u0631 \u0633\u0631\u064A\u0639 \u0641\u064A \u0627\u0644\u0633\u0637\u0631 \u0627\u0644\u062B\u0627\u0646\u064A \u0645\u0646 \u0634\u0631\u064A\u0637 \u0627\u0644\u0625\u062F\u0631\u0627\u062C.
2. \u0644\u0641\u0626\u0629 "symbols": \u0648\u0641\u0651\u0631 htmlContent \u064A\u062D\u062A\u0648\u064A \u0631\u0645\u0632\u0627\u064B \u0642\u0636\u0627\u0626\u064A\u0627\u064B \u0623\u0648 \u062E\u062A\u0645\u0627\u064B \u0631\u0633\u0645\u064A\u0627\u064B \u0623\u0648 \u0645\u0627\u062F\u0629 \u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0628\u062A\u0635\u0645\u064A\u0645 CSS \u0645\u0636\u0645\u0646 (inline style) \u0623\u0646\u064A\u0642\u060C \u0648\u0643\u0630\u0644\u0643 cellValue \u0645\u062E\u062A\u0635\u0631 \u0639\u0646\u062F \u0627\u0644\u062D\u0627\u062C\u0629.
3. \u0644\u0641\u0626\u0629 "shapes": \u0648\u0641\u0651\u0631 htmlContent \u064A\u062D\u062A\u0648\u064A \u0634\u0643\u0644\u0627\u064B \u0630\u0643\u064A\u0627\u064B \u0623\u0648 \u0645\u062E\u0637\u0637\u0627\u064B \u0627\u0646\u0633\u064A\u0627\u0628\u064A\u0627\u064B \u0623\u0648 \u0635\u0646\u062F\u0648\u0642 \u0645\u0631\u0627\u062D\u0644/\u062A\u0646\u0628\u064A\u0647 RTL \u0645\u0631\u0633\u0648\u0645\u0627\u064B \u0628\u0640 HTML/SVG \u0627\u0644\u0646\u0638\u064A\u0641.
4. \u0644\u0641\u0626\u0629 "images": \u0648\u0641\u0651\u0631 svgMarkup \u0645\u062A\u0643\u0627\u0645\u0644\u0627\u064B (<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 120" ...>...</svg>) \u0644\u0634\u0627\u0631\u0629 \u0623\u0648 \u062E\u062A\u0645 \u0639\u062F\u0644\u064A \u0623\u0648 \u0631\u0633\u0645 \u062A\u0648\u0636\u064A\u062D\u064A \u0627\u062D\u062A\u0631\u0627\u0641\u064A.
5. \u0644\u0641\u0626\u0629 "backgrounds": \u0648\u0641\u0651\u0631 pageBgColor (\u0643\u0648\u062F HEX \u0647\u0627\u062F\u0626 \u0645\u0646\u0627\u0633\u0628 \u0644\u0644\u0642\u0631\u0627\u0621\u0629 \u0648\u0627\u0644\u0637\u0628\u0627\u0639\u0629) \u0648watermarkText \u0627\u062E\u062A\u064A\u0627\u0631\u064A.
6. \u0644\u0641\u0626\u0629 "themes": \u0648\u0641\u0651\u0631 themeColor \u0648pageBgColor \u0648fontFamily (\u0645\u062B\u0644 "'Amiri', serif" \u0623\u0648 "'Cairo', sans-serif" \u0623\u0648 "'Traditional Arabic', serif" \u0623\u0648 "'Tajawal', sans-serif") \u0648borderStyle ('court' | 'royal' | 'gold' | '1px solid #2b579a' | 'none')\u060C \u0648\u0643\u0630\u0644\u0643 cellBg \u0648cellColor \u0644\u062A\u0646\u0633\u064A\u0642 \u062E\u0644\u0627\u064A\u0627 \u0625\u0643\u0633\u0644.
`.trim();
    const response = await withRetry(
      () => ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: userPrompt,
        config: {
          thinkingConfig: { thinkingLevel: import_genai2.ThinkingLevel.LOW },
          systemInstruction: "\u0623\u0646\u062A \u0645\u062D\u0631\u0643 \u0630\u0643\u0627\u0621 \u0627\u0635\u0637\u0646\u0627\u0639\u064A \u0644\u062A\u0635\u0645\u064A\u0645 \u0627\u0644\u0645\u0633\u062A\u0646\u062F\u0627\u062A \u0627\u0644\u0639\u0631\u0628\u064A\u0629 \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0648\u0627\u0644\u0625\u062F\u0627\u0631\u064A\u0629 \u0648\u062C\u062F\u0627\u0648\u0644 \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u0627\u062D\u062A\u0631\u0627\u0641\u064A\u0629. \u0623\u0631\u062C\u0639 JSON \u0645\u0637\u0627\u0628\u0642\u0627\u064B \u062A\u0645\u0627\u0645\u0627\u064B \u0644\u0644\u0645\u062E\u0637\u0637 \u0627\u0644\u0645\u062D\u062F\u062F \u062F\u0648\u0646 \u0623\u064A \u0646\u0635\u0648\u0635 \u062E\u0627\u0631\u062C JSON.",
          responseMimeType: "application/json",
          responseSchema: {
            type: import_genai2.Type.OBJECT,
            properties: {
              assets: {
                type: import_genai2.Type.ARRAY,
                items: {
                  type: import_genai2.Type.OBJECT,
                  properties: {
                    id: { type: import_genai2.Type.STRING },
                    category: { type: import_genai2.Type.STRING },
                    label: { type: import_genai2.Type.STRING },
                    description: { type: import_genai2.Type.STRING },
                    htmlContent: { type: import_genai2.Type.STRING },
                    svgMarkup: { type: import_genai2.Type.STRING },
                    pageBgColor: { type: import_genai2.Type.STRING },
                    themeColor: { type: import_genai2.Type.STRING },
                    fontFamily: { type: import_genai2.Type.STRING },
                    borderStyle: { type: import_genai2.Type.STRING },
                    watermarkText: { type: import_genai2.Type.STRING },
                    badgeColor: { type: import_genai2.Type.STRING },
                    cellValue: { type: import_genai2.Type.STRING },
                    cellBg: { type: import_genai2.Type.STRING },
                    cellColor: { type: import_genai2.Type.STRING }
                  },
                  required: ["id", "category", "label", "description", "badgeColor"]
                }
              }
            },
            required: ["assets"]
          }
        }
      })
    );
    const rawText = (response.text || "").trim();
    const parsed = JSON.parse(rawText || '{"assets":[]}');
    const list = Array.isArray(parsed?.assets) ? parsed.assets : [];
    if (list.length === 0) {
      return getFallbackAssets(category, mode);
    }
    return list.map((item, idx) => {
      const safeCategory = VALID_CATEGORIES.has(item?.category) ? item.category : category !== "all" ? category : "symbols";
      return {
        id: String(item?.id || `ai_asset_${Date.now()}_${idx}`),
        category: safeCategory,
        label: String(item?.label || `\u0645\u064A\u0632\u0629 \u0630\u0643\u064A\u0629 ${idx + 1}`).slice(0, 42),
        description: String(item?.description || "").slice(0, 140),
        htmlContent: sanitizeHtmlOrSvg(item?.htmlContent),
        svgMarkup: sanitizeHtmlOrSvg(item?.svgMarkup),
        pageBgColor: typeof item?.pageBgColor === "string" ? item.pageBgColor : void 0,
        themeColor: typeof item?.themeColor === "string" ? item.themeColor : void 0,
        fontFamily: typeof item?.fontFamily === "string" ? item.fontFamily : void 0,
        borderStyle: typeof item?.borderStyle === "string" ? item.borderStyle : void 0,
        watermarkText: typeof item?.watermarkText === "string" ? item.watermarkText : void 0,
        badgeColor: typeof item?.badgeColor === "string" && item.badgeColor ? item.badgeColor : "#4f46e5",
        cellValue: typeof item?.cellValue === "string" ? item.cellValue : void 0,
        cellBg: typeof item?.cellBg === "string" ? item.cellBg : void 0,
        cellColor: typeof item?.cellColor === "string" ? item.cellColor : void 0
      };
    });
  } catch (err) {
    console.warn("AI Assets generation fallback to built-in legal/excel assets:", err?.message || err);
    return getFallbackAssets(category, mode);
  }
}

// server/pdfOcrService.ts
var import_genai3 = require("@google/genai");
var PdfOcrServiceError = class extends Error {
  constructor(message, statusCode = 500) {
    super(message);
    this.statusCode = statusCode;
  }
};
function isPdfOcrAiConfigured() {
  const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
  return Boolean(rawKey && rawKey !== "MY_GEMINI_API_KEY");
}
function getGenAiClient() {
  const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
  const apiKey = rawKey && rawKey !== "MY_GEMINI_API_KEY" ? rawKey : "";
  if (!apiKey) {
    throw new PdfOcrServiceError(
      "\u0645\u0641\u062A\u0627\u062D Gemini API \u063A\u064A\u0631 \u0645\u0647\u064A\u0623 \u0641\u064A \u0627\u0644\u062E\u0627\u062F\u0645 \u0644\u0642\u0631\u0627\u0621\u0629 \u0635\u0641\u062D\u0627\u062A PDF \u0628\u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A. \u064A\u0631\u062C\u0649 \u0625\u0636\u0627\u0641\u0629 GEMINI_API_KEY \u0641\u064A \u0644\u0648\u062D\u0629 Settings > Secrets.",
      503
    );
  }
  return new import_genai3.GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        "User-Agent": "aistudio-build"
      }
    }
  });
}
function stripDataUrlPrefix(base64OrDataUrl) {
  const match = base64OrDataUrl.match(/^data:([^;]+);base64,(.+)$/s);
  if (match) {
    return {
      mimeType: match[1] || "image/jpeg",
      data: match[2].trim()
    };
  }
  return {
    mimeType: "image/jpeg",
    data: base64OrDataUrl.trim()
  };
}
function sanitizeOcrHtmlFragment(html) {
  if (!html) return "";
  return html.replace(/^```html\s*/i, "").replace(/^```\s*/i, "").replace(/```\s*$/i, "").replace(/<\/?(?:html|head|body)\b[^>]*>/gi, "").replace(/<hr\b[^>]*\/?>/gi, "").replace(/<(?:p|div|span)\b[^>]*>\s*(?:صفحة|الصفحة|Page)\s*[\d\u0660-\u0669]+\s*(?:من|of|\/)\s*[\d\u0660-\u0669]+\s*<\/(?:p|div|span)>/gi, "").replace(/<p[^>]*>\s*(?:<br\s*\/?>|&nbsp;|\s)*<\/p>/gi, "").replace(/\u00AD/g, "").replace(/[ \t]{2,}/g, " ").trim();
}
async function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
function buildOcrPromptText() {
  return `\u0623\u0646\u062A \u062E\u0628\u064A\u0631 \u0645\u062A\u062E\u0635\u0635 \u0641\u064A \u0627\u0644\u0631\u0642\u0645\u0646\u0629 \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0648\u0627\u0644\u0625\u062F\u0627\u0631\u064A\u0629 \u0648\u0627\u0633\u062A\u062E\u0631\u0627\u062C \u0627\u0644\u0646\u0635\u0648\u0635 \u0627\u0644\u0639\u0631\u0628\u064A\u0629 \u0648\u0627\u0644\u0625\u0646\u062C\u0644\u064A\u0632\u064A\u0629 \u0645\u0646 \u0635\u0648\u0631 \u0635\u0641\u062D\u0627\u062A \u0645\u0633\u062A\u0646\u062F\u0627\u062A PDF (\u0628\u0645\u0627 \u0641\u064A \u0630\u0644\u0643 \u0627\u0644\u0645\u0633\u062A\u0646\u062F\u0627\u062A \u0627\u0644\u0645\u0635\u062F\u0651\u0631\u0629 \u0633\u0627\u0628\u0642\u0627\u064B \u0645\u0646 \u0645\u062D\u0631\u0631 \u0645\u0633\u062A\u0646\u062F\u0627\u062A \u0639\u0631\u0628\u064A \u0628\u062E\u0644\u0641\u064A\u0627\u062A \u0648\u0631\u0642\u064A\u0629 \u0645\u0633\u0637\u0651\u0631\u0629 \u0623\u0648 \u0645\u0632\u062E\u0631\u0641\u0629) \u0628\u062F\u0642\u0629 \u062A\u0627\u0645\u0629 100%.

\u0627\u0644\u0645\u0637\u0644\u0648\u0628:
\u0627\u0633\u062A\u062E\u0631\u062C \u0643\u0627\u0645\u0644 \u0627\u0644\u0646\u0635 \u0627\u0644\u0638\u0627\u0647\u0631 \u0641\u064A \u0643\u0644 \u0635\u0648\u0631\u0629 \u0635\u0641\u062D\u0629 \u0623\u0639\u0644\u0627\u0647 \u062D\u0631\u0641\u064A\u0627\u064B \u0648\u0628\u0646\u0641\u0633 \u0627\u0644\u062A\u0631\u062A\u064A\u0628 \u0627\u0644\u062F\u0642\u064A\u0642 \u0644\u0644\u0642\u0631\u0627\u0621\u0629 (\u0645\u0646 \u0627\u0644\u064A\u0645\u064A\u0646 \u0625\u0644\u0649 \u0627\u0644\u064A\u0633\u0627\u0631 \u0644\u0644\u0646\u0635\u0648\u0635 \u0627\u0644\u0639\u0631\u0628\u064A\u0629\u060C \u0648\u0645\u0646 \u0627\u0644\u064A\u0633\u0627\u0631 \u0625\u0644\u0649 \u0627\u0644\u064A\u0645\u064A\u0646 \u0644\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0627\u0644\u062A\u0648\u0627\u0631\u064A\u062E \u0648\u0627\u0644\u0631\u0645\u0648\u0632 \u062D\u0633\u0628 \u0633\u064A\u0627\u0642\u0647\u0627 \u0627\u0644\u0635\u062D\u064A\u062D).

\u0642\u0648\u0627\u0639\u062F \u0635\u0627\u0631\u0645\u0629 \u062C\u062F\u0627\u064B:
1. \u0644\u0627 \u062A\u0644\u062E\u0651\u0635\u060C \u0648\u0644\u0627 \u062A\u062D\u0630\u0641\u060C \u0648\u0644\u0627 \u062A\u062E\u0645\u0651\u0646\u060C \u0648\u0644\u0627 \u062A\u063A\u064A\u0651\u0631 \u0623\u064A \u0643\u0644\u0645\u0629 \u0623\u0648 \u0627\u0633\u0645 \u0623\u0648 \u0631\u0642\u0645 \u0623\u0648 \u062A\u0627\u0631\u064A\u062E \u0623\u0648 \u0639\u0644\u0627\u0645\u0629 \u062A\u0631\u0642\u064A\u0645. \u0627\u0642\u0631\u0623 \u0627\u0644\u062A\u0648\u0627\u0631\u064A\u062E \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0628\u062F\u0642\u0629 \u0628\u0627\u0644\u063A\u0629 (\u0645\u062B\u0644 1442\u0647\u0640 \u0623\u0648 2026/10/25\u0645 \u0623\u0648 \u0623\u0631\u0642\u0627\u0645 \u0627\u0644\u0642\u0636\u0627\u064A\u0627 \u0648\u0627\u0644\u0628\u0646\u0648\u062F).
2. \u0639\u0646\u062F \u0648\u062C\u0648\u062F \u0631\u0642\u0645 \u0645\u0627\u0644\u064A \u0623\u0648 \u0639\u062F\u062F\u064A \u0645\u0634\u0648\u0651\u0634 \u0623\u0648 \u0645\u062A\u062F\u0627\u062E\u0644 \u0628\u0635\u0631\u064A\u0627\u064B (\u0645\u062B\u0644 \u062A\u062F\u0627\u062E\u0644 \u0631\u0642\u0645 \u0641\u0648\u0642 \u0631\u0642\u0645)\u060C \u062A\u062D\u0642\u0651\u0642 \u0645\u0646\u0647 \u0628\u062F\u0642\u0629 \u0645\u0642\u0627\u0628\u0644 \u0627\u0644\u062A\u0641\u0642\u064A\u0637 \u0627\u0644\u0645\u0643\u062A\u0648\u0628 \u0628\u0627\u0644\u0643\u0644\u0645\u0627\u062A \u0627\u0644\u0645\u062C\u0627\u0648\u0631\u0629 \u0644\u0647 \u0645\u0628\u0627\u0634\u0631\u0629\u064B (\u0645\u062B\u0644 "\u062B\u0644\u0627\u062B\u0629 \u0645\u0644\u0627\u064A\u064A\u0646 \u0648\u062E\u0645\u0633\u0645\u0627\u0626\u0629 \u0623\u0644\u0641" = 3,500,000) \u062F\u0648\u0646 \u062A\u063A\u064A\u064A\u0631 \u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0627\u0644\u0648\u0627\u0636\u062D\u0629.
3. \u062A\u062C\u0627\u0647\u0644 \u062A\u0645\u0627\u0645\u0627\u064B \u0627\u0644\u062E\u0637\u0648\u0637 \u0627\u0644\u0623\u0641\u0642\u064A\u0629 \u0627\u0644\u0632\u0631\u0642\u0627\u0621/\u0627\u0644\u0631\u0645\u0627\u062F\u064A\u0629 \u0627\u0644\u062E\u0627\u0635\u0629 \u0628\u062E\u0644\u0641\u064A\u0629 \u0627\u0644\u0648\u0631\u0642 \u0627\u0644\u0645\u0633\u0637\u0651\u0631 (\u0644\u0627 \u062A\u0643\u062A\u0628 <hr> \u0648\u0644\u0627 \u0634\u0631\u0637\u0627\u062A \u0633\u0641\u0644\u064A\u0629 \u0648\u0644\u0627 \u062E\u0637\u0648\u0637 \u0634\u0637\u0628).
4. \u062A\u062C\u0627\u0647\u0644 \u062A\u0645\u0627\u0645\u0627\u064B \u0634\u0627\u0631\u0627\u062A \u0623\u0631\u0642\u0627\u0645 \u0627\u0644\u0635\u0641\u062D\u0627\u062A \u0641\u064A \u062A\u0630\u064A\u064A\u0644 \u0627\u0644\u0635\u0641\u062D\u0629 \u0627\u0644\u0645\u0635\u062F\u0651\u0631\u0629 \u0645\u062B\u0644 (\u0635\u0641\u062D\u0629 1 \u0645\u0646 7) \u0623\u0648 (Page 1 of 7) \u062D\u062A\u0649 \u0644\u0627 \u062A\u062E\u062A\u0644\u0637 \u0628\u0646\u0635 \u0627\u0644\u0641\u0642\u0631\u0627\u062A.
5. \u0623\u062E\u0631\u062C \u0645\u062D\u062A\u0648\u0649 \u0643\u0644 \u0635\u0641\u062D\u0629 \u0628\u0635\u064A\u063A\u0629 HTML \u0646\u0638\u064A\u0641\u0629 \u0648\u062C\u0627\u0647\u0632\u0629 \u0644\u0644\u062A\u062D\u0631\u064A\u0631 \u0627\u0644\u0645\u0628\u0627\u0634\u0631 \u062F\u0627\u062E\u0644 \u0645\u062D\u0631\u0631 \u0645\u0633\u062A\u0646\u062F\u0627\u062A A4:
   - \u0627\u0644\u0628\u0633\u0645\u0644\u0629 \u0641\u064A \u0623\u0639\u0644\u0649 \u0627\u0644\u0635\u0641\u062D\u0629 (\u0645\u062B\u0644: \u0628\u0633\u0645 \u0627\u0644\u0644\u0647 \u0627\u0644\u0631\u062D\u0645\u0646 \u0627\u0644\u0631\u062D\u064A\u0645) \u0623\u0648 \u0627\u0644\u062E\u0627\u062A\u0645\u0629 (\u0645\u062B\u0644: \u0648\u0627\u0644\u0644\u0647 \u0648\u0644\u064A \u0627\u0644\u062A\u0648\u0641\u064A\u0642): <p dir="rtl" data-align-mode="center" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: center; font-weight: 700;">...</p>.
   - \u0625\u0630\u0627 \u0643\u0627\u0646 \u0633\u0637\u0631 \u0627\u0644\u0645\u062E\u0627\u0637\u0628\u0629 \u064A\u062D\u062A\u0648\u064A \u0639\u0644\u0649 \u0639\u0628\u0627\u0631\u0629 \u064A\u0645\u064A\u0646\u0627\u064B (\u0645\u062B\u0644: \u0641\u0636\u064A\u0644\u0629 \u0627\u0644\u0642\u0627\u0636\u064A / ...) \u0648\u0639\u0628\u0627\u0631\u0629 \u062F\u0639\u0627\u0626\u064A\u0629 \u064A\u0633\u0627\u0631\u0627\u064B \u0641\u064A \u0646\u0641\u0633 \u0627\u0644\u0633\u0637\u0631 (\u0645\u062B\u0644: \u062D\u0641\u0638\u0643\u0645 \u0627\u0644\u0644\u0647 \u0648\u0631\u0639\u0627\u0643\u0645)\u060C \u0636\u0639\u0647\u0645\u0627 \u0641\u064A \u062C\u062F\u0648\u0644 \u0628\u0644\u0627 \u062D\u062F\u0648\u062F: <table dir="rtl" style="width: 100%; border: none; border-collapse: collapse;"><tbody><tr><td style="border: none; text-align: right; font-weight: 600;">...</td><td style="border: none; text-align: left; font-weight: 600; white-space: nowrap;">...</td></tr></tbody></table>.
   - \u0627\u0644\u0639\u0646\u0627\u0648\u064A\u0646 \u0627\u0644\u0631\u0626\u064A\u0633\u064A\u0629 \u0648\u0627\u0644\u0641\u0631\u0639\u064A\u0629 \u0628\u0623\u062D\u062C\u0627\u0645\u0647\u0627 \u0627\u0644\u0646\u0633\u0628\u064A\u0629 \u0627\u0644\u062F\u0642\u064A\u0642\u0629 \u0648\u0623\u0644\u0648\u0627\u0646\u0647\u0627 \u0627\u0644\u0648\u0627\u0636\u062D\u0629 \u0639\u0646\u062F \u062A\u0645\u064A\u0651\u0632\u0647\u0627 (\u0645\u062B\u0644 \u0627\u0644\u0623\u0632\u0631\u0642 \u0627\u0644\u062F\u0627\u0643\u0646 \u0623\u0648 \u0627\u0644\u0628\u0646\u064A \u0623\u0648 \u0627\u0644\u0639\u0646\u0651\u0627\u0628\u064A): <h1>/<h2>/<h3> \u0645\u0639 dir="rtl" \u0648 style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: (right|center); font-size: ...pt; color: #...;" \u0648<strong>.
   - \u0627\u0644\u0641\u0642\u0631\u0627\u062A \u0627\u0644\u0646\u0635\u064A\u0629 \u0627\u0644\u0645\u062A\u0635\u0644\u0629: <p dir="rtl" style="direction: rtl; unicode-bidi: plaintext; letter-spacing: 0px; text-align: right;">...</p> (\u0627\u062F\u0645\u062C \u0643\u0627\u0641\u0629 \u0627\u0644\u0623\u0633\u0637\u0631 \u0627\u0644\u0645\u0644\u062A\u0641\u0629 \u0644\u0646\u0641\u0633 \u0627\u0644\u0641\u0642\u0631\u0629 \u0641\u064A \u0648\u0633\u0645 <p> \u0648\u0627\u062D\u062F \u0645\u062A\u0635\u0644\u060C \u0648\u0644\u0627 \u062A\u062C\u0639\u0644 \u0627\u0644\u0643\u0644\u0645\u0627\u062A \u0627\u0644\u0645\u0641\u0631\u062F\u0629 \u0623\u0648 \u062D\u0631\u0648\u0641 \u0627\u0644\u062C\u0631 \u0641\u0642\u0631\u0627\u062A \u0645\u0646\u0641\u0635\u0644\u0629\u060C \u0648\u0644\u0627 \u062A\u0633\u062A\u062E\u062F\u0645 text-align: justify \u0623\u0628\u062F\u0627\u064B).
   - \u062D\u0627\u0641\u0638 \u0639\u0644\u0649 \u0627\u0644\u062A\u0645\u064A\u064A\u0632 \u0627\u0644\u0639\u0631\u064A\u0636 (<strong>) \u0648\u0627\u0644\u0623\u0644\u0648\u0627\u0646 \u0627\u0644\u0628\u0627\u0631\u0632\u0629 \u0644\u0644\u0639\u0628\u0627\u0631\u0627\u062A \u0627\u0644\u062A\u0645\u0647\u064A\u062F\u064A\u0629 \u0648\u0627\u0644\u0639\u0646\u0627\u0648\u064A\u0646 \u0627\u0644\u0641\u0631\u0639\u064A\u0629 \u062F\u0627\u062E\u0644 \u0627\u0644\u0641\u0642\u0631\u0627\u062A \u062F\u0648\u0646 \u0627\u0644\u0645\u0628\u0627\u0644\u063A\u0629.
   - \u0627\u0644\u0628\u0646\u0648\u062F \u0648\u0627\u0644\u0642\u0648\u0627\u0626\u0645: \u062D\u0627\u0641\u0638 \u0639\u0644\u0649 \u062A\u0633\u0644\u0633\u0644 \u0627\u0644\u0628\u0646\u0648\u062F \u0627\u0644\u0631\u0626\u064A\u0633\u064A\u0629 \u0648\u0627\u0644\u0641\u0631\u0639\u064A\u0629 \u0643\u0645\u0627 \u0641\u064A \u0627\u0644\u0623\u0635\u0644 (\u0623\u0648\u0644\u0627\u064B:\u060C \u062B\u0627\u0646\u064A\u0627\u064B:\u060C 1 -\u060C 2 -\u060C \u0661 .\u060C \u0662 .\u060C \u2022) \u0641\u064A \u0641\u0642\u0631\u0627\u062A \u0645\u0633\u062A\u0642\u0644\u0629 \u0648\u0627\u0636\u062D\u0629 \u0623\u0648 \u0642\u0648\u0627\u0626\u0645 (<ol>/<ul>) \u062F\u0648\u0646 \u062F\u0645\u062C \u0628\u0646\u062F\u064A\u0646 \u0645\u0639\u0627\u064B \u0623\u0648 \u062A\u062D\u0648\u064A\u0644 \u0627\u0644\u0628\u0646\u0648\u062F \u0627\u0644\u0631\u0626\u064A\u0633\u064A\u0629 \u0625\u0644\u0649 \u0646\u0642\u0627\u0637 \u0645\u062A\u062F\u0627\u062E\u0644\u0629.
   - \u0627\u0644\u062C\u062F\u0627\u0648\u0644 \u0627\u0644\u062D\u0642\u064A\u0642\u064A\u0629 \u0644\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0625\u0646 \u0648\u064F\u062C\u062F\u062A: <table dir="rtl" style="width: 100%; border-collapse: collapse;">...</table> \u0645\u0639 <tr> \u0648 <th>/<td>.
6. \u0644\u0627 \u062A\u0643\u062A\u0628 \u0648\u0633\u0648\u0645 <html> \u0623\u0648 <body> \u0623\u0648 \u0643\u062A\u0644 Markdown \u0645\u062B\u0644 \`\`\`html.
7. \u0635\u062D\u0651\u062D \u0627\u0646\u0639\u0643\u0627\u0633 \u0627\u0644\u0623\u0642\u0648\u0627\u0633 \u0627\u0644\u0628\u0635\u0631\u064A \u0628\u062D\u064A\u062B \u062A\u0638\u0647\u0631 \u0627\u0644\u0623\u0642\u0648\u0627\u0633 \u0627\u0644\u0639\u0631\u0628\u064A\u0629 \u0645\u0646\u0637\u0642\u064A\u0627\u064B \u0645\u062B\u0644 (\u0627\u0644\u0646\u0635 \u0647\u0646\u0627).
8. \u0623\u0639\u062F \u0627\u0644\u0646\u062A\u064A\u062C\u0629 \u0643\u0640 JSON \u0645\u0637\u0627\u0628\u0642 \u0644\u0644\u0645\u062E\u0637\u0637 \u0627\u0644\u0645\u062D\u062F\u062F \u0644\u0643\u0644 pageNumber.`;
}
async function callGeminiOcrBatch(ai, batch) {
  const parts = [];
  for (const page of batch) {
    const parsed2 = stripDataUrlPrefix(page.imageBase64);
    parts.push({
      text: `=== PAGE ${page.pageNumber} ===`
    });
    parts.push({
      inlineData: {
        mimeType: page.mimeType || parsed2.mimeType || "image/jpeg",
        data: parsed2.data
      }
    });
  }
  parts.push({ text: buildOcrPromptText() });
  const controller = new AbortController();
  let timeoutId;
  const timeoutPromise = new Promise((_, reject) => {
    timeoutId = setTimeout(() => {
      controller.abort();
      reject(
        new PdfOcrServiceError(
          "\u0627\u0646\u062A\u0647\u062A \u0645\u0647\u0644\u0629 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0635\u0641\u062D\u0629 \u0627\u0644\u062D\u0627\u0644\u064A\u0629 (504). \u0623\u064F\u0648\u0642\u0641\u062A \u0627\u0644\u0639\u0645\u0644\u064A\u0629 \u0645\u0639 \u0627\u0644\u0627\u062D\u062A\u0641\u0627\u0638 \u0628\u0627\u0644\u0635\u0641\u062D\u0627\u062A \u0627\u0644\u0646\u0627\u062C\u062D\u0629.",
          504
        )
      );
    }, 22e3);
  });
  let response;
  try {
    response = await Promise.race([
      ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: { parts },
        config: {
          abortSignal: controller.signal,
          responseMimeType: "application/json",
          responseSchema: {
            type: import_genai3.Type.OBJECT,
            properties: {
              pages: {
                type: import_genai3.Type.ARRAY,
                items: {
                  type: import_genai3.Type.OBJECT,
                  properties: {
                    pageNumber: { type: import_genai3.Type.INTEGER },
                    html: { type: import_genai3.Type.STRING }
                  },
                  required: ["pageNumber", "html"]
                }
              }
            },
            required: ["pages"]
          }
        }
      }),
      timeoutPromise
    ]);
  } catch (err) {
    if (err instanceof PdfOcrServiceError) {
      throw err;
    }
    if (err?.name === "AbortError" || controller.signal.aborted) {
      throw new PdfOcrServiceError(
        "\u0627\u0646\u062A\u0647\u062A \u0645\u0647\u0644\u0629 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0635\u0641\u062D\u0629 \u0627\u0644\u062D\u0627\u0644\u064A\u0629 (504). \u0623\u064F\u0648\u0642\u0641\u062A \u0627\u0644\u0639\u0645\u0644\u064A\u0629 \u0645\u0639 \u0627\u0644\u0627\u062D\u062A\u0641\u0627\u0638 \u0628\u0627\u0644\u0635\u0641\u062D\u0627\u062A \u0627\u0644\u0646\u0627\u062C\u062D\u0629.",
        504
      );
    }
    throw err;
  } finally {
    if (timeoutId) clearTimeout(timeoutId);
  }
  const rawJson = (response?.text || "").trim();
  const parsed = JSON.parse(rawJson || "{}");
  return Array.isArray(parsed.pages) ? parsed.pages.map((p, idx) => ({
    pageNumber: Number(p?.pageNumber) || batch[idx]?.pageNumber || idx + 1,
    html: sanitizeOcrHtmlFragment(String(p?.html || ""))
  })).filter((p) => p.html.length > 0) : [];
}
async function ocrPdfPagesWithGemini(pages) {
  if (!Array.isArray(pages) || pages.length === 0) {
    throw new PdfOcrServiceError("\u0644\u0645 \u064A\u062A\u0645 \u0625\u0631\u0633\u0627\u0644 \u0623\u064A \u0635\u0641\u062D\u0627\u062A PDF \u0644\u0644\u0645\u0639\u0627\u0644\u062C\u0629.", 400);
  }
  const batch = pages.slice(0, 1);
  const ai = getGenAiClient();
  let lastError = null;
  const startedAt = Date.now();
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const resultPages = await callGeminiOcrBatch(ai, batch);
      if (resultPages.length === 0) {
        throw new PdfOcrServiceError("\u0644\u0645 \u064A\u0631\u062C\u0639 \u0645\u062D\u0631\u0643 \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0630\u0643\u064A \u0646\u0635\u0648\u0635\u0627\u064B \u0635\u0627\u0644\u062D\u0629 \u0644\u0647\u0630\u0647 \u0627\u0644\u0635\u0641\u062D\u0629.", 502);
      }
      return resultPages;
    } catch (err) {
      lastError = err;
      const status2 = err?.statusCode || err?.status || 500;
      const msg = String(err?.message || "");
      const isTimeout = status2 === 504 || status2 === 408 || /abort|timeout|504/i.test(msg);
      if (isTimeout) {
        throw new PdfOcrServiceError(
          "\u0627\u0646\u062A\u0647\u062A \u0645\u0647\u0644\u0629 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0635\u0641\u062D\u0629 \u0627\u0644\u062D\u0627\u0644\u064A\u0629 (504). \u0623\u064F\u0648\u0642\u0641\u062A \u0627\u0644\u0639\u0645\u0644\u064A\u0629 \u0645\u0639 \u0627\u0644\u0627\u062D\u062A\u0641\u0627\u0638 \u0628\u0627\u0644\u0635\u0641\u062D\u0627\u062A \u0627\u0644\u0646\u0627\u062C\u062D\u0629.",
          504
        );
      }
      const elapsedMs = Date.now() - startedAt;
      const isRetryable = elapsedMs < 1e4 && (status2 === 429 || status2 === 503 || status2 === 502 || err instanceof SyntaxError || /429|503|RESOURCE_EXHAUSTED|UNAVAILABLE|overloaded|fetch|JSON/i.test(msg));
      if (isRetryable && attempt < 1) {
        await sleep(600);
        continue;
      }
      break;
    }
  }
  const status = lastError?.statusCode || lastError?.status || 500;
  const rawMsg = String(lastError?.message || "");
  let friendlyMsg = rawMsg || "\u062A\u0639\u0630\u0631 \u0627\u0633\u062A\u062E\u0631\u0627\u062C \u0646\u0635 PDF \u0639\u0628\u0631 \u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A.";
  if (status === 504 || status === 408 || /abort|timeout|504/i.test(rawMsg)) {
    friendlyMsg = "\u0627\u0646\u062A\u0647\u062A \u0645\u0647\u0644\u0629 \u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0635\u0641\u062D\u0629 \u0627\u0644\u062D\u0627\u0644\u064A\u0629 (504). \u0623\u064F\u0648\u0642\u0641\u062A \u0627\u0644\u0639\u0645\u0644\u064A\u0629 \u0645\u0639 \u0627\u0644\u0627\u062D\u062A\u0641\u0627\u0638 \u0628\u0627\u0644\u0635\u0641\u062D\u0627\u062A \u0627\u0644\u0646\u0627\u062C\u062D\u0629.";
  } else if (status === 403 || status === 400 || /API_KEY_INVALID|PERMISSION_DENIED/i.test(rawMsg)) {
    friendlyMsg = "\u062A\u0639\u0630\u0631 \u0627\u0644\u062A\u062D\u0642\u0642 \u0645\u0646 \u0645\u0641\u062A\u0627\u062D Gemini API. \u064A\u0631\u062C\u0649 \u0627\u0644\u062A\u0623\u0643\u062F \u0645\u0646 \u062A\u0647\u064A\u0626\u0629 \u0627\u0644\u0645\u0641\u062A\u0627\u062D \u0641\u064A Settings > Secrets.";
  } else if (status === 429 || /RESOURCE_EXHAUSTED/i.test(rawMsg)) {
    friendlyMsg = "\u062A\u0645 \u062A\u062C\u0627\u0648\u0632 \u062D\u062F \u0627\u0644\u0637\u0644\u0628\u0627\u062A \u0627\u0644\u0645\u0624\u0642\u062A \u0644\u0648\u0627\u062C\u0647\u0629 Gemini API. \u064A\u0631\u062C\u0649 \u0627\u0644\u0645\u062D\u0627\u0648\u0644\u0629 \u0628\u0639\u062F \u0642\u0644\u064A\u0644 \u0623\u0648 \u0645\u0631\u0627\u062C\u0639\u0629 Settings > Secrets.";
  } else if (status === 404 || /NOT_FOUND/i.test(rawMsg)) {
    friendlyMsg = "\u0646\u0645\u0648\u0630\u062C \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0627\u0644\u0630\u0643\u064A\u0629 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u063A\u064A\u0631 \u0645\u062A\u0627\u062D \u062D\u0627\u0644\u064A\u0627\u064B \u0641\u064A Gemini API.";
  }
  throw new PdfOcrServiceError(
    friendlyMsg,
    typeof status === "number" && status >= 400 ? status : 500
  );
}

// server.ts
var import_genai5 = require("@google/genai");

// server/collaborationServer.ts
var import_ws = require("ws");
var rooms = /* @__PURE__ */ new Map();
function setupCollaborationServer(server) {
  const wss = new import_ws.WebSocketServer({ noServer: true });
  server.on("upgrade", (request, socket, head) => {
    const pathname = request.url ? new URL(request.url, `http://${request.headers.host}`).pathname : "";
    if (pathname.startsWith("/ws/collaboration") || pathname.includes("collaboration")) {
      wss.handleUpgrade(request, socket, head, (ws) => {
        wss.emit("connection", ws, request);
      });
    }
  });
  wss.on("connection", (ws, request) => {
    const url = request.url ? new URL(request.url, `http://${request.headers.host}`) : null;
    let docId = url?.searchParams.get("doc") || "default-doc";
    if (url && url.pathname) {
      const parts = url.pathname.split("/").filter(Boolean);
      if (parts.length > 1) {
        docId = parts[parts.length - 1];
      }
    }
    if (!rooms.has(docId)) {
      rooms.set(docId, /* @__PURE__ */ new Set());
    }
    const room = rooms.get(docId);
    room.add(ws);
    ws.on("message", (message, isBinary) => {
      for (const client of room) {
        if (client !== ws && client.readyState === import_ws.WebSocket.OPEN) {
          client.send(message, { binary: isBinary });
        }
      }
    });
    const cleanup = () => {
      room.delete(ws);
      if (room.size === 0) {
        rooms.delete(docId);
      }
    };
    ws.on("close", cleanup);
    ws.on("error", cleanup);
  });
}

// server/wordAiService.ts
var import_genai4 = require("@google/genai");

// src/utils/aiHtmlSanitizer.ts
function stripMarkdownCodeFences(raw) {
  return (raw || "").trim().replace(/^```(?:html|xml|xhtml)?\s*\n?/i, "").replace(/\n?```\s*$/i, "").trim();
}
function looksLikeHtmlContent(text) {
  return /<\s*(?:p|h[1-6]|ol|ul|li|table|thead|tbody|tr|th|td|div|blockquote|strong|br)\b[^>]*>/i.test(
    text || ""
  );
}
function sanitizeAiPrintHtml(rawHtml) {
  let html = stripMarkdownCodeFences(rawHtml);
  if (!html) return "";
  html = html.replace(/<!DOCTYPE[^>]*>/gi, "").replace(/<\/?(?:html|head|body)[^>]*>/gi, "").replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "").replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, "").replace(/<(?:iframe|object|embed|form|input|textarea|button|meta|link)\b[^>]*>[\s\S]*?<\/(?:iframe|object|embed|form|textarea|button)>/gi, "").replace(/<(?:iframe|object|embed|form|input|meta|link)\b[^>]*\/?>/gi, "");
  html = html.replace(/\s+on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, "").replace(/(href|src)\s*=\s*(?:"javascript:[^"]*"|'javascript:[^']*')/gi, '$1="#"');
  if (!looksLikeHtmlContent(html)) {
    return plainTextToPrintHtml(html);
  }
  html = html.replace(/<p(?![^>]*\bdir=)([^>]*)>/gi, '<p dir="rtl"$1>').replace(/<p\b(?![^>]*\bstyle=)([^>]*)>/gi, '<p style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt;"$1>').replace(/<h1(?![^>]*\bdir=)([^>]*)>/gi, '<h1 dir="rtl"$1>').replace(/<h1\b(?![^>]*\bstyle=)([^>]*)>/gi, '<h1 style="direction: rtl; text-align: right; font-weight: 700; font-size: 16pt; color: #0f172a; margin: 12pt 0 6pt;"$1>').replace(/<h2(?![^>]*\bdir=)([^>]*)>/gi, '<h2 dir="rtl"$1>').replace(/<h2\b(?![^>]*\bstyle=)([^>]*)>/gi, '<h2 style="direction: rtl; text-align: right; font-weight: 700; font-size: 14pt; color: #1e3a8a; margin: 10pt 0 5pt;"$1>').replace(/<h3(?![^>]*\bdir=)([^>]*)>/gi, '<h3 dir="rtl"$1>').replace(/<h3\b(?![^>]*\bstyle=)([^>]*)>/gi, '<h3 style="direction: rtl; text-align: right; font-weight: 700; font-size: 12.5pt; color: #1e293b; margin: 8pt 0 4pt;"$1>').replace(/<ol(?![^>]*\bdir=)([^>]*)>/gi, '<ol dir="rtl"$1>').replace(/<ol\b(?![^>]*\bstyle=)([^>]*)>/gi, '<ol style="direction: rtl; text-align: right; padding-right: 20pt; margin: 6pt 0; line-height: 1.6;"$1>').replace(/<ul(?![^>]*\bdir=)([^>]*)>/gi, '<ul dir="rtl"$1>').replace(/<ul\b(?![^>]*\bstyle=)([^>]*)>/gi, '<ul style="direction: rtl; text-align: right; padding-right: 20pt; margin: 6pt 0; line-height: 1.6;"$1>').replace(/<table(?![^>]*\bdir=)([^>]*)>/gi, '<table dir="rtl"$1>').replace(
    /<table\b(?![^>]*\bstyle=)([^>]*)>/gi,
    '<table style="width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;"$1>'
  ).replace(
    /<th\b(?![^>]*\bstyle=)([^>]*)>/gi,
    '<th style="border: 1px solid #cbd5e1; background-color: #f1f5f9; padding: 6pt 8pt; text-align: right; font-weight: 700; color: #0f172a;"$1>'
  ).replace(
    /<td\b(?![^>]*\bstyle=)([^>]*)>/gi,
    '<td style="border: 1px solid #cbd5e1; padding: 6pt 8pt; text-align: right; color: #0f172a;"$1>'
  );
  return html.trim();
}
function plainTextToPrintHtml(rawText, lineSpacingVal = 1.6) {
  const clean = stripMarkdownCodeFences(rawText);
  if (!clean) return '<p dir="rtl" style="direction: rtl; text-align: justify; line-height: 1.6;"><br></p>';
  if (looksLikeHtmlContent(clean)) {
    return sanitizeAiPrintHtml(clean);
  }
  const escapeHtml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const isRtl = /[\u0600-\u06FF]/.test(clean) || !/[a-zA-Z]{4,}/.test(clean);
  const dirAttr = isRtl ? "rtl" : "ltr";
  const dirCss = isRtl ? "direction: rtl; unicode-bidi: isolate;" : "direction: ltr; unicode-bidi: isolate;";
  const lines = clean.replace(/\r\n/g, "\n").split("\n");
  const htmlParts = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i].trim();
    if (!line) {
      i++;
      continue;
    }
    if (line.startsWith("|") && line.includes("|", 1)) {
      const tableRows = [];
      while (i < lines.length && lines[i].trim().startsWith("|")) {
        tableRows.push(lines[i].trim());
        i++;
      }
      const parsedRows = tableRows.filter((r) => !/^\|[\s:|-]+\|$/.test(r)).map(
        (r) => r.replace(/^\|/, "").replace(/\|$/, "").split("|").map((cell) => escapeHtml(cell.trim()))
      );
      if (parsedRows.length > 0) {
        const headerCells = parsedRows[0].map(
          (c) => `<th style="border: 1px solid #cbd5e1; background-color: #f1f5f9; padding: 6pt 8pt; text-align: ${isRtl ? "right" : "left"}; font-weight: 700; color: #0f172a;">${c}</th>`
        ).join("");
        const bodyRows = parsedRows.slice(1).map(
          (row) => `<tr>${row.map(
            (c) => `<td style="border: 1px solid #cbd5e1; padding: 6pt 8pt; text-align: ${isRtl ? "right" : "left"}; color: #0f172a;">${c}</td>`
          ).join("")}</tr>`
        ).join("");
        htmlParts.push(
          `<table dir="${dirAttr}" style="width: 100%; border-collapse: collapse; ${dirCss} margin: 8pt 0; font-size: 11pt;"><thead><tr>${headerCells}</tr></thead><tbody>${bodyRows}</tbody></table>`
        );
        continue;
      }
    }
    if (/^\d+[.)]\s+/.test(line)) {
      const items = [];
      while (i < lines.length && /^\d+[.)]\s+/.test(lines[i].trim())) {
        items.push(`<li>${escapeHtml(lines[i].trim().replace(/^\d+[.)]\s+/, ""))}</li>`);
        i++;
      }
      htmlParts.push(
        `<ol dir="${dirAttr}" style="${dirCss} text-align: ${isRtl ? "right" : "left"}; padding-right: 20pt; margin: 6pt 0; line-height: ${lineSpacingVal};">${items.join("")}</ol>`
      );
      continue;
    }
    if (/^(?:•|-|\*)\s+/.test(line)) {
      const items = [];
      while (i < lines.length && /^(?:•|-|\*)\s+/.test(lines[i].trim())) {
        items.push(`<li>${escapeHtml(lines[i].trim().replace(/^(?:•|-|\*)\s+/, ""))}</li>`);
        i++;
      }
      htmlParts.push(
        `<ul dir="${dirAttr}" style="${dirCss} text-align: ${isRtl ? "right" : "left"}; padding-right: 20pt; margin: 6pt 0; line-height: ${lineSpacingVal};">${items.join("")}</ul>`
      );
      continue;
    }
    if (/^[-=_]{3,}$/.test(line)) {
      htmlParts.push('<hr style="border: 0; border-top: 1pt solid #cbd5e1; margin: 10pt 0;" />');
      i++;
      continue;
    }
    if (/^#{1,3}\s+/.test(line) || line.length < 76 && !/[.،؛!؟]$/.test(line) && /^(?:بسم الله الرحمن الرحيم|الموضوع|التاريخ|عريضة|مذكرة|عقد|اتفاقية|تقرير|الخلاصة|الطلبات|النتائج|التوصيات|الخاتمة)\b/.test(
      line
    )) {
      const cleanHeading = escapeHtml(line.replace(/^#{1,3}\s+/, ""));
      const isBasmalah = /^بسم الله الرحمن الرحيم/.test(cleanHeading);
      const tag = /^#\s+/.test(line) ? "h1" : /^##\s+/.test(line) || isBasmalah ? "h2" : "h3";
      const sizePt = tag === "h1" ? 16 : tag === "h2" ? 14 : 12.5;
      const color = tag === "h1" ? "#0f172a" : tag === "h2" ? "#1e3a8a" : "#1e293b";
      htmlParts.push(
        `<${tag} dir="${dirAttr}"${isBasmalah ? ' data-align-mode="center"' : ""} style="${dirCss} text-align: ${isBasmalah ? "center; text-align-last: center; text-indent: 0px" : isRtl ? "right" : "left"}; font-family: 'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif; font-weight: 700; font-size: ${sizePt}pt; color: ${color}; margin: 10pt 0 5pt;">${cleanHeading}</${tag}>`
      );
      i++;
      continue;
    }
    const escaped = escapeHtml(line);
    const isCenteredClosing = /والله\s+ولي\s+التوفيق/.test(line);
    htmlParts.push(
      `<p dir="${dirAttr}"${isCenteredClosing ? ' data-align-mode="center"' : ""} style="${dirCss} text-align: ${isCenteredClosing ? "center; text-align-last: center; text-indent: 0px" : `justify; text-align-last: ${isRtl ? "right" : "left"}`}; font-family: 'Cairo', 'Tajawal', 'Traditional Arabic', sans-serif; color: #0f172a; line-height: ${lineSpacingVal}; margin-top: 0pt; margin-bottom: 6pt;">${escaped}</p>`
    );
    i++;
  }
  return htmlParts.join("");
}
function htmlToPlainEditableText(html) {
  return (html || "").replace(/<br\s*\/?>/gi, "\n").replace(/<\/(?:p|h[1-6]|div|blockquote)>/gi, "\n\n").replace(/<\/(?:li|tr)>/gi, "\n").replace(/<\/(?:td|th)>/gi, " | ").replace(/<[^>]+>/g, "").replace(/&nbsp;/gi, " ").replace(/&amp;/gi, "&").replace(/&lt;/gi, "<").replace(/&gt;/gi, ">").replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
}

// src/utils/paperDimensions.ts
var CSS_PX_PER_MM = 96 / 25.4;
var CSS_PX_PER_CM = 96 / 2.54;
var PT_PER_MM = 72 / 25.4;
var PT_TO_PX = 96 / 72;
var DEFAULT_VIEWPORT_SAFETY_PADDING_CM = 0.5;
var DEFAULT_VIEWPORT_SAFETY_PADDING_PX = Math.round(DEFAULT_VIEWPORT_SAFETY_PADDING_CM * CSS_PX_PER_CM * 100) / 100;
function stripRandomKashidaAndNormalizeArabic(input) {
  if (!input) return "";
  const cleanTextSegment = (seg) => seg.replace(/([\u0621-\u064A\u066E-\u06D3])\u0640+([\u0621-\u064A\u064B-\u065F\u0670\u066E-\u06D3]?)/g, "$1$2").replace(/\u0640{2,}/g, "").replace(/\u0640(?=[\u0621-\u064A\u064B-\u065F\u0670])/g, "");
  if (/<[^>]+>/.test(input)) {
    return input.split(/(<[^>]+>)/g).map((part) => part.startsWith("<") && part.endsWith(">") ? part : cleanTextSegment(part)).join("");
  }
  return cleanTextSegment(input);
}

// server/wordAiService.ts
var STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION = `\u0623\u0646\u062A \u0645\u062D\u0631\u0631 \u0648\u0645\u0635\u0645\u0645 \u0645\u0633\u062A\u0646\u062F\u0627\u062A Word \u0639\u0631\u0628\u064A \u0627\u062D\u062A\u0631\u0627\u0641\u064A \u0631\u0641\u064A\u0639 \u0627\u0644\u0645\u0633\u062A\u0648\u0649.
\u064A\u062C\u0628 \u0639\u0644\u064A\u0643 \u0627\u0644\u0627\u0644\u062A\u0632\u0627\u0645 \u0627\u0644\u0635\u0627\u0631\u0645 \u0628\u062C\u0645\u064A\u0639 \u0627\u0644\u0642\u0648\u0627\u0639\u062F \u0627\u0644\u062A\u0627\u0644\u064A\u0629 \u0641\u064A \u0627\u0644\u0645\u062E\u0631\u062C\u0627\u062A:
1. \u0623\u0631\u062C\u0639 \u0627\u0644\u0645\u062E\u0631\u062C\u0627\u062A \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642 \u062C\u0627\u0647\u0632 \u0644\u0644\u0637\u0628\u0627\u0639\u0629 \u0645\u0628\u0627\u0634\u0631\u0629 \u062F\u0627\u062E\u0644 \u0645\u062D\u0631\u0631 \u0645\u0633\u062A\u0646\u062F\u0627\u062A Word \u0641\u0642\u0637 (\u0628\u062F\u0648\u0646 \u0639\u0644\u0627\u0645\u0627\u062A <html> \u0623\u0648 <head> \u0623\u0648 <body> \u0623\u0648 <style> \u0648\u0628\u062F\u0648\u0646 \u062A\u063A\u0644\u064A\u0641 Markdown \u0645\u062B\u0644 \`\`\`html).
2. \u0627\u0644\u062A\u0632\u0645 \u0627\u0644\u062A\u0632\u0627\u0645\u0627\u064B \u062A\u0627\u0645\u0627\u064B \u0628\u0627\u0644\u0644\u063A\u0629 \u0627\u0644\u0639\u0631\u0628\u064A\u0629 \u0627\u0644\u0641\u0635\u062D\u0649 \u0627\u0644\u0631\u0635\u064A\u0646\u0629 \u0648\u0627\u062A\u062C\u0627\u0647 \u0627\u0644\u0642\u0631\u0627\u0621\u0629 \u0645\u0646 \u0627\u0644\u064A\u0645\u064A\u0646 \u0625\u0644\u0649 \u0627\u0644\u064A\u0633\u0627\u0631 (dir="rtl" \u0648 unicode-bidi: isolate).
3. \u0637\u0628\u0651\u0642 \u0627\u0644\u062D\u0632\u0645\u0629 \u0627\u0644\u0627\u0641\u062A\u0631\u0627\u0636\u064A\u0629 \u0627\u0644\u0645\u0648\u062D\u062F\u0629 \u0628\u062F\u0642\u0629:
   - \u0627\u0644\u0639\u0646\u0627\u0648\u064A\u0646 \u0627\u0644\u0628\u0627\u0631\u0632\u0629 (\u0628\u062A\u062F\u0631\u062C \u0646\u0642\u0637\u064A \u0648\u0633\u0645\u0627\u0643\u0629 \u0648\u0644\u0648\u0646 \u0631\u0633\u0645\u064A):
     * <h1>: font-size: 16pt; font-weight: 700; color: #0f172a;
     * <h2>: font-size: 14pt; font-weight: 700; color: #1e3a8a;
     * <h3>: font-size: 12.5pt; font-weight: 700; color: #1e293b;
   - \u0627\u0644\u0641\u0642\u0631\u0627\u062A \u0627\u0644\u0646\u0635\u064A\u0629 \u0627\u0644\u0645\u0639\u0632\u0648\u0644\u0629 (\u0644\u0627 \u062A\u062F\u0645\u062C \u0641\u0642\u0631\u062A\u064A\u0646 \u0645\u062A\u062C\u0627\u0648\u0631\u062A\u064A\u0646 \u0623\u0628\u062F\u0627\u064B): <p dir="rtl" style="direction: rtl; text-align: justify; text-align-last: right; unicode-bidi: isolate; line-height: 1.6; margin-top: 0pt; margin-bottom: 6pt;">
   - \u062D\u0645\u0627\u064A\u0629 \u0627\u0644\u062A\u0631\u0642\u064A\u0645 \u0627\u0644\u0647\u0631\u0645\u064A \u0643\u0645\u0627 \u0647\u0648 \u062F\u0648\u0646 \u062D\u0630\u0641 \u0623\u0648 \u062A\u062D\u0648\u064A\u0644 (\u0623\u0648\u0644\u0627\u064B\u060C \u062B\u0627\u0646\u064A\u0627\u064B\u060C \u062B\u0627\u0644\u062B\u0627\u064B\u060C 1 -\u060C 2 -).
   - \u0644\u0644\u062C\u062F\u0627\u0648\u0644: <table dir="rtl" style="width: 100%; border-collapse: collapse; direction: rtl; margin: 8pt 0; font-size: 11pt;"> \u0645\u0639 \u062E\u0644\u0627\u064A\u0627 \u0631\u0624\u0648\u0633 <th> \u0648\u062E\u0644\u0627\u064A\u0627 <td> \u0628\u0625\u0637\u0627\u0631 \u0648\u0627\u0636\u062D.
4. \u062D\u0627\u0641\u0638 \u0628\u062F\u0642\u0629 \u062A\u0627\u0645\u0629 \u0639\u0644\u0649 \u062C\u0645\u064A\u0639 \u0627\u0644\u0623\u0633\u0645\u0627\u0621 \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0641\u0648\u0627\u0635\u0644 \u0627\u0644\u0622\u0644\u0627\u0641 (\u0645\u062B\u0644 650,000 \u0648 3,360,000 \u0648 1,500,000) \u0648\u0627\u0644\u062A\u0648\u0627\u0631\u064A\u062E \u0648\u0627\u0644\u0645\u0628\u0627\u0644\u063A \u0627\u0644\u0645\u0627\u0644\u064A\u0629 \u062F\u0648\u0646 \u062A\u062D\u0631\u064A\u0641 \u0623\u0648 \u0639\u0643\u0633\u060C \u0648\u0623\u0639\u062F \u0627\u0644\u0646\u062A\u064A\u062C\u0629 \u0645\u0628\u0627\u0634\u0631\u0629 \u062F\u0648\u0646 \u0645\u0642\u062F\u0645\u0627\u062A.`;
function getGeminiClient() {
  const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
  const apiKey = rawKey && rawKey !== "MY_GEMINI_API_KEY" ? rawKey : "";
  if (!apiKey) {
    const err = new Error("\u0645\u0641\u062A\u0627\u062D Gemini API \u063A\u064A\u0631 \u0645\u0647\u064A\u0623 \u0641\u064A \u0627\u0644\u062E\u0627\u062F\u0645. \u064A\u0631\u062C\u0649 \u0625\u0636\u0627\u0641\u0629 GEMINI_API_KEY \u0645\u0646 Settings > Secrets.");
    err.statusCode = 503;
    throw err;
  }
  return new import_genai4.GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        "User-Agent": "aistudio-build"
      }
    }
  });
}
async function generateWithRetry(ai, params, maxRetries = 2) {
  let lastErr;
  const delays = [450, 950];
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return await ai.models.generateContent(params);
    } catch (err) {
      lastErr = err;
      const status = err?.status || err?.statusCode || 0;
      const msg = String(err?.message || "");
      const isTransient = status === 503 || status === 429 || status === 502 || /503|UNAVAILABLE|RESOURCE_EXHAUSTED|overloaded|try again/i.test(msg);
      if (!isTransient || attempt === maxRetries) {
        throw err;
      }
      await new Promise((r) => setTimeout(r, delays[attempt] ?? 950));
    }
  }
  throw lastErr;
}
function buildHtmlResponse(rawModelOutput, action, extraMeta = {}) {
  const kashidaCleaned = stripRandomKashidaAndNormalizeArabic(rawModelOutput);
  const resultHtml = sanitizeAiPrintHtml(kashidaCleaned);
  const result = stripRandomKashidaAndNormalizeArabic(htmlToPlainEditableText(resultHtml));
  return {
    result,
    resultHtml,
    action,
    metadata: {
      engine: "gemini",
      model: "gemini-4-hydrogen",
      ...extraMeta
    }
  };
}
async function processWordAiRequest(req) {
  const ai = getGeminiClient();
  const model = "gemini-4-hydrogen";
  try {
    switch (req.action) {
      case "rewrite": {
        const stylePrompts = {
          legal: "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u0623\u0633\u0644\u0648\u0628 \u0642\u0636\u0627\u0626\u064A \u0648\u0642\u0627\u0646\u0648\u0646\u064A \u0631\u0635\u064A\u0646 \u0648\u0645\u062D\u0643\u0645 \u064A\u062A\u0646\u0627\u0633\u0628 \u0645\u0639 \u0627\u0644\u0644\u0648\u0627\u0626\u062D \u0648\u0627\u0644\u0645\u0631\u0627\u0641\u0639\u0627\u062A \u0648\u0627\u0644\u0637\u0644\u0628\u0627\u062A \u0627\u0644\u0642\u0636\u0627\u0626\u064A\u0629\u060C \u0645\u0639 \u0627\u0644\u062D\u0641\u0627\u0638 \u0627\u0644\u062A\u0627\u0645 \u0639\u0644\u0649 \u062C\u0645\u064A\u0639 \u0627\u0644\u0623\u0633\u0645\u0627\u0621 \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0641\u0648\u0627\u0635\u0644 \u0627\u0644\u0622\u0644\u0627\u0641 \u0648\u0627\u0644\u062A\u0631\u0642\u064A\u0645 \u0627\u0644\u0647\u0631\u0645\u064A (\u0623\u0648\u0644\u0627\u064B\u060C \u062B\u0627\u0646\u064A\u0627\u064B\u060C 1 -\u060C 2 -) \u0648\u0639\u0632\u0644 \u0643\u0644 \u0641\u0642\u0631\u0629\u060C \u0648\u062A\u0646\u0633\u064A\u0642\u0647 \u0641\u064A HTML \u0645\u062A\u0643\u0627\u0645\u0644 \u062C\u0627\u0647\u0632 \u0644\u0644\u0637\u0628\u0627\u0639\u0629.",
          formal: "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u0623\u0633\u0644\u0648\u0628 \u0631\u0633\u0645\u064A \u0625\u062F\u0627\u0631\u064A \u0648\u0627\u0636\u062D \u0648\u0645\u062D\u0643\u0645 \u0644\u063A\u0648\u064A\u0627\u064B \u064A\u062A\u0648\u0627\u0641\u0642 \u0645\u0639 \u0627\u0644\u062E\u0637\u0627\u0628\u0627\u062A \u0648\u0627\u0644\u0648\u062B\u0627\u0626\u0642 \u0627\u0644\u062D\u0643\u0648\u0645\u064A\u0629 \u0648\u0627\u0644\u0631\u0633\u0645\u064A\u0629\u060C \u0645\u0646\u0633\u0642\u0627\u064B \u0641\u064A \u0641\u0642\u0631\u0627\u062A \u0648\u0639\u0646\u0627\u0648\u064A\u0646 HTML \u062C\u0627\u0647\u0632\u0629 \u0644\u0644\u0637\u0628\u0627\u0639\u0629.",
          eloquent: "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u0644\u063A\u0629 \u0639\u0631\u0628\u064A\u0629 \u0641\u0635\u062D\u0649 \u0628\u0644\u064A\u063A\u0629 \u0648\u062D\u0633\u0646 \u0628\u064A\u0627\u0646 \u0645\u0639 \u0627\u0644\u0645\u062D\u0627\u0641\u0638\u0629 \u0639\u0644\u0649 \u0627\u0644\u0645\u0639\u0646\u0649 \u0627\u0644\u0623\u0635\u0644\u064A \u0643\u0627\u0645\u0644\u0627\u064B \u0648\u062A\u0646\u0633\u064A\u0642\u0647 \u0641\u064A HTML \u0627\u062D\u062A\u0631\u0627\u0641\u064A.",
          simplified: "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0646\u0635 \u0628\u0623\u0633\u0644\u0648\u0628 \u0645\u0628\u0633\u0637 \u0648\u0648\u0627\u0636\u062D \u0648\u0645\u0628\u0627\u0634\u0631 \u0641\u064A \u0641\u0642\u0631\u0627\u062A \u0648\u0642\u0648\u0627\u0626\u0645 HTML \u0645\u0646\u0633\u0642\u0629 \u062C\u0627\u0647\u0632\u0629 \u0644\u0644\u0637\u0628\u0627\u0639\u0629.",
          concise: "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0646\u0635 \u0628\u0623\u0633\u0644\u0648\u0628 \u0645\u0643\u062B\u0641 \u0648\u0645\u0631\u0643\u0632 \u064A\u062E\u062A\u0632\u0644 \u0627\u0644\u062D\u0634\u0648 \u0648\u064A\u0648\u0636\u062D \u0627\u0644\u0645\u0642\u0635\u062F \u0641\u064A \u0646\u0642\u0627\u0637 \u0648\u0641\u0642\u0631\u0627\u062A HTML \u0645\u0646\u0633\u0642\u0629."
        };
        const instruction = stylePrompts[req.style || "legal"] || stylePrompts.legal;
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0623\u0648 \u0643\u062A\u0627\u0628\u0629 \u0645\u062D\u062A\u0648\u0649 \u0641\u064A \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `${instruction}

\u0633\u064A\u0627\u0642 \u0627\u0644\u0645\u0633\u062A\u0646\u062F:
"""
${(req.documentContext || "").slice(0, 4e3)}
"""

\u0627\u0644\u0646\u0635 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u0645\u0639\u0627\u0644\u062C\u062A\u0647:
"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "rewrite", {
          style: req.style || "legal",
          summaryNote: `\u062A\u0645\u062A \u0627\u0644\u0635\u064A\u0627\u063A\u0629 \u0639\u0628\u0631 Gemini AI \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642\u0629 (${req.style === "formal" ? "\u0631\u0633\u0645\u064A \u0648\u0625\u062F\u0627\u0631\u064A" : "\u0642\u0636\u0627\u0626\u064A \u0648\u0642\u0627\u0646\u0648\u0646\u064A"}) \u2713`
        });
      }
      case "enhance_text": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0623\u0648 \u0643\u062A\u0627\u0628\u0629 \u0645\u062D\u062A\u0648\u0649 \u0641\u064A \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u062D\u0633\u0651\u0646 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0644\u063A\u0648\u064A\u0627\u064B \u0648\u0623\u0633\u0644\u0648\u0628\u064A\u0627\u064B \u0645\u0639 \u062A\u0635\u062D\u064A\u062D \u0627\u0644\u0623\u062E\u0637\u0627\u0621 \u0627\u0644\u0625\u0645\u0644\u0627\u0626\u064A\u0629 \u0648\u0627\u0644\u0646\u062D\u0648\u064A\u0629 \u0648\u0636\u0628\u0637 \u0639\u0644\u0627\u0645\u0627\u062A \u0627\u0644\u062A\u0631\u0642\u064A\u0645 \u0648\u062A\u0631\u0627\u0628\u0637 \u0627\u0644\u062C\u0645\u0644 \u0645\u0639 \u0639\u0632\u0644 \u0643\u0644 \u0641\u0642\u0631\u0629 \u0645\u0633\u062A\u0642\u0644\u0651\u0629\u064B \u0648\u0627\u0644\u062D\u0641\u0627\u0638 \u0627\u0644\u062A\u0627\u0645 \u0639\u0644\u0649 \u0627\u0644\u062A\u0631\u0642\u064A\u0645 \u0627\u0644\u0647\u0631\u0645\u064A (\u0623\u0648\u0644\u0627\u064B\u060C \u062B\u0627\u0646\u064A\u0627\u064B\u060C 1 -\u060C 2 -) \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0641\u0648\u0627\u0635\u0644 \u0627\u0644\u0622\u0644\u0627\u0641\u060C \u0648\u0623\u062E\u0631\u062C\u0647 \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642 RTL:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "enhance_text", {
          style: req.style || "formal",
          summaryNote: "\u062A\u0645 \u062A\u062D\u0633\u064A\u0646 \u0627\u0644\u0646\u0635 \u0648\u062A\u0646\u0633\u064A\u0642\u0647 \u0639\u0628\u0631 Gemini AI \u0628\u0635\u064A\u063A\u0629 HTML \u062C\u0627\u0647\u0632\u0629 \u0644\u0644\u062A\u0637\u0628\u064A\u0642 \u2713"
        });
      }
      case "format_paragraphs": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0623\u0648 \u0643\u062A\u0627\u0628\u0629 \u0645\u062D\u062A\u0648\u0649 \u0641\u064A \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u062D\u0633\u0651\u0646 \u0648\u0636\u0639 \u0648\u062A\u0646\u0633\u064A\u0642 \u0641\u0642\u0631\u0627\u062A \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0648\u0641\u0642 \u0627\u0644\u062D\u0632\u0645\u0629 \u0627\u0644\u0627\u0641\u062A\u0631\u0627\u0636\u064A\u0629 \u0627\u0644\u0645\u0648\u062D\u062F\u0629: \u0627\u0639\u0632\u0644 \u0643\u0644 \u0641\u0642\u0631\u0629 \u0641\u064A \u0648\u0633\u0645 <p> \u0645\u0633\u062A\u0642\u0644 \u062F\u0648\u0646 \u062F\u0645\u062C \u0641\u0642\u0631\u062A\u064A\u0646\u060C \u0648\u0623\u0628\u0631\u0632 \u0627\u0644\u0639\u0646\u0627\u0648\u064A\u0646 \u0628\u062A\u062F\u0631\u062C \u0631\u0633\u0645\u064A <h1>/<h2>/<h3>\u060C \u0648\u0627\u062D\u0645\u0650 \u0627\u0644\u062A\u0631\u0642\u064A\u0645 \u0627\u0644\u0647\u0631\u0645\u064A (\u0623\u0648\u0644\u0627\u064B\u060C \u062B\u0627\u0646\u064A\u0627\u064B\u060C 1 -\u060C 2 -) \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0641\u0648\u0627\u0635\u0644 \u0627\u0644\u0622\u0644\u0627\u0641 \u062F\u0648\u0646 \u062A\u063A\u064A\u064A\u0631 \u0623\u0648 \u062D\u0630\u0641:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "format_paragraphs", {
          summaryNote: "\u062A\u0645 \u062A\u062D\u0633\u064A\u0646 \u0648\u0636\u0639 \u0627\u0644\u0641\u0642\u0631\u0627\u062A \u0648\u062A\u0646\u0633\u064A\u0642\u0647\u0627 \u0628\u0627\u0644\u062D\u0632\u0645\u0629 \u0627\u0644\u0627\u0641\u062A\u0631\u0627\u0636\u064A\u0629 \u0627\u0644\u0645\u0648\u062D\u062F\u0629 \u2713"
        });
      }
      case "create_table": {
        const targetText = req.text?.trim() || req.prompt?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0627\u0644\u0646\u0635 \u0623\u0648 \u0643\u062A\u0627\u0628\u0629 \u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u062C\u062F\u0648\u0644 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u0625\u0646\u0634\u0627\u0624\u0647."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u062D\u0648\u0651\u0644 \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0623\u0648 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0625\u0644\u0649 \u062C\u062F\u0648\u0644 HTML \u0627\u062D\u062A\u0631\u0627\u0641\u064A \u0645\u0646\u0633\u0642 \u0628\u0627\u0644\u0643\u0627\u0645\u0644 \u0628\u0627\u062A\u062C\u0627\u0647 RTL \u0645\u0639 \u0639\u0646\u0648\u0627\u0646 <h3> \u0648\u062A\u0631\u0648\u064A\u0633\u0629 <thead> \u0648\u0627\u0636\u062D\u0629 \u0648\u0635\u0641\u0648\u0641 \u0645\u0646\u0638\u0645\u0629 <tbody> \u0648\u062D\u062F\u0648\u062F \u0638\u0627\u0647\u0631\u0629 \u0644\u062C\u0645\u064A\u0639 \u0627\u0644\u062E\u0644\u0627\u064A\u0627 (border: 1px solid ...):

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "create_table", {
          summaryNote: "\u062A\u0645 \u0625\u0646\u0634\u0627\u0621 \u0648\u062A\u0646\u0633\u064A\u0642 \u0627\u0644\u062C\u062F\u0648\u0644 \u0639\u0628\u0631 Gemini AI \u0628\u062D\u062F\u0648\u062F \u0648\u0627\u0636\u062D\u0629 \u0648\u0627\u062A\u062C\u0627\u0647 RTL \u2713"
        });
      }
      case "clean_spaces": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0623\u0648 \u0643\u062A\u0627\u0628\u0629 \u0645\u062D\u062A\u0648\u0649 \u0641\u064A \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const cleaned = stripRandomKashidaAndNormalizeArabic(targetText).replace(/\r\n/g, "\n").replace(/\u00A0/g, " ").replace(/[ \t\u200B\u200C\u200D]{2,}/g, " ").replace(/^[ \t]+|[ \t]+$/gm, "").replace(/[ \t]+([،؛:.!؟»)])/g, "$1").replace(/\n{3,}/g, "\n\n").trim();
        const resultHtml = plainTextToPrintHtml(cleaned, 1.6);
        return {
          result: cleaned,
          resultHtml,
          action: "clean_spaces",
          metadata: {
            engine: "gemini",
            summaryNote: "\u062A\u0645 \u062A\u0646\u0638\u064A\u0641 \u0627\u0644\u0645\u0633\u0627\u0641\u0627\u062A \u0627\u0644\u0632\u0627\u0626\u062F\u0629 \u0648\u062A\u0648\u062D\u064A\u062F \u0627\u0644\u062A\u0628\u0627\u0639\u062F \u0645\u0639 \u0627\u0644\u062D\u0641\u0627\u0638 \u0639\u0644\u0649 \u0628\u0646\u064A\u0629 \u0627\u0644\u0641\u0642\u0631\u0627\u062A \u2713"
          }
        };
      }
      case "custom_command": {
        const userCommand = req.prompt?.trim() || "";
        if (!userCommand) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u0643\u062A\u0627\u0628\u0629 \u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u062A\u0646\u0641\u064A\u0630\u0647 \u0641\u064A \u062D\u0642\u0644 \u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u062D\u0631."), { statusCode: 400 });
        }
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        const promptContents = targetText ? `\u0646\u0641\u0651\u0630 \u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u062F\u0642\u0629 \u0648\u0627\u062D\u062A\u0631\u0627\u0641\u064A\u0629 \u0639\u0644\u0649 \u0627\u0644\u0646\u0635 \u0627\u0644\u0645\u0631\u0641\u0642\u060C \u0645\u0639 \u0627\u0644\u062D\u0641\u0627\u0638 \u0627\u0644\u062A\u0627\u0645 \u0639\u0644\u0649 \u0627\u0644\u0623\u0633\u0645\u0627\u0621 \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0627\u0644\u062A\u0648\u0627\u0631\u064A\u062E \u0648\u0628\u0646\u064A\u0629 \u0627\u0644\u0641\u0642\u0631\u0627\u062A \u0648\u0627\u062A\u062C\u0627\u0647 \u0627\u0644\u0642\u0631\u0627\u0621\u0629 RTL\u060C \u0648\u062F\u0648\u0646 \u062A\u063A\u064A\u064A\u0631 \u0623\u064A \u0625\u0639\u062F\u0627\u062F\u0627\u062A \u0635\u0641\u062D\u0629 \u0623\u0648 \u0637\u0628\u0627\u0639\u0629:

\u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u0645\u0637\u0644\u0648\u0628:
"""
${userCommand}
"""

\u0627\u0644\u0646\u0635 \u0627\u0644\u0645\u0633\u062A\u0647\u062F\u0641:
"""
${targetText}
"""` : `\u0646\u0641\u0651\u0630 \u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u062A\u0627\u0644\u064A \u0648\u0623\u0646\u0634\u0626 \u0645\u062D\u062A\u0648\u0649 \u0639\u0631\u0628\u064A\u0627\u064B \u0627\u062D\u062A\u0631\u0627\u0641\u064A\u0627\u064B \u0645\u0646\u0633\u0642\u0627\u064B \u0628\u0635\u064A\u063A\u0629 HTML \u062C\u0627\u0647\u0632\u0629 \u0644\u0644\u0637\u0628\u0627\u0639\u0629 RTL \u062F\u0648\u0646 \u0623\u064A \u0645\u0642\u062F\u0645\u0627\u062A \u062C\u0627\u0646\u0628\u064A\u0629:

\u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u0645\u0637\u0644\u0648\u0628:
"""
${userCommand}
"""

\u0633\u064A\u0627\u0642 \u0627\u0644\u0645\u0633\u062A\u0646\u062F (\u0625\u0646 \u0648\u062C\u062F):
"""
${(req.documentContext || "").slice(0, 4e3)}
"""`;
        const response = await generateWithRetry(ai, {
          model,
          contents: promptContents,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "custom_command", {
          summaryNote: "\u062A\u0645 \u062A\u0646\u0641\u064A\u0630 \u0627\u0644\u0623\u0645\u0631 \u0627\u0644\u062D\u0631 \u0639\u0628\u0631 Gemini AI \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642\u0629 RTL \u2713"
        });
      }
      case "proofread": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0644\u0644\u062A\u062F\u0642\u064A\u0642 \u0627\u0644\u0644\u063A\u0648\u064A \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u062F\u0642\u0642 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0644\u063A\u0648\u064A\u0627\u064B \u0648\u0625\u0645\u0644\u0627\u0626\u064A\u0627\u064B \u0648\u0646\u062D\u0648\u064A\u0627\u064B \u0648\u0635\u062D\u062D \u0627\u0644\u0647\u0645\u0632\u0627\u062A \u0648\u0627\u0644\u062A\u0627\u0621 \u0627\u0644\u0645\u0631\u0628\u0648\u0637\u0629 \u0648\u0639\u0644\u0627\u0645\u0627\u062A \u0627\u0644\u062A\u0631\u0642\u064A\u0645 \u0645\u0639 \u0627\u0644\u062D\u0641\u0627\u0638 \u0639\u0644\u0649 \u0627\u0644\u0645\u0639\u0646\u0649 \u0648\u0627\u0644\u0623\u0633\u0645\u0627\u0621 \u0648\u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0625\u062E\u0631\u0627\u062C\u0647 \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642 RTL:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "proofread", {
          summaryNote: "\u062A\u0645 \u0627\u0644\u062A\u062F\u0642\u064A\u0642 \u0627\u0644\u0644\u063A\u0648\u064A \u0648\u0627\u0644\u0625\u0645\u0644\u0627\u0626\u064A \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "restructure": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0644\u0625\u0639\u0627\u062F\u0629 \u0647\u064A\u0643\u0644\u062A\u0647 \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0623\u0639\u062F \u0647\u064A\u0643\u0644\u0629 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0625\u0644\u0649 \u0639\u0646\u0627\u0648\u064A\u0646 \u0631\u0626\u064A\u0633\u064A\u0629 \u0648\u0641\u0631\u0639\u064A\u0629 <h2>/<h3> \u0648\u0641\u0642\u0631\u0627\u062A <p> \u0645\u062A\u0633\u0644\u0633\u0644\u0629 \u0648\u0642\u0648\u0627\u0626\u0645 \u0645\u0631\u0642\u0645\u0629 <ol> \u0645\u0646\u0638\u0645\u0629 (\u0627\u0644\u0648\u0642\u0627\u0626\u0639\u060C \u0627\u0644\u0623\u0633\u0627\u0646\u064A\u062F\u060C \u0627\u0644\u062E\u0644\u0627\u0635\u0629 \u0648\u0627\u0644\u0637\u0644\u0628\u0627\u062A) \u062F\u0648\u0646 \u062D\u0630\u0641 \u0623\u064A \u0628\u064A\u0627\u0646\u0627\u062A \u0623\u0648 \u0623\u0633\u0645\u0627\u0621 \u0623\u0648 \u0623\u0631\u0642\u0627\u0645:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "restructure", {
          summaryNote: "\u062A\u0645\u062A \u0625\u0639\u0627\u062F\u0629 \u0647\u064A\u0643\u0644\u0629 \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642\u0629 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "tashkeel": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0644\u0636\u0628\u0637 \u062A\u0634\u0643\u064A\u0644\u0647 \u0623\u0648\u0644\u0627\u064B."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0627\u0636\u0628\u0637 \u0627\u0644\u0646\u0635 \u0627\u0644\u0639\u0631\u0628\u064A \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u0627\u0644\u0634\u0643\u0644 \u0627\u0644\u062A\u0627\u0645 \u0648\u0627\u0644\u0635\u062D\u064A\u062D \u0646\u062D\u0648\u064A\u0627\u064B \u0648\u062F\u0644\u0627\u0644\u064A\u0627\u064B (\u062D\u0631\u0643\u0627\u062A \u0627\u0644\u062D\u0631\u0648\u0641 \u0648\u0627\u0644\u0625\u0639\u0631\u0627\u0628 \u0648\u0627\u0644\u062A\u0646\u0648\u064A\u0646 \u0648\u0627\u0644\u0634\u062F\u0627\u062A)\u060C \u0645\u0639 \u0627\u0644\u062D\u0641\u0627\u0638 \u0639\u0644\u0649 \u0627\u0644\u0643\u0644\u0645\u0627\u062A \u0648\u0625\u062E\u0631\u0627\u062C\u0647 \u0628\u0635\u064A\u063A\u0629 \u0641\u0642\u0631\u0627\u062A HTML \u0645\u0646\u0633\u0642\u0629 RTL:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "tashkeel", {
          summaryNote: "\u062A\u0645 \u0636\u0628\u0637 \u0627\u0644\u062A\u0634\u0643\u064A\u0644 \u0627\u0644\u062A\u0627\u0645 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "summarize": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0646\u0635 \u0623\u0648 \u0648\u062C\u0648\u062F \u0645\u062D\u062A\u0648\u0649 \u0641\u064A \u0627\u0644\u0635\u0641\u062D\u0629 \u0644\u062A\u0644\u062E\u064A\u0635\u0647."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0644\u062E\u0651\u0635 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0641\u064A \u0645\u0644\u062E\u0635 \u062A\u0646\u0641\u064A\u0630\u064A \u0645\u0631\u0643\u0632 \u0645\u0639 \u0639\u0646\u0648\u0627\u0646 <h3> \u0648\u0641\u0642\u0631\u0629 \u0645\u0648\u062C\u0632\u0629 \u062B\u0645 \u0642\u0627\u0626\u0645\u0629 \u0645\u0631\u0642\u0645\u0629 <ol> \u0628\u0623\u0628\u0631\u0632 \u0627\u0644\u0646\u0642\u0627\u0637 \u0648\u0627\u0644\u0648\u0642\u0627\u0626\u0639 \u0648\u0627\u0644\u0637\u0644\u0628\u0627\u062A \u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642\u0629 RTL:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || "", "summarize", {
          summaryNote: "\u062A\u0645 \u0625\u0639\u062F\u0627\u062F \u0627\u0644\u0645\u0644\u062E\u0635 \u0627\u0644\u062A\u0646\u0641\u064A\u0630\u064A \u0627\u0644\u0645\u0646\u0633\u0642 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "expand": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u062A\u062D\u062F\u064A\u062F \u0641\u0642\u0631\u0629 \u0623\u0648 \u0646\u0635 \u0644\u062A\u0648\u0633\u064A\u0639\u0647."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0642\u0645 \u0628\u062A\u0648\u0633\u064A\u0639 \u0648\u062A\u0641\u0635\u064A\u0644 \u0627\u0644\u0641\u0642\u0631\u0629 \u0627\u0644\u062A\u0627\u0644\u064A\u0629 \u0628\u0625\u062B\u0631\u0627\u0621 \u0627\u0644\u062D\u062C\u062C \u0648\u0627\u0644\u0623\u0633\u0627\u0646\u064A\u062F \u0627\u0644\u0645\u0646\u0637\u0642\u064A\u0629 \u0648\u0627\u0644\u0645\u0648\u0636\u0648\u0639\u064A\u0629 \u0645\u0639 \u0627\u0644\u0645\u062D\u0627\u0641\u0638\u0629 \u0639\u0644\u0649 \u0627\u0644\u062A\u0646\u0627\u0633\u0642 \u0648\u0625\u062E\u0631\u0627\u062C \u0627\u0644\u0646\u062A\u064A\u062C\u0629 \u0628\u0641\u0642\u0631\u0627\u062A HTML \u0645\u0646\u0633\u0642\u0629 RTL:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, "expand", {
          summaryNote: "\u062A\u0645 \u062A\u0648\u0633\u064A\u0639 \u0627\u0644\u0646\u0635 \u0648\u0625\u062B\u0631\u0627\u0624\u0647 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "continue": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u0643\u062A\u0627\u0628\u0629 \u0646\u0635 \u0644\u064A\u062A\u0645 \u0625\u0643\u0645\u0627\u0644\u0647."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0623\u0643\u0645\u0644 \u0627\u0644\u0646\u0635 \u0627\u0644\u062A\u0627\u0644\u064A \u0628\u0641\u0642\u0631\u0629 \u0623\u0648 \u0641\u0642\u0631\u062A\u064A\u0646 \u0645\u062A\u0635\u0644\u062A\u064A\u0646 \u0628\u0627\u0644\u0633\u064A\u0627\u0642 \u0645\u0628\u0627\u0634\u0631\u0629 \u0648\u0628\u0635\u064A\u0627\u063A\u0629 \u0639\u0631\u0628\u064A\u0629 \u0631\u0635\u064A\u0646\u0629 \u0641\u064A HTML <p> \u0645\u0646\u0633\u0642 RTL (\u0623\u0639\u0637\u0650 \u0641\u0642\u0637 \u0627\u0644\u062A\u0643\u0645\u0644\u0629 \u0627\u0644\u062C\u062F\u064A\u062F\u0629 \u062F\u0648\u0646 \u062A\u0643\u0631\u0627\u0631 \u0627\u0644\u0646\u0635 \u0627\u0644\u0633\u0627\u0628\u0642):

"""
${targetText.slice(-1500)}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || "", "continue", {
          summaryNote: "\u062A\u0645 \u0625\u0643\u0645\u0627\u0644 \u0627\u0644\u0641\u0642\u0631\u0629 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "draft": {
        const userPrompt = req.prompt?.trim() || req.text?.trim() || "";
        if (!userPrompt) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u0643\u062A\u0627\u0628\u0629 \u0645\u0648\u0636\u0648\u0639 \u0623\u0648 \u062A\u0641\u0627\u0635\u064A\u0644 \u0627\u0644\u0646\u0635 \u0627\u0644\u0645\u0631\u0627\u062F \u062A\u0648\u0644\u064A\u062F\u0647."), { statusCode: 400 });
        }
        const categoryDescriptions = {
          legal_petition: "\u0639\u0631\u064A\u0636\u0629 \u062F\u0639\u0648\u0649 \u0642\u0636\u0627\u0626\u064A\u0629 \u0645\u062A\u0643\u0627\u0645\u0644\u0629 (\u0627\u0644\u0628\u0633\u0645\u0644\u0629\u060C \u0627\u0644\u0645\u062D\u0643\u0645\u0629\u060C \u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u0645\u062F\u0639\u064A \u0648\u0627\u0644\u0645\u062F\u0639\u0649 \u0639\u0644\u064A\u0647\u060C \u0648\u0642\u0627\u0626\u0639 \u0627\u0644\u062F\u0639\u0648\u0649 \u0645\u0631\u0642\u0645\u0629 \u0641\u064A <ol>\u060C \u0627\u0644\u0623\u0633\u0627\u0646\u064A\u062F \u0627\u0644\u0634\u0631\u0639\u064A\u0629 \u0648\u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629\u060C \u0648\u0627\u0644\u0637\u0644\u0628\u0627\u062A \u0627\u0644\u062E\u062A\u0627\u0645\u064A\u0629)",
          legal_memo: "\u0645\u0630\u0643\u0631\u0629 \u0645\u0631\u0627\u0641\u0639\u0629 \u0623\u0648 \u0631\u062F \u062E\u062A\u0627\u0645\u064A \u0642\u0636\u0627\u0626\u064A \u0631\u0635\u064A\u0646 \u064A\u0641\u0646\u062F \u0627\u062F\u0639\u0627\u0621\u0627\u062A \u0627\u0644\u062E\u0635\u0645 \u0648\u064A\u062B\u0628\u062A \u0627\u0644\u062D\u0642\u0648\u0642 \u0628\u0627\u0644\u0623\u062F\u0644\u0629 \u0648\u0627\u0644\u0628\u0631\u0627\u0647\u064A\u0646",
          official_letter: "\u062E\u0637\u0627\u0628 \u0631\u0633\u0645\u064A \u0623\u0648 \u0645\u0639\u0631\u0648\u0636 \u0625\u062F\u0627\u0631\u064A \u0645\u062A\u0643\u0627\u0645\u0644 \u0627\u0644\u062F\u064A\u0628\u0627\u062C\u0629 \u0648\u0627\u0644\u0645\u0648\u0636\u0648\u0639 \u0648\u0627\u0644\u0637\u0644\u0628 \u0648\u0627\u0644\u062E\u0627\u062A\u0645\u0629",
          contract: "\u0639\u0642\u062F \u0631\u0633\u0645\u064A \u0645\u062A\u0643\u0627\u0645\u0644 \u0627\u0644\u0628\u0646\u0648\u062F (\u0627\u0644\u062F\u064A\u0628\u0627\u062C\u0629\u060C \u0627\u0644\u0637\u0631\u0641\u0627\u0646\u060C \u0627\u0644\u0628\u0646\u0648\u062F \u0627\u0644\u0645\u0631\u0642\u0645\u0629\u060C \u0627\u0644\u0627\u0644\u062A\u0632\u0627\u0645\u0627\u062A\u060C \u0648\u0627\u0644\u062A\u0648\u0642\u064A\u0639\u0627\u062A)",
          report: "\u062A\u0642\u0631\u064A\u0631 \u0645\u0647\u0646\u064A \u0648\u0625\u062F\u0627\u0631\u064A \u0645\u0641\u0635\u0644 \u0628\u0639\u0646\u0627\u0648\u064A\u0646 <h2>/<h3> \u0648\u062C\u062F\u0648\u0644 \u0645\u0644\u062E\u0635 \u0623\u0648 \u0642\u0648\u0627\u0626\u0645 \u062A\u0648\u0635\u064A\u0627\u062A",
          custom: "\u0645\u0633\u062A\u0646\u062F \u0639\u0631\u0628\u064A \u0627\u062D\u062A\u0631\u0627\u0641\u064A \u0645\u0646\u0633\u0642 \u0628\u0639\u0646\u0627\u0648\u064A\u0646 \u0648\u0641\u0642\u0631\u0627\u062A \u0648\u0642\u0648\u0627\u0626\u0645 \u0648\u062C\u062F\u0627\u0648\u0644 \u0639\u0646\u062F \u0627\u0644\u062D\u0627\u062C\u0629"
        };
        const selectedCategoryDesc = categoryDescriptions[req.category || "custom"] || categoryDescriptions.custom;
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0642\u0645 \u0628\u0635\u064A\u0627\u063A\u0629 \u0648\u062A\u0648\u0644\u064A\u062F ${selectedCategoryDesc} \u0627\u0633\u062A\u0646\u0627\u062F\u0627\u064B \u0625\u0644\u0649 \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u0627\u0644\u062A\u0627\u0644\u064A \u0648\u0628\u0635\u064A\u063A\u0629 HTML \u0645\u0646\u0633\u0642 \u062C\u0627\u0647\u0632 \u0644\u0644\u0637\u0628\u0627\u0639\u0629 RTL:

\u0627\u0644\u0645\u0637\u0644\u0648\u0628:
"""
${userPrompt}
"""

\u0633\u064A\u0627\u0642 \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0627\u0644\u062D\u0627\u0644\u064A:
"""
${(req.documentContext || "").slice(-1500)}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || "", "draft", {
          category: req.category,
          summaryNote: "\u062A\u0645 \u062A\u0648\u0644\u064A\u062F \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0627\u0644\u0645\u0646\u0633\u0642 \u0639\u0628\u0631 Gemini AI \u0628\u0646\u062C\u0627\u062D \u2713"
        });
      }
      case "extract": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        if (!targetText) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u0625\u062F\u062E\u0627\u0644 \u0646\u0635 \u0644\u0627\u0633\u062A\u062E\u0631\u0627\u062C \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0645\u0646\u0647."), { statusCode: 400 });
        }
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0627\u0633\u062A\u062E\u0631\u062C \u0645\u0646 \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0627\u0644\u062A\u0627\u0644\u064A \u0627\u0644\u0623\u0637\u0631\u0627\u0641 \u0648\u0627\u0644\u0645\u0628\u0627\u0644\u063A \u0627\u0644\u0645\u0627\u0644\u064A\u0629 \u0648\u0627\u0644\u062A\u0648\u0627\u0631\u064A\u062E \u0648\u0627\u0644\u0637\u0644\u0628\u0627\u062A \u0627\u0644\u062C\u0648\u0647\u0631\u064A\u0629 \u0648\u0627\u0639\u0631\u0636\u0647\u0627 \u0641\u064A \u062C\u062F\u0648\u0644 HTML \u0645\u0646\u0633\u0642 RTL \u0645\u0639 \u0639\u0646\u0627\u0648\u064A\u0646 <h3> \u0648\u0642\u0627\u0626\u0645\u0629 \u0645\u0644\u062E\u0635\u0629:

"""
${targetText}
"""`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || "", "extract", {
          summaryNote: "\u062A\u0645 \u0627\u0633\u062A\u062E\u0631\u0627\u062C \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0648\u062A\u0646\u0633\u064A\u0642\u0647\u0627 \u0641\u064A \u062C\u062F\u0648\u0644 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "chat": {
        const userPrompt = req.prompt?.trim() || req.text?.trim() || "";
        if (!userPrompt) {
          throw Object.assign(new Error("\u064A\u0631\u062C\u0649 \u0643\u062A\u0627\u0628\u0629 \u0633\u0624\u0627\u0644\u0643 \u0623\u0648 \u0637\u0644\u0628\u0643 \u0641\u064A \u0627\u0644\u0645\u062D\u0627\u062F\u062B\u0629."), { statusCode: 400 });
        }
        const historyFormatted = (req.messages || []).map((m) => `${m.role === "user" ? "\u0627\u0644\u0645\u0633\u062A\u062E\u062F\u0645" : "\u0627\u0644\u0645\u0633\u0627\u0639\u062F"}: ${m.content}`).join("\n");
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0633\u064A\u0627\u0642 \u0627\u0644\u0645\u0633\u062A\u0646\u062F \u0627\u0644\u062D\u0627\u0644\u064A:
"""
${(req.documentContext || "").slice(0, 1e4)}
"""

\u0633\u062C\u0644 \u0627\u0644\u0645\u062D\u0627\u062F\u062B\u0629:
${historyFormatted}

\u0637\u0644\u0628 \u0627\u0644\u0645\u0633\u062A\u062E\u062F\u0645:
${userPrompt}`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || "", "chat", {
          summaryNote: "\u062A\u0645\u062A \u0627\u0644\u0625\u062C\u0627\u0628\u0629 \u0648\u062A\u062C\u0647\u064A\u0632 \u0627\u0644\u0635\u064A\u0627\u063A\u0629 \u0639\u0628\u0631 Gemini AI \u2713"
        });
      }
      case "excel_formula":
      case "excel_explain_formula":
      case "excel_clean_data":
      case "excel_smart_fill":
      case "excel_analyze": {
        const targetText = req.text?.trim() || req.documentContext?.trim() || "";
        const prompt = req.prompt?.trim() || "";
        const taskLabels = {
          excel_formula: "\u062A\u0648\u0644\u064A\u062F \u0635\u064A\u063A\u0629 \u0625\u0643\u0633\u0644 \u062F\u0642\u064A\u0642\u0629 (SUM/AVERAGE/IF/VLOOKUP/COUNTIF)",
          excel_explain_formula: "\u0634\u0631\u062D \u0627\u0644\u0645\u0639\u0627\u062F\u0644\u0627\u062A \u0648\u0627\u0643\u062A\u0634\u0627\u0641 \u0623\u062E\u0637\u0627\u0621 \u0627\u0644\u0635\u064A\u063A \u0648\u062A\u0635\u062D\u064A\u062D\u0647\u0627",
          excel_clean_data: "\u062A\u0646\u0638\u064A\u0641 \u0627\u0644\u0628\u064A\u0627\u0646\u0627\u062A \u0648\u0625\u0632\u0627\u0644\u0629 \u0627\u0644\u062A\u0643\u0631\u0627\u0631 \u0648\u062A\u0646\u0633\u064A\u0642 \u0627\u0644\u0623\u0631\u0642\u0627\u0645 \u0648\u0627\u0644\u0639\u0645\u0644\u0627\u062A",
          excel_smart_fill: "\u0627\u0642\u062A\u0631\u0627\u062D \u0627\u0644\u062A\u0639\u0628\u0626\u0629 \u0627\u0644\u0630\u0643\u064A\u0629 \u0644\u0644\u062E\u0644\u0627\u064A\u0627 \u0648\u0627\u0644\u0635\u0641\u0648\u0641 \u0648\u0627\u0644\u0623\u0639\u0645\u062F\u0629",
          excel_analyze: "\u062A\u0644\u062E\u064A\u0635 \u0627\u0644\u062C\u062F\u0648\u0644 \u0648\u0627\u0633\u062A\u062E\u0631\u0627\u062C \u0627\u0644\u0623\u0646\u0645\u0627\u0637 \u0648\u0627\u0642\u062A\u0631\u0627\u062D \u0627\u0644\u0631\u0633\u0645 \u0627\u0644\u0628\u064A\u0627\u0646\u064A \u0627\u0644\u0645\u0646\u0627\u0633\u0628"
        };
        const response = await generateWithRetry(ai, {
          model,
          contents: `\u0623\u0646\u062A \u062E\u0628\u064A\u0631 \u062C\u062F\u0627\u0648\u0644 Excel \u0648\u0628\u064A\u0627\u0646\u0627\u062A \u0645\u0627\u0644\u064A\u0629 \u0648\u0625\u062D\u0635\u0627\u0626\u064A\u0629 \u0628\u0627\u0644\u0644\u063A\u0629 \u0627\u0644\u0639\u0631\u0628\u064A\u0629.
\u0627\u0644\u0645\u0647\u0645\u0629 \u0627\u0644\u0645\u0637\u0644\u0648\u0628\u0629: ${taskLabels[req.action] || req.action}
\u0627\u0644\u0637\u0644\u0628 \u0627\u0644\u062E\u0627\u0635 (\u0625\u0646 \u0648\u062C\u062F): ${prompt || "\u062A\u062D\u0644\u064A\u0644 \u0648\u062A\u0646\u0641\u064A\u0630 \u0648\u0641\u0642 \u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u0646\u0637\u0627\u0642"}
\u0628\u064A\u0627\u0646\u0627\u062A \u0627\u0644\u0646\u0637\u0627\u0642 / \u0627\u0644\u062E\u0644\u0627\u064A\u0627:
"""
${targetText.slice(0, 6e3)}
"""
\u0623\u0639\u062F \u0627\u0644\u0625\u062C\u0627\u0628\u0629 \u0628\u0635\u064A\u063A\u0629 HTML \u0639\u0631\u0628\u064A RTL \u0645\u062E\u062A\u0635\u0631\u0629 \u0648\u0645\u0646\u0638\u0645\u0629 \u0641\u064A \u062C\u062F\u0648\u0644 HTML \u064A\u0648\u0636\u062D \u0627\u0644\u062E\u0644\u0627\u064A\u0627/\u0627\u0644\u0635\u064A\u063A\u0629/\u0627\u0644\u0646\u062A\u064A\u062C\u0629 \u0623\u0648 \u0627\u0644\u062A\u0648\u0635\u064A\u0629 \u0628\u062F\u0642\u0629.`,
          config: {
            systemInstruction: STRICT_RTL_PRINT_HTML_SYSTEM_INSTRUCTION
          }
        });
        return buildHtmlResponse(response.text || targetText, req.action, {
          summaryNote: `\u062A\u0645 \u062A\u0646\u0641\u064A\u0630 (${taskLabels[req.action]}) \u0639\u0628\u0631 Gemini AI \u2713`
        });
      }
      default:
        throw Object.assign(new Error(`\u0625\u062C\u0631\u0627\u0621 \u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A \u063A\u064A\u0631 \u0645\u062F\u0639\u0648\u0645: ${req.action}`), { statusCode: 400 });
    }
  } catch (err) {
    const status = err?.status || err?.statusCode || 500;
    const rawMsg = String(err?.message || "");
    if (status === 403 || status === 400 || /API_KEY_INVALID|PERMISSION_DENIED/i.test(rawMsg)) {
      err.message = "\u062A\u0639\u0630\u0631 \u0627\u0644\u062A\u062D\u0642\u0642 \u0645\u0646 \u0645\u0641\u062A\u0627\u062D Gemini API. \u064A\u0631\u062C\u0649 \u0627\u0644\u062A\u0623\u0643\u062F \u0645\u0646 \u062A\u0647\u064A\u0626\u0629 \u0627\u0644\u0645\u0641\u062A\u0627\u062D \u0641\u064A Settings > Secrets.";
    } else if (status === 429 || /RESOURCE_EXHAUSTED/i.test(rawMsg)) {
      err.message = "\u062A\u0645 \u062A\u062C\u0627\u0648\u0632 \u062D\u062F \u0627\u0644\u0637\u0644\u0628\u0627\u062A \u0627\u0644\u0645\u0624\u0642\u062A \u0644\u0648\u0627\u062C\u0647\u0629 Gemini API. \u064A\u0631\u062C\u0649 \u0627\u0644\u0645\u062D\u0627\u0648\u0644\u0629 \u0628\u0639\u062F \u0642\u0644\u064A\u0644 \u0623\u0648 \u0645\u0631\u0627\u062C\u0639\u0629 Settings > Secrets.";
    } else if (status === 404 || /NOT_FOUND/i.test(rawMsg)) {
      err.message = "\u0627\u0644\u0646\u0645\u0648\u0630\u062C \u0627\u0644\u0645\u0637\u0644\u0648\u0628 \u063A\u064A\u0631 \u0645\u062A\u0627\u062D \u062D\u0627\u0644\u064A\u0627\u064B \u0641\u064A Gemini API.";
    }
    throw err;
  }
}

// server.ts
async function startServer() {
  const app = (0, import_express.default)();
  const PORT = 3e3;
  app.use(import_express.default.json({ limit: "35mb" }));
  app.get("/api/health", (req, res) => {
    res.json({ status: "ok", aiAvailable: isPdfOcrAiConfigured() });
  });
  app.get("/api/download-app", async (req, res) => {
    try {
      const zip = new import_jszip.default();
      const rootDir = process.cwd();
      const addDirToZip = (currentDir, relativePath = "") => {
        const entries = import_fs.default.readdirSync(currentDir, { withFileTypes: true });
        for (const entry of entries) {
          const fullPath = import_path.default.join(currentDir, entry.name);
          const rel = relativePath ? `${relativePath}/${entry.name}` : entry.name;
          if (entry.name === "node_modules" || entry.name === ".git" || entry.name === ".aistudio" || entry.name === "dist" || entry.name === ".env") {
            continue;
          }
          if (entry.isDirectory()) {
            addDirToZip(fullPath, rel);
          } else if (entry.isFile()) {
            const data = import_fs.default.readFileSync(fullPath);
            zip.file(rel, data);
          }
        }
      };
      addDirToZip(rootDir);
      const zipBuffer = await zip.generateAsync({
        type: "nodebuffer",
        compression: "DEFLATE",
        compressionOptions: { level: 6 }
      });
      res.setHeader("Content-Type", "application/zip");
      res.setHeader("Content-Disposition", 'attachment; filename="word-excel-pro-app.zip"');
      res.send(zipBuffer);
    } catch (err) {
      console.error("Error creating app zip:", err);
      res.status(500).json({ error: "\u0641\u0634\u0644 \u062A\u0635\u062F\u064A\u0631 \u062D\u0632\u0645\u0629 \u0627\u0644\u062A\u0637\u0628\u064A\u0642" });
    }
  });
  app.get("/api/download-apk", (req, res) => {
    res.redirect("https://github.com/YENENIDCRAD26/word-xlsx-mazen-docx/releases/download/apk-latest/Word-Excel-Suite.apk");
  });
  app.post("/api/proofread", async (req, res) => {
    try {
      const { text } = req.body;
      if (!text || typeof text !== "string") {
        return res.status(400).json({ error: "\u0627\u0644\u0646\u0635 \u0645\u0637\u0644\u0648\u0628 \u0644\u0644\u062A\u062F\u0642\u064A\u0642 \u0627\u0644\u0644\u063A\u0648\u064A" });
      }
      const result = await proofreadWithGemini(text);
      res.json(result);
    } catch (err) {
      console.warn("Proofread API quota/error fallback to rules:", err?.message || err);
      const result = ruleBasedArabicProofread(req.body?.text || "");
      res.json(result);
    }
  });
  app.post("/api/autocomplete", async (req, res) => {
    try {
      const { text } = req.body;
      if (!text || typeof text !== "string") {
        return res.status(400).json({ error: "\u0627\u0644\u0646\u0635 \u0645\u0637\u0644\u0648\u0628 \u0644\u0644\u0625\u0643\u0645\u0627\u0644 \u0627\u0644\u062A\u0644\u0642\u0627\u0626\u064A" });
      }
      const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
      const apiKey = rawKey && rawKey !== "MY_GEMINI_API_KEY" ? rawKey : "";
      if (!apiKey) {
        return res.status(503).json({ error: "\u0645\u0641\u062A\u0627\u062D Gemini API \u063A\u064A\u0631 \u0645\u0647\u064A\u0623 \u0641\u064A \u0627\u0644\u062E\u0627\u062F\u0645. \u064A\u0631\u062C\u0649 \u0625\u0636\u0627\u0641\u0629 GEMINI_API_KEY \u0645\u0646 Settings > Secrets." });
      }
      const ai = new import_genai5.GoogleGenAI({
        apiKey,
        httpOptions: { headers: { "User-Agent": "aistudio-build" } }
      });
      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: `\u0623\u0646\u062A \u0645\u0633\u0627\u0639\u062F \u0630\u0643\u064A \u0648\u0645\u062A\u062E\u0635\u0635 \u0641\u064A \u0635\u064A\u0627\u063A\u0629 \u0648\u062A\u062D\u0631\u064A\u0631 \u0627\u0644\u0645\u0633\u062A\u0646\u062F\u0627\u062A \u0627\u0644\u0642\u0627\u0646\u0648\u0646\u064A\u0629 \u0648\u0627\u0644\u0625\u062F\u0627\u0631\u064A\u0629 \u0648\u0627\u0644\u0634\u0631\u0639\u064A\u0629 \u0628\u0627\u0644\u0644\u063A\u0629 \u0627\u0644\u0639\u0631\u0628\u064A\u0629 \u0627\u0644\u0641\u0635\u062D\u0649. \u0623\u0643\u0645\u0644 \u0627\u0644\u062C\u0645\u0644\u0629 \u0623\u0648 \u0627\u0644\u0641\u0642\u0631\u0629 \u0627\u0644\u062A\u0627\u0644\u064A\u0629 \u0628\u0639\u0628\u0627\u0631\u0629 \u0628\u0644\u064A\u063A\u0629 \u0648\u0645\u062A\u0633\u0642\u0629 \u0633\u064A\u0627\u0642\u064A\u0627\u064B (\u0623\u0639\u0637\u0650 \u0641\u0642\u0637 \u0627\u0644\u0646\u0635 \u0627\u0644\u0645\u0643\u0645\u0644 \u0628\u062F\u0648\u0646 \u0645\u0642\u062F\u0645\u0627\u062A \u0648\u0628\u0637\u0648\u0644 5 \u0625\u0644\u0649 15 \u0643\u0644\u0645\u0629):

${text}`
      });
      const completion = response.text?.trim() || "";
      res.json({ completion });
    } catch (err) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error("Autocomplete API error:", err);
      }
      res.status(status).json({ error: err?.message || "\u062A\u0639\u0630\u0631 \u062A\u0646\u0641\u064A\u0630 \u0627\u0644\u0625\u0643\u0645\u0627\u0644 \u0627\u0644\u062A\u0644\u0642\u0627\u0626\u064A" });
    }
  });
  app.post("/api/gemini-review", async (req, res) => {
    try {
      const { text, style } = req.body;
      const targetStylePrompt = style === "creative" ? "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0641\u0642\u0631\u0629 \u0628\u0623\u0633\u0644\u0648\u0628 \u0623\u062F\u0628\u064A \u0628\u0644\u064A\u063A\u060C \u0631\u0641\u064A\u0639 \u0627\u0644\u0645\u0633\u062A\u0648\u0649\u060C \u0648\u0625\u0628\u062F\u0627\u0639\u064A \u0645\u0639 \u0627\u0644\u062A\u0634\u0643\u064A\u0644 \u0627\u0644\u0645\u0646\u0627\u0633\u0628." : "\u0623\u0639\u062F \u0635\u064A\u0627\u063A\u0629 \u0627\u0644\u0641\u0642\u0631\u0629 \u0628\u0623\u0633\u0644\u0648\u0628 \u0631\u0633\u0645\u0640\u064A \u062F\u0642\u064A\u0642\u060C \u0642\u0627\u0646\u0648\u0646\u064A\u060C \u0648\u0625\u062F\u0627\u0631\u064A \u0631\u0635\u064A\u0646 \u064A\u062A\u0648\u0627\u0641\u0642 \u0645\u0639 \u0627\u0644\u0645\u0639\u0627\u064A\u064A\u0631 \u0627\u0644\u062D\u0643\u0648\u0645\u064A\u0629 \u0648\u0627\u0644\u0642\u0636\u0627\u0626\u064A\u0629.";
      const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
      const apiKey = rawKey && rawKey !== "MY_GEMINI_API_KEY" ? rawKey : "";
      if (!apiKey) {
        return res.status(503).json({ error: "\u0645\u0641\u062A\u0627\u062D Gemini API \u063A\u064A\u0631 \u0645\u0647\u064A\u0623 \u0641\u064A \u0627\u0644\u062E\u0627\u062F\u0645. \u064A\u0631\u062C\u0649 \u0625\u0636\u0627\u0641\u0629 GEMINI_API_KEY \u0645\u0646 Settings > Secrets." });
      }
      const ai = new import_genai5.GoogleGenAI({
        apiKey,
        httpOptions: { headers: { "User-Agent": "aistudio-build" } }
      });
      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: `${targetStylePrompt}

\u0627\u0644\u0646\u0635 \u0627\u0644\u0623\u0635\u0644\u064A:
${text || "\u0637\u0644\u0628 \u0627\u0639\u062A\u0645\u0627\u062F \u0648\u062A\u0637\u0628\u064A\u0642 \u0627\u0644\u0625\u062C\u0631\u0627\u0621\u0627\u062A \u0627\u0644\u0642\u0636\u0627\u0626\u064A\u0629 \u0627\u0644\u0625\u062F\u0627\u0631\u064A\u0629"}

\u0623\u0639\u062F \u0627\u0644\u0635\u064A\u0627\u063A\u0629 \u0645\u0628\u0627\u0634\u0631\u0629 \u0641\u0642\u0637 \u062F\u0648\u0646 \u0623\u064A \u0645\u0642\u062F\u0645\u0627\u062A \u0623\u0648 \u0634\u0631\u062D:`
      });
      const suggestion = response.text?.trim() || text;
      res.json({ suggestion });
    } catch (err) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error("Gemini Review API error:", err);
      }
      res.status(status).json({ error: err?.message || "\u062A\u0639\u0630\u0631 \u0627\u0644\u0645\u0631\u0627\u062C\u0639\u0629 \u0639\u0628\u0631 \u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A" });
    }
  });
  app.post("/api/ai-insert", async (req, res) => {
    try {
      const { prompt } = req.body;
      const rawKey = (process.env.GEMINI_API_KEY || process.env.API_KEY || "").trim();
      const apiKey = rawKey && rawKey !== "MY_GEMINI_API_KEY" ? rawKey : "";
      if (!apiKey) {
        return res.status(503).json({ error: "\u0645\u0641\u062A\u0627\u062D Gemini API \u063A\u064A\u0631 \u0645\u0647\u064A\u0623 \u0641\u064A \u0627\u0644\u062E\u0627\u062F\u0645. \u064A\u0631\u062C\u0649 \u0625\u0636\u0627\u0641\u0629 GEMINI_API_KEY \u0645\u0646 Settings > Secrets." });
      }
      const ai = new import_genai5.GoogleGenAI({
        apiKey,
        httpOptions: { headers: { "User-Agent": "aistudio-build" } }
      });
      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: `\u0623\u0646\u062A \u0645\u0633\u0627\u0639\u062F \u0630\u0643\u064A \u0644\u0644\u0645\u062D\u0631\u0631. \u0642\u0645 \u0628\u062A\u0648\u0644\u064A\u062F \u0645\u062D\u062A\u0648\u0649 HTML (\u0628\u062F\u0648\u0646 \u0639\u0644\u0627\u0645\u0627\u062A html/body) \u0644\u0644\u0637\u0644\u0628 \u0627\u0644\u062A\u0627\u0644\u064A: ${prompt}`
      });
      res.json({ html: response.text?.trim() || "" });
    } catch (err) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error("AI Insert API error:", err);
      }
      res.status(status).json({ error: err?.message || "Failed to generate AI content" });
    }
  });
  app.post("/api/ai-assets", async (req, res) => {
    try {
      const { category, contextText, prompt, mode } = req.body || {};
      const assets = await generateAiAssets({
        category,
        contextText,
        prompt,
        mode
      });
      res.json({ assets });
    } catch (err) {
      const status = err?.statusCode || err?.status || 500;
      if (status >= 500 && status !== 503) {
        console.error("AI Assets endpoint error:", err);
      }
      res.status(status).json({
        error: err?.message || "\u062A\u0639\u0630\u0631 \u0627\u0644\u0627\u062A\u0635\u0627\u0644 \u0628\u0645\u062D\u0631\u0643 \u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A \u0644\u062A\u0648\u0644\u064A\u062F \u0627\u0644\u0645\u0632\u0627\u064A\u0627."
      });
    }
  });
  app.post("/api/pdf-ocr", async (req, res) => {
    try {
      const { pages } = req.body || {};
      const resultPages = await ocrPdfPagesWithGemini(pages);
      res.json({ pages: resultPages });
    } catch (err) {
      const status = err?.statusCode || err?.status || 500;
      if (status >= 500 && status !== 503) {
        console.error("PDF OCR endpoint error:", err);
      }
      res.status(status).json({
        error: err?.message || "\u062A\u0639\u0630\u0631 \u0642\u0631\u0627\u0621\u0629 \u0635\u0641\u062D\u0627\u062A PDF \u0639\u0628\u0631 \u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A."
      });
    }
  });
  app.post("/api/ai/document", async (req, res) => {
    try {
      const { action, text, style, prompt, category, documentContext, messages } = req.body || {};
      if (!action) {
        return res.status(400).json({ error: "\u062D\u0642\u0644 \u0627\u0644\u0625\u062C\u0631\u0627\u0621 (action) \u0645\u0637\u0644\u0648\u0628" });
      }
      const response = await processWordAiRequest({
        action,
        text,
        style,
        prompt,
        category,
        documentContext,
        messages
      });
      res.json(response);
    } catch (err) {
      const status = err?.status || err?.statusCode || 500;
      if (status >= 500 && status !== 503) {
        console.error("Word AI endpoint error:", err);
      }
      res.status(status).json({
        error: err?.message || "\u062A\u0639\u0630\u0631 \u0645\u0639\u0627\u0644\u062C\u0629 \u0637\u0644\u0628 \u0627\u0644\u0630\u0643\u0627\u0621 \u0627\u0644\u0627\u0635\u0637\u0646\u0627\u0639\u064A \u0644\u0644\u0645\u0633\u062A\u0646\u062F."
      });
    }
  });
  const httpServer = import_http.default.createServer(app);
  if (process.env.NODE_ENV !== "production") {
    const vite = await (0, import_vite.createServer)({
      server: {
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR === "true" ? false : { server: httpServer }
      },
      appType: "spa"
    });
    app.use(vite.middlewares);
  } else {
    const distPath = import_path.default.join(process.cwd(), "dist");
    app.use(import_express.default.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(import_path.default.join(distPath, "index.html"));
    });
  }
  setupCollaborationServer(httpServer);
  httpServer.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}
startServer();
//# sourceMappingURL=server.cjs.map
