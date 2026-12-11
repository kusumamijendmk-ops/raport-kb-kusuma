import { GoogleGenAI } from "@google/genai";
import { Groq } from "groq-sdk";
import { NextRequest, NextResponse } from "next/server";

const geminiApiKey = process.env.GEMINI_API_KEY || "";
const groqApiKey = process.env.GROQ_API_KEY || "";

// Initialize Google Gen AI client only when key is present
const googleAi = geminiApiKey ? new GoogleGenAI({ apiKey: geminiApiKey }) : null;

// Initialize Groq client only when key is present
const groq = groqApiKey ? new Groq({ apiKey: groqApiKey }) : null;

const VALID_DEFAULT_GEMINI_MODEL = "gemini-4-hydrogen";
const VALID_DEFAULT_GROQ_MODEL = "llama-3.3-70b-versatile";

const resolveGeminiModel = (requested?: string): string => {
  const m = (requested || "").trim();
  if (
    !m ||
    !m.startsWith("gemini-") ||
    m === "gemini-1.5-flash" ||
    m === "gemini-1.5-pro" ||
    m === "gemini-2.0-flash" ||
    m === "gemini-2.0-pro" ||
    m === "gemini-3.5-flash" ||
    m === "gemini-pro"
  ) {
    return VALID_DEFAULT_GEMINI_MODEL;
  }
  return m;
};

const resolveGroqModel = (requested?: string): string => {
  const m = (requested || "").trim();
  if (!m || m.startsWith("gemini-")) {
    return VALID_DEFAULT_GROQ_MODEL;
  }
  return m;
};

export async function POST(req: NextRequest) {
  try {
    const { prompt, context, provider = "groq", model: requestedModel } = await req.json();

    if (!context || !context.namaSiswa) {
      return NextResponse.json(
        { error: "Nama siswa diperlukan untuk konteks pembuatan catatan." },
        { status: 400 }
      );
    }

    if (!groq && !googleAi) {
      return NextResponse.json(
        { error: "API Key AI (GROQ_API_KEY atau GEMINI_API_KEY) belum dikonfigurasi pada server." },
        { status: 503 }
      );
    }

    const systemInstruction = 
      "Anda adalah seorang konsultan psikologi anak dan kepala sekolah PAUD/TK berpengalaman di Indonesia. " +
      "Tugas Anda adalah menolong guru menyusun narasi 'Catatan Perkembangan Anak' yang mendalam, ramah, objektif, dan suportif. " +
      "Gunakan bahasa Indonesia yang baik, santun, dan menyejukkan bagi orang tua siswa. " +
      "Fokus pada hal-hal positif yang telah dikuasai anak, diikuti dengan saran stimulasi yang dapat dilakukan bersama orang tua di rumah untuk aspek yang masih perlu bimbingan. " +
      "Hindari penggunaan kata sandi teknis yang membingungkan. Berikan keluaran berupa teks narasi bersih siap salin (terdiri dari 2-3 paragraf terstruktur).";

    const fullPrompt = `Buatkan narasi perkembangan anak untuk siswa berikut:
Nama Siswa: ${context.namaSiswa}
Kelas: ${context.namaKelas || "PAUD"}
Tingkat Perkembangan Intrakurikuler:
${JSON.stringify(context.intrakurikuler, null, 2)}

Tingkat Perkembangan Kokurikuler (Projek):
${JSON.stringify(context.kokurikuler, null, 2)}

Petunjuk Tambahan dari Guru: "${prompt || "Anak aktif, ceria, dan bersosialisasi dengan baik."}"

Tolong formulasikan narasi raport komprehensif yang rapi dan menginspirasi orang tua.`;

    let resultText = "";

    const useGroq = Boolean(groq) && (provider === "groq" || !googleAi);
    if (useGroq && groq) {
      const chatCompletion = await groq.chat.completions.create({
        messages: [
          { role: "system", content: systemInstruction },
          { role: "user", content: fullPrompt },
        ],
        model: resolveGroqModel(requestedModel),
        temperature: 0.7,
      });
      resultText = chatCompletion.choices[0]?.message?.content || "";
    } else if (googleAi) {
      const response = await googleAi.models.generateContent({
        model: resolveGeminiModel(requestedModel),
        contents: fullPrompt,
        config: {
          systemInstruction,
          temperature: 0.7,
        },
      });
      resultText = response.text || "";
    } else {
      return NextResponse.json(
        { error: "Penyedia AI yang dipilih belum memiliki API Key yang aktif." },
        { status: 503 }
      );
    }

    if (!resultText) {
      throw new Error("Gagal mendapatkan respon dari AI.");
    }

    return NextResponse.json({ text: resultText });
  } catch (error: any) {
    console.error("AI Generation Error:", error);
    return NextResponse.json(
      { error: error?.message || "Terjadi kesalahan internal server dalam memproses AI." },
      { status: 500 }
    );
  }
}
