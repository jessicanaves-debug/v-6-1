// Gera apresentação .pptx mensal de Brand Bidding seguindo template Branddi
import pptxgen from "pptxgenjs";

// ─── Tipos ────────────────────────────────────────────────────────────────────

export interface BigNumbers {
  identificados: string;
  inativos: string;
  ocorrencias: string;
  notificados: string;
  resolvidos: string;
  notificacoesEnviadas: string;
}

export interface TratativaRow {
  agressor: string;
  agressividade: string;
  termos: string;
  topLeilao: "sim" | "nao" | "—";
  notificacoes: string;
  ultimaComunicacao: string;
  respondeu: "sim" | "nao" | "—";
  observacao: string;
}

export interface ResolvidoEntry {
  domain: string;
}

export interface ProximoPasso {
  text: string;
  enabled: boolean;
}

export interface PresentationData {
  clientName: string;
  monthYear: string;
  bigNumbers: BigNumbers;
  bigNumbersAnalysis: string;
  branddiScoreImage: string | null;
  branddiScoreAnalysis: string;
  agressoresTotalImage: string | null;
  agressoresTotalAnalysis: string;
  agressoresSemanalImage: string | null;
  agressoresSemanalAnalysis: string;
  heatmapImage: string | null;
  heatmapAnalysis: string;
  tratativas: TratativaRow[];
  resolvedTitle: string;
  resolved: ResolvidoEntry[];
  proximosPassos: ProximoPasso[];
}

// ─── Cores ────────────────────────────────────────────────────────────────────

const COLORS = {
  primary: "0D3349",
  primaryDark: "082640",
  cyan: "4DC0C9",
  cyanLight: "9FD9DD",
  white: "FFFFFF",
  textDark: "1A1A1A",
  textMuted: "6B7280",
  border: "E5E7EB",
  bgLight: "F8FAFB",
  success: "10B981",
};

const FONT_HEADING = "Calibri";
const FONT_BODY = "Calibri";

async function loadAsset(path: string): Promise<string | null> {
  try {
    const res = await fetch(path);
    if (!res.ok) return null;
    const blob = await res.blob();
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  } catch {
    return null;
  }
}

function addSlideChrome(slide: pptxgen.Slide, logoBase64: string | null, bgBase64: string | null) {
  if (bgBase64) {
    slide.addImage({
      data: bgBase64,
      x: 0, y: 0, w: 13.333, h: 7.5,
      sizing: { type: "cover", w: 13.333, h: 7.5 },
    });
  }
  if (logoBase64) {
    slide.addImage({ data: logoBase64, x: 0.4, y: 0.3, w: 0.45, h: 0.45 });
  }
  slide.addText("branddi", {
    x: 0.9, y: 0.32, w: 1.2, h: 0.4,
    fontFace: FONT_HEADING, fontSize: 14, bold: true, color: COLORS.primary,
  });
}

function addContentTitle(slide: pptxgen.Slide, title: string, periodo?: string) {
  slide.addText(title, {
    x: 0.4, y: 0.9, w: 8, h: 0.5,
    fontFace: FONT_HEADING, fontSize: 22, bold: true, color: COLORS.primary,
  });
  if (periodo) {
    slide.addText(`Período: ${periodo}`, {
      x: 9.5, y: 0.95, w: 3.5, h: 0.4,
      fontFace: FONT_BODY, fontSize: 11, color: COLORS.textMuted, align: "right",
    });
  }
}

// SLIDE 1 — Capa
function addCoverSlide(pptx: pptxgen, data: PresentationData, coverBg: string | null, logo: string | null) {
  const slide = pptx.addSlide();

  if (coverBg) {
    slide.addImage({ data: coverBg, x: 0, y: 0, w: 13.333, h: 7.5, sizing: { type: "cover", w: 13.333, h: 7.5 } });
  } else {
    slide.background = { color: COLORS.primary };
  }

  // Lado direito branco
  slide.addShape("rect", {
    x: 7.5, y: 0, w: 5.833, h: 7.5,
    fill: { color: COLORS.white }, line: { type: "none" },
  });

  if (logo) {
    slide.addImage({ data: logo, x: 0.5, y: 0.4, w: 0.5, h: 0.5 });
  }
  slide.addText("branddi", {
    x: 1.05, y: 0.42, w: 1.5, h: 0.4,
    fontFace: FONT_HEADING, fontSize: 16, bold: true, color: COLORS.white,
  });

  slide.addText("Status Mensal", {
    x: 0.6, y: 3.0, w: 7, h: 0.8,
    fontFace: FONT_HEADING, fontSize: 40, bold: true, color: COLORS.white,
  });

  slide.addText(data.monthYear, {
    x: 0.6, y: 3.9, w: 7, h: 0.5,
    fontFace: FONT_BODY, fontSize: 18, color: COLORS.cyanLight,
  });

  slide.addText(data.clientName.toUpperCase(), {
    x: 7.7, y: 3.0, w: 5.4, h: 1.5,
    fontFace: FONT_HEADING, fontSize: 36, bold: true, color: COLORS.primary,
    align: "center", valign: "middle",
  });
}

// SLIDE 2 — Divisor "Brand Bidding"
function addDividerSlide(pptx: pptxgen, coverBg: string | null, logo: string | null) {
  const slide = pptx.addSlide();

  if (coverBg) {
    slide.addImage({ data: coverBg, x: 0, y: 0, w: 13.333, h: 7.5, sizing: { type: "cover", w: 13.333, h: 7.5 } });
  } else {
    slide.background = { color: COLORS.primary };
  }

  if (logo) slide.addImage({ data: logo, x: 0.5, y: 0.4, w: 0.5, h: 0.5 });
  slide.addText("branddi", {
    x: 1.05, y: 0.42, w: 1.5, h: 0.4,
    fontFace: FONT_HEADING, fontSize: 16, bold: true, color: COLORS.white,
  });

  slide.addText("Brand", {
    x: 1.5, y: 2.7, w: 6, h: 1.2,
    fontFace: FONT_HEADING, fontSize: 60, bold: true, color: COLORS.white,
  });
  slide.addText("Bidding", {
    x: 1.5, y: 3.9, w: 6, h: 1.2,
    fontFace: FONT_HEADING, fontSize: 60, bold: true, color: COLORS.white,
  });
}

// SLIDE 3 — Big Numbers
function addBigNumbersSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Big Numbers", "Toda a parceria");

  const notif = parseInt(data.bigNumbers.notificados) || 0;
  const resolv = parseInt(data.bigNumbers.resolvidos) || 0;
  const taxaSucesso = notif > 0 ? Math.round((resolv / notif) * 100) : 0;

  const numeros = [
    { label: "Agressores Identificados", value: data.bigNumbers.identificados, x: 0.4, y: 1.8 },
    { label: "Inativos", value: data.bigNumbers.inativos, x: 2.6, y: 1.8 },
    { label: "Ocorrências", value: data.bigNumbers.ocorrencias, x: 4.8, y: 1.8 },
    { label: "Notificados", value: data.bigNumbers.notificados, x: 0.4, y: 4.0 },
    { label: "Resolvidos", value: data.bigNumbers.resolvidos, x: 2.6, y: 4.0 },
    { label: "Notificações enviadas", value: data.bigNumbers.notificacoesEnviadas, x: 4.8, y: 4.0 },
  ];

  numeros.forEach((n) => {
    slide.addText(n.value || "—", {
      x: n.x, y: n.y, w: 2, h: 0.9,
      fontFace: FONT_HEADING, fontSize: 38, bold: true, color: COLORS.cyan, align: "center",
    });
    slide.addText(n.label, {
      x: n.x, y: n.y + 0.95, w: 2, h: 0.4,
      fontFace: FONT_BODY, fontSize: 11, color: COLORS.textMuted, align: "center",
    });
  });

  slide.addText(`${taxaSucesso}%`, {
    x: 7.5, y: 1.8, w: 5.5, h: 2.5,
    fontFace: FONT_HEADING, fontSize: 110, bold: true, color: COLORS.cyan, align: "center",
  });
  slide.addText("de sucesso em Takedowns", {
    x: 7.5, y: 4.4, w: 5.5, h: 0.5,
    fontFace: FONT_BODY, fontSize: 14, color: COLORS.textDark, align: "center",
  });

  if (data.bigNumbersAnalysis) {
    slide.addText(data.bigNumbersAnalysis, {
      x: 0.4, y: 6.3, w: 12.5, h: 0.9,
      fontFace: FONT_BODY, fontSize: 11, color: COLORS.textMuted, italic: true,
    });
  }
}

function addBranddiScoreSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Branddi Score");

  slide.addText(
    "O Branddi Score mede a blindagem da marca a partir da agressividade total dos agressores capturados.",
    { x: 0.4, y: 1.5, w: 12.5, h: 0.5, fontFace: FONT_BODY, fontSize: 12, color: COLORS.textDark }
  );

  if (data.branddiScoreImage) {
    slide.addImage({
      data: data.branddiScoreImage,
      x: 0.6, y: 2.2, w: 12.1, h: 3.8,
      sizing: { type: "contain", w: 12.1, h: 3.8 },
    });
  }
  if (data.branddiScoreAnalysis) {
    slide.addText(data.branddiScoreAnalysis, {
      x: 0.4, y: 6.2, w: 12.5, h: 1,
      fontFace: FONT_BODY, fontSize: 11, color: COLORS.textMuted, italic: true,
    });
  }
}

function addAgressoresTotalSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Agressores", "Toda a parceria");

  if (data.agressoresTotalAnalysis) {
    slide.addText(data.agressoresTotalAnalysis, {
      x: 0.4, y: 1.5, w: 12.5, h: 0.7,
      fontFace: FONT_BODY, fontSize: 12, color: COLORS.textDark,
    });
  }
  if (data.agressoresTotalImage) {
    slide.addImage({
      data: data.agressoresTotalImage,
      x: 0.6, y: 2.4, w: 12.1, h: 4.8,
      sizing: { type: "contain", w: 12.1, h: 4.8 },
    });
  }
}

function addAgressoresSemanalSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Agressores", "Últimos 2 meses");

  if (data.agressoresSemanalAnalysis) {
    slide.addText(data.agressoresSemanalAnalysis, {
      x: 0.4, y: 1.5, w: 12.5, h: 0.7,
      fontFace: FONT_BODY, fontSize: 12, color: COLORS.textDark,
    });
  }
  if (data.agressoresSemanalImage) {
    slide.addImage({
      data: data.agressoresSemanalImage,
      x: 0.6, y: 2.4, w: 12.1, h: 4.8,
      sizing: { type: "contain", w: 12.1, h: 4.8 },
    });
  }
}

function addHeatmapSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Heatmap", "Últimos 3 meses");

  if (data.heatmapImage) {
    slide.addImage({
      data: data.heatmapImage,
      x: 0.6, y: 1.6, w: 12.1, h: 4.8,
      sizing: { type: "contain", w: 12.1, h: 4.8 },
    });
  }
  if (data.heatmapAnalysis) {
    slide.addText(data.heatmapAnalysis, {
      x: 0.4, y: 6.5, w: 12.5, h: 0.8,
      fontFace: FONT_BODY, fontSize: 12, color: COLORS.textDark,
    });
  }
}

function addTratativasSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Tratativas em Andamento");
  slide.addText("Agressores: Principais", {
    x: 9.5, y: 1.4, w: 3.5, h: 0.3,
    fontFace: FONT_BODY, fontSize: 10, color: COLORS.textMuted, align: "right",
  });

  const headerStyle = {
    bold: true,
    fontSize: 10,
    color: COLORS.primary,
    fill: { color: COLORS.bgLight },
    fontFace: FONT_HEADING,
    valign: "middle" as const,
    margin: 0.05,
  };
  const cellStyle = {
    fontSize: 9,
    color: COLORS.textDark,
    fontFace: FONT_BODY,
    valign: "middle" as const,
    margin: 0.05,
  };

  const rows: pptxgen.TableRow[] = [
    [
      { text: "Agressor", options: headerStyle },
      { text: "Termos atingidos", options: headerStyle },
      { text: "Top Leilão", options: headerStyle },
      { text: "Notif.", options: headerStyle },
      { text: "Última", options: headerStyle },
      { text: "Resp.", options: headerStyle },
      { text: "Observação", options: headerStyle },
    ],
    ...data.tratativas.slice(0, 6).map((t): pptxgen.TableRow => {
      const checkSim = t.topLeilao === "sim" ? "✓" : t.topLeilao === "nao" ? "✗" : "—";
      const checkResp = t.respondeu === "sim" ? "✓" : t.respondeu === "nao" ? "✗" : "—";
      return [
        { text: `${t.agressividade ? `${t.agressividade} - ` : ""}${t.agressor}`, options: cellStyle },
        { text: t.termos, options: cellStyle },
        { text: checkSim, options: { ...cellStyle, align: "center" as const, color: t.topLeilao === "sim" ? COLORS.success : COLORS.textMuted } },
        { text: t.notificacoes, options: { ...cellStyle, align: "center" as const } },
        { text: t.ultimaComunicacao, options: { ...cellStyle, align: "center" as const } },
        { text: checkResp, options: { ...cellStyle, align: "center" as const, color: t.respondeu === "sim" ? COLORS.success : COLORS.textMuted } },
        { text: t.observacao, options: cellStyle },
      ];
    }),
  ];

  slide.addTable(rows, {
    x: 0.4, y: 1.8, w: 12.5,
    colW: [1.7, 1.7, 0.8, 0.8, 1.0, 0.7, 5.8],
    border: { type: "solid", pt: 0.5, color: COLORS.border },
    autoPage: false,
  });
}

function addResolvidosSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);

  const titulo = data.resolvedTitle || "Agressores resolvidos";
  slide.addText(titulo, {
    x: 0.6, y: 1.2, w: 7, h: 1,
    fontFace: FONT_HEADING, fontSize: 28, bold: true, color: COLORS.primary,
  });

  slide.addText(
    "A Branddi atuou 24/7 em todas as plataformas para Detectar, Classificar e Remover.",
    { x: 0.6, y: 2.3, w: 7, h: 0.8, fontFace: FONT_BODY, fontSize: 13, color: COLORS.textDark }
  );

  slide.addText("Principais resolvidos:", {
    x: 8, y: 1.5, w: 5, h: 0.4,
    fontFace: FONT_HEADING, fontSize: 13, bold: true, color: COLORS.primary,
  });

  const resolvidos = data.resolved.slice(0, 9);
  resolvidos.forEach((r, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    slide.addShape("roundRect", {
      x: 8.2 + col * 1.5,
      y: 2.0 + row * 1.2,
      w: 1.3, h: 1.0,
      fill: { color: COLORS.bgLight },
      line: { color: COLORS.border, width: 0.5 },
      rectRadius: 0.05,
    });
    slide.addText(r.domain, {
      x: 8.2 + col * 1.5,
      y: 2.0 + row * 1.2,
      w: 1.3, h: 1.0,
      fontFace: FONT_BODY, fontSize: 9, color: COLORS.primary,
      align: "center", valign: "middle", bold: true,
    });
  });
}

function addProximosPassosSlide(pptx: pptxgen, data: PresentationData, logo: string | null, bgBase64: string | null) {
  const slide = pptx.addSlide();
  addSlideChrome(slide, logo, bgBase64);
  addContentTitle(slide, "Próximos Passos");

  const enabledSteps = data.proximosPassos.filter((p) => p.enabled);
  enabledSteps.forEach((step, i) => {
    slide.addText(`${i + 1}.`, {
      x: 0.6, y: 1.7 + i * 0.7, w: 0.5, h: 0.5,
      fontFace: FONT_HEADING, fontSize: 16, bold: true, color: COLORS.cyan,
    });
    slide.addText(step.text, {
      x: 1.1, y: 1.7 + i * 0.7, w: 11.5, h: 0.5,
      fontFace: FONT_BODY, fontSize: 13, color: COLORS.textDark,
    });
  });
}

export async function generatePresentationPpt(data: PresentationData): Promise<void> {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_WIDE";
  pptx.title = `Status Mensal - ${data.clientName}`;
  pptx.company = "Branddi";

  const [logoBase64, coverBg, slideBg] = await Promise.all([
    loadAsset("/branding/logo-branddi.png"),
    loadAsset("/branding/cover-bg.png"),
    loadAsset("/branding/slide-bg.png"),
  ]);

  addCoverSlide(pptx, data, coverBg, logoBase64);
  addDividerSlide(pptx, coverBg, logoBase64);
  addBigNumbersSlide(pptx, data, logoBase64, slideBg);
  addBranddiScoreSlide(pptx, data, logoBase64, slideBg);
  addAgressoresTotalSlide(pptx, data, logoBase64, slideBg);
  addAgressoresSemanalSlide(pptx, data, logoBase64, slideBg);
  addHeatmapSlide(pptx, data, logoBase64, slideBg);
  if (data.tratativas.some((t) => t.agressor.trim())) addTratativasSlide(pptx, data, logoBase64, slideBg);
  if (data.resolved.some((r) => r.domain.trim())) addResolvidosSlide(pptx, data, logoBase64, slideBg);
  if (data.proximosPassos.some((p) => p.enabled)) addProximosPassosSlide(pptx, data, logoBase64, slideBg);

  const safeName = (data.clientName || "cliente").toLowerCase().replace(/\s+/g, "-");
  const fileName = `apresentacao-bb-${safeName}-${Date.now()}.pptx`;
  await pptx.writeFile({ fileName });
}
