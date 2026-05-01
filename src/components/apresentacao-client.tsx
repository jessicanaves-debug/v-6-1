"use client";

import { useState, useEffect } from "react";
import toast from "react-hot-toast";
import {
  ChevronRight, ChevronLeft, Check, Loader2, Plus, Trash2,
  Eye, Presentation, Sparkles, RefreshCw,
} from "lucide-react";
import { cn } from "@/lib/utils";
import {
  generatePresentationPpt,
  type PresentationData,
  type BigNumbers,
  type TratativaRow,
  type ResolvidoEntry,
  type ProximoPasso,
} from "@/lib/generate-pptx";
import { ChartSection, type AnalysisOptions } from "@/components/chart-section";

const STEPS = [
  { id: 1, label: "Dados Gerais" },
  { id: 2, label: "Gráficos" },
  { id: 3, label: "Tratativas & Resolvidos" },
  { id: 4, label: "Preview" },
];

type SlideChartType =
  | "branddi_score"
  | "agressores_total"
  | "agressores_semanal"
  | "heatmap";

function StepIndicator({ current }: { current: number }) {
  return (
    <div className="flex items-center justify-center gap-0 mb-6 flex-wrap">
      {STEPS.map((step, i) => (
        <div key={step.id} className="flex items-center">
          <div className="flex flex-col items-center gap-1.5">
            <div
              className={cn(
                "w-8 h-8 rounded-full flex items-center justify-center text-sm font-semibold border-2 transition-all",
                current > step.id
                  ? "bg-primary border-primary text-white"
                  : current === step.id
                  ? "border-primary text-primary bg-primary/5"
                  : "border-border text-muted-foreground bg-white"
              )}
            >
              {current > step.id ? <Check size={14} /> : step.id}
            </div>
            <span className={cn("text-[11px] font-medium whitespace-nowrap", current === step.id ? "text-primary" : "text-muted-foreground")}>
              {step.label}
            </span>
          </div>
          {i < STEPS.length - 1 && (
            <div className={cn("h-0.5 w-12 mx-1 mt-[-14px] transition-all", current > step.id ? "bg-primary" : "bg-border")} />
          )}
        </div>
      ))}
    </div>
  );
}

function SectionLabel({ number, title }: { number: number; title: string }) {
  return (
    <div className="flex items-center gap-2 mb-3">
      <div className="w-6 h-6 rounded-full bg-primary/10 text-primary text-xs font-bold flex items-center justify-center">
        {number}
      </div>
      <h3 className="font-semibold text-sm text-foreground">{title}</h3>
    </div>
  );
}

const PROXIMOS_PASSOS_DEFAULT: ProximoPasso[] = [
  { text: "Concessão do acesso de leitura à conta do Google Ads", enabled: false },
  { text: "Start em Consultoria de Marketing de Blindagem", enabled: false },
  { text: "Enviaremos o NPS no final da reunião, sua avaliação é importante para que possamos melhorar nossos serviços", enabled: true },
  { text: "Verificar possíveis atualizações de whitelist/safelist", enabled: false },
  { text: "Definirmos os principais concorrentes para monitoramento", enabled: false },
];

export function ApresentacaoMensalClient() {
  const [step, setStep] = useState<1 | 2 | 3 | 4>(1);
  const [generating, setGenerating] = useState(false);

  // Dados gerais
  const [clientName, setClientName] = useState("");
  const [monthYear, setMonthYear] = useState("");

  // Big Numbers
  const [bigNumbers, setBigNumbers] = useState<BigNumbers>({
    identificados: "",
    inativos: "",
    ocorrencias: "",
    notificados: "",
    resolvidos: "",
    notificacoesEnviadas: "",
  });
  const [bigNumbersAnalysis, setBigNumbersAnalysis] = useState("");

  // Imagens + análises de gráficos
  const [bsImage, setBsImage] = useState<File | null>(null);
  const [bsPreview, setBsPreview] = useState("");
  const [bsAnalysis, setBsAnalysis] = useState("");
  const [bsOpts, setBsOpts] = useState<AnalysisOptions | null>(null);
  const [bsLoading, setBsLoading] = useState(false);

  const [atImage, setAtImage] = useState<File | null>(null);
  const [atPreview, setAtPreview] = useState("");
  const [atAnalysis, setAtAnalysis] = useState("");
  const [atOpts, setAtOpts] = useState<AnalysisOptions | null>(null);
  const [atLoading, setAtLoading] = useState(false);

  const [asImage, setAsImage] = useState<File | null>(null);
  const [asPreview, setAsPreview] = useState("");
  const [asAnalysis, setAsAnalysis] = useState("");
  const [asOpts, setAsOpts] = useState<AnalysisOptions | null>(null);
  const [asLoading, setAsLoading] = useState(false);

  const [hmImage, setHmImage] = useState<File | null>(null);
  const [hmPreview, setHmPreview] = useState("");
  const [hmAnalysis, setHmAnalysis] = useState("");
  const [hmOpts, setHmOpts] = useState<AnalysisOptions | null>(null);
  const [hmLoading, setHmLoading] = useState(false);

  // Tratativas
  const [tratativas, setTratativas] = useState<TratativaRow[]>([
    { agressor: "", agressividade: "", termos: "", topLeilao: "—", notificacoes: "", ultimaComunicacao: "", respondeu: "—", observacao: "" },
  ]);

  // Resolvidos
  const [resolvedTitle, setResolvedTitle] = useState("");
  const [resolved, setResolved] = useState<ResolvidoEntry[]>([{ domain: "" }]);

  // Próximos passos
  const [proximosPassos, setProximosPassos] = useState<ProximoPasso[]>(PROXIMOS_PASSOS_DEFAULT);

  useEffect(() => {
    return () => {
      [bsPreview, atPreview, asPreview, hmPreview].forEach((p) => p && URL.revokeObjectURL(p));
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // ── IA ─────────────────────────────────────────────────────────────────────

  async function callAi(file: File, chartType: SlideChartType): Promise<AnalysisOptions | null> {
    const fd = new FormData();
    fd.append("image", file);
    fd.append("chartType", chartType);
    try {
      const res = await fetch("/api/analyze-presentation-chart", { method: "POST", body: fd });
      const json = await res.json();
      if (!json.success) {
        toast.error(json.error || "Erro ao gerar análise.", { duration: 6000 });
        return null;
      }
      return json.data as AnalysisOptions;
    } catch {
      toast.error("Erro de conexão.", { duration: 5000 });
      return null;
    }
  }

  async function setChartImage(
    file: File,
    chartType: SlideChartType,
    setFile: (f: File | null) => void,
    setPreview: (p: string) => void,
    currentPreview: string,
    setLoading: (b: boolean) => void,
    setOpts: (o: AnalysisOptions | null) => void,
    setAnalysis: (s: string) => void
  ) {
    if (currentPreview) URL.revokeObjectURL(currentPreview);
    const url = URL.createObjectURL(file);
    setFile(file);
    setPreview(url);
    setLoading(true);
    setOpts(null);
    const opts = await callAi(file, chartType);
    setLoading(false);
    if (opts) {
      setOpts(opts);
      setAnalysis(opts.exemplo1);
      toast.success("Análise gerada!");
    }
  }

  async function regenerate(
    file: File | null,
    chartType: SlideChartType,
    setLoading: (b: boolean) => void,
    setOpts: (o: AnalysisOptions | null) => void,
    setAnalysis: (s: string) => void
  ) {
    if (!file) return;
    setLoading(true);
    const opts = await callAi(file, chartType);
    setLoading(false);
    if (opts) {
      setOpts(opts);
      setAnalysis(opts.exemplo1);
      toast.success("Novas análises geradas!");
    }
  }

  function clearChart(
    setFile: (f: File | null) => void,
    setPreview: (p: string) => void,
    currentPreview: string,
    setOpts: (o: AnalysisOptions | null) => void,
    setAnalysis: (s: string) => void
  ) {
    if (currentPreview) URL.revokeObjectURL(currentPreview);
    setFile(null);
    setPreview("");
    setOpts(null);
    setAnalysis("");
  }

  // ── Tratativas helpers ─────────────────────────────────────────────────────

  function updateTrat(i: number, field: keyof TratativaRow, value: string) {
    setTratativas((prev) =>
      prev.map((item, idx) => (idx === i ? { ...item, [field]: value } : item))
    );
  }
  function addTrat() {
    setTratativas((prev) => [
      ...prev,
      { agressor: "", agressividade: "", termos: "", topLeilao: "—", notificacoes: "", ultimaComunicacao: "", respondeu: "—", observacao: "" },
    ]);
  }
  function removeTrat(i: number) {
    setTratativas((prev) => prev.filter((_, idx) => idx !== i));
  }

  function updateResolved(i: number, value: string) {
    setResolved((prev) => prev.map((item, idx) => (idx === i ? { domain: value } : item)));
  }
  function addResolved() {
    setResolved((prev) => [...prev, { domain: "" }]);
  }
  function removeResolved(i: number) {
    setResolved((prev) => prev.filter((_, idx) => idx !== i));
  }

  function toggleProximo(i: number) {
    setProximosPassos((prev) =>
      prev.map((p, idx) => (idx === i ? { ...p, enabled: !p.enabled } : p))
    );
  }
  function updateProximoText(i: number, text: string) {
    setProximosPassos((prev) =>
      prev.map((p, idx) => (idx === i ? { ...p, text } : p))
    );
  }
  function addProximo() {
    setProximosPassos((prev) => [...prev, { text: "", enabled: true }]);
  }
  function removeProximo(i: number) {
    setProximosPassos((prev) => prev.filter((_, idx) => idx !== i));
  }

  // ── Gerar PPT ──────────────────────────────────────────────────────────────

  async function fileToDataUrl(file: File | null): Promise<string | null> {
    if (!file) return null;
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  async function downloadPpt() {
    setGenerating(true);
    try {
      const [bsImg, atImg, asImg, hmImg] = await Promise.all([
        fileToDataUrl(bsImage),
        fileToDataUrl(atImage),
        fileToDataUrl(asImage),
        fileToDataUrl(hmImage),
      ]);

      const data: PresentationData = {
        clientName,
        monthYear,
        bigNumbers,
        bigNumbersAnalysis,
        branddiScoreImage: bsImg,
        branddiScoreAnalysis: bsAnalysis,
        agressoresTotalImage: atImg,
        agressoresTotalAnalysis: atAnalysis,
        agressoresSemanalImage: asImg,
        agressoresSemanalAnalysis: asAnalysis,
        heatmapImage: hmImg,
        heatmapAnalysis: hmAnalysis,
        tratativas: tratativas.filter((t) => t.agressor.trim()),
        resolvedTitle,
        resolved: resolved.filter((r) => r.domain.trim()),
        proximosPassos,
      };

      await generatePresentationPpt(data);
      toast.success("Apresentação gerada!");
    } catch (err) {
      console.error(err);
      toast.error("Erro ao gerar apresentação.");
    } finally {
      setGenerating(false);
    }
  }

  // ── Renderização dos passos ────────────────────────────────────────────────

  function renderStep1() {
    const notif = parseInt(bigNumbers.notificados) || 0;
    const resolv = parseInt(bigNumbers.resolvidos) || 0;
    const taxaSucesso = notif > 0 ? Math.round((resolv / notif) * 100) : 0;

    return (
      <div className="space-y-5">
        {/* Identificação */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={0} title="Identificação" />
          <div className="grid grid-cols-2 gap-4">
            <div>
              <label className="block text-xs text-muted-foreground mb-1">Nome do cliente</label>
              <input
                type="text" value={clientName} onChange={(e) => setClientName(e.target.value)}
                placeholder="Ex: PACCO"
                className="w-full rounded-lg border border-border px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
              />
            </div>
            <div>
              <label className="block text-xs text-muted-foreground mb-1">Mês | Ano</label>
              <input
                type="text" value={monthYear} onChange={(e) => setMonthYear(e.target.value)}
                placeholder="Ex: Março | 2026"
                className="w-full rounded-lg border border-border px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
              />
            </div>
          </div>
        </div>

        {/* Big Numbers */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={1} title="Big Numbers (Toda a parceria)" />
          <p className="text-xs text-muted-foreground mb-3 italic">
            Pegue os indicadores diretamente do dashboard da Branddi (filtro do onboarding até o último dia monitorado).
          </p>
          <div className="grid grid-cols-3 gap-3">
            {(
              [
                { key: "identificados", label: "Identificados" },
                { key: "inativos", label: "Inativos" },
                { key: "ocorrencias", label: "Ocorrências" },
                { key: "notificados", label: "Notificados" },
                { key: "resolvidos", label: "Resolvidos" },
                { key: "notificacoesEnviadas", label: "Notificações Enviadas" },
              ] as { key: keyof BigNumbers; label: string }[]
            ).map(({ key, label }) => (
              <div key={key}>
                <label className="block text-xs text-muted-foreground mb-1">{label}</label>
                <input
                  type="number" min="0" value={bigNumbers[key]}
                  onChange={(e) => setBigNumbers((prev) => ({ ...prev, [key]: e.target.value }))}
                  placeholder="—"
                  className="w-full rounded-lg border border-border px-3 py-2 text-sm text-center font-semibold focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                />
              </div>
            ))}
          </div>

          {/* Taxa calculada */}
          {notif > 0 && (
            <div className="mt-4 rounded-lg bg-primary/5 border border-primary/10 px-4 py-3 flex items-center justify-between">
              <div>
                <p className="text-xs font-medium text-muted-foreground uppercase tracking-wide">
                  Taxa de Sucesso (calculada)
                </p>
                <p className="text-xs text-muted-foreground mt-0.5">
                  {resolv} resolvidos ÷ {notif} notificados
                </p>
              </div>
              <p className="text-3xl font-bold text-primary">{taxaSucesso}%</p>
            </div>
          )}

          <div className="mt-4">
            <label className="block text-xs text-muted-foreground mb-1">
              Análise / legenda da seção <span className="font-normal">(opcional)</span>
            </label>
            <textarea
              value={bigNumbersAnalysis} onChange={(e) => setBigNumbersAnalysis(e.target.value)}
              rows={2}
              placeholder="Ex: Mantemos uma blindagem efetiva, com taxa elevada de sucesso nas tratativas..."
              className="w-full rounded-lg border border-border px-3 py-2 text-sm resize-none focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
            />
          </div>
        </div>

        <div className="flex justify-end pt-1">
          <button
            onClick={() => setStep(2)}
            disabled={!clientName.trim() || !monthYear.trim()}
            className="flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-semibold bg-primary text-white hover:bg-primary/90 transition-all shadow-sm disabled:opacity-60 disabled:cursor-not-allowed"
          >
            Próximo<ChevronRight size={15} />
          </button>
        </div>
      </div>
    );
  }

  function renderStep2() {
    return (
      <div className="space-y-5">
        {/* Branddi Score */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={2} title="Branddi Score" />
          <ChartSection
            slot="agressores"
            uploadLabel="Print do gráfico Branddi Score"
            preview={bsPreview}
            analysisText={bsAnalysis}
            options={bsOpts}
            loading={bsLoading}
            onFile={(f) => setChartImage(f, "branddi_score", setBsImage, setBsPreview, bsPreview, setBsLoading, setBsOpts, setBsAnalysis)}
            onClear={() => clearChart(setBsImage, setBsPreview, bsPreview, setBsOpts, setBsAnalysis)}
            onSelectAnalysis={setBsAnalysis}
            onEditAnalysis={setBsAnalysis}
            onRegenerate={() => regenerate(bsImage, "branddi_score", setBsLoading, setBsOpts, setBsAnalysis)}
          />
        </div>

        {/* Agressores Total */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={3} title="Agressores - Visão Total/Mensal" />
          <ChartSection
            slot="agressores"
            uploadLabel="Print do gráfico de Agressores (visão total)"
            preview={atPreview}
            analysisText={atAnalysis}
            options={atOpts}
            loading={atLoading}
            onFile={(f) => setChartImage(f, "agressores_total", setAtImage, setAtPreview, atPreview, setAtLoading, setAtOpts, setAtAnalysis)}
            onClear={() => clearChart(setAtImage, setAtPreview, atPreview, setAtOpts, setAtAnalysis)}
            onSelectAnalysis={setAtAnalysis}
            onEditAnalysis={setAtAnalysis}
            onRegenerate={() => regenerate(atImage, "agressores_total", setAtLoading, setAtOpts, setAtAnalysis)}
          />
        </div>

        {/* Agressores Semanal */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={4} title="Agressores - Visão Semanal (Últimos 2 meses)" />
          <ChartSection
            slot="agressores"
            uploadLabel="Print do gráfico de Agressores (visão semanal)"
            preview={asPreview}
            analysisText={asAnalysis}
            options={asOpts}
            loading={asLoading}
            onFile={(f) => setChartImage(f, "agressores_semanal", setAsImage, setAsPreview, asPreview, setAsLoading, setAsOpts, setAsAnalysis)}
            onClear={() => clearChart(setAsImage, setAsPreview, asPreview, setAsOpts, setAsAnalysis)}
            onSelectAnalysis={setAsAnalysis}
            onEditAnalysis={setAsAnalysis}
            onRegenerate={() => regenerate(asImage, "agressores_semanal", setAsLoading, setAsOpts, setAsAnalysis)}
          />
        </div>

        {/* Heatmap */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={5} title="Heatmap (Últimos 3 meses)" />
          <ChartSection
            slot="heatmap"
            uploadLabel="Print do heatmap"
            preview={hmPreview}
            analysisText={hmAnalysis}
            options={hmOpts}
            loading={hmLoading}
            onFile={(f) => setChartImage(f, "heatmap", setHmImage, setHmPreview, hmPreview, setHmLoading, setHmOpts, setHmAnalysis)}
            onClear={() => clearChart(setHmImage, setHmPreview, hmPreview, setHmOpts, setHmAnalysis)}
            onSelectAnalysis={setHmAnalysis}
            onEditAnalysis={setHmAnalysis}
            onRegenerate={() => regenerate(hmImage, "heatmap", setHmLoading, setHmOpts, setHmAnalysis)}
          />
        </div>

        <div className="flex justify-between pt-1">
          <button
            onClick={() => setStep(1)}
            className="flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-medium text-muted-foreground hover:text-foreground hover:bg-secondary transition-all"
          >
            <ChevronLeft size={15} />Voltar
          </button>
          <button
            onClick={() => setStep(3)}
            className="flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-semibold bg-primary text-white hover:bg-primary/90 transition-all shadow-sm"
          >
            Próximo<ChevronRight size={15} />
          </button>
        </div>
      </div>
    );
  }

  function renderStep3() {
    return (
      <div className="space-y-5">
        {/* Tratativas */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={6} title="Tratativas em Andamento" />
          <p className="text-xs text-muted-foreground mb-3 italic">
            Selecione 5 a 6 principais agressores. Pegue os dados do BMS e Pipefy.
          </p>
          <div className="space-y-4">
            {tratativas.map((t, i) => (
              <div key={i} className="rounded-lg border border-border p-3 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold text-primary">Agressor {i + 1}</span>
                  {tratativas.length > 1 && (
                    <button onClick={() => removeTrat(i)} className="text-muted-foreground hover:text-destructive">
                      <Trash2 size={14} />
                    </button>
                  )}
                </div>
                <div className="grid grid-cols-3 gap-2">
                  <input
                    type="text" value={t.agressividade}
                    onChange={(e) => updateTrat(i, "agressividade", e.target.value)}
                    placeholder="Agressividade (ex: 8.5)"
                    className="rounded-lg border border-border px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                  />
                  <input
                    type="text" value={t.agressor}
                    onChange={(e) => updateTrat(i, "agressor", e.target.value)}
                    placeholder="Domínio do agressor"
                    className="col-span-2 rounded-lg border border-border px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                  />
                </div>
                <input
                  type="text" value={t.termos}
                  onChange={(e) => updateTrat(i, "termos", e.target.value)}
                  placeholder="Termos atingidos (ex: termo1, termo2)"
                  className="w-full rounded-lg border border-border px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                />
                <div className="grid grid-cols-4 gap-2">
                  <select
                    value={t.topLeilao}
                    onChange={(e) => updateTrat(i, "topLeilao", e.target.value)}
                    className="rounded-lg border border-border px-2 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                  >
                    <option value="—">Top Leilão: —</option>
                    <option value="sim">Top Leilão: Sim</option>
                    <option value="nao">Top Leilão: Não</option>
                  </select>
                  <input
                    type="text" value={t.notificacoes}
                    onChange={(e) => updateTrat(i, "notificacoes", e.target.value)}
                    placeholder="Nº notif."
                    className="rounded-lg border border-border px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                  />
                  <input
                    type="text" value={t.ultimaComunicacao}
                    onChange={(e) => updateTrat(i, "ultimaComunicacao", e.target.value)}
                    placeholder="Última (DD/MM/AAAA)"
                    className="rounded-lg border border-border px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                  />
                  <select
                    value={t.respondeu}
                    onChange={(e) => updateTrat(i, "respondeu", e.target.value)}
                    className="rounded-lg border border-border px-2 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                  >
                    <option value="—">Respondeu: —</option>
                    <option value="sim">Respondeu: Sim</option>
                    <option value="nao">Respondeu: Não</option>
                  </select>
                </div>
                <textarea
                  value={t.observacao}
                  onChange={(e) => updateTrat(i, "observacao", e.target.value)}
                  rows={2}
                  placeholder="Observação / status da tratativa"
                  className="w-full rounded-lg border border-border px-3 py-2 text-xs resize-none focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                />
              </div>
            ))}
            <button
              onClick={addTrat}
              className="flex items-center gap-2 text-sm text-primary hover:text-primary/80 font-medium transition-colors"
            >
              <Plus size={14} />Adicionar tratativa
            </button>
          </div>
        </div>

        {/* Resolvidos */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={7} title="Agressores Resolvidos (Sucesso)" />
          <div className="mb-4">
            <label className="block text-xs text-muted-foreground mb-1">
              Título do slide
            </label>
            <input
              type="text" value={resolvedTitle}
              onChange={(e) => setResolvedTitle(e.target.value)}
              placeholder="Ex: Mais de 30 agressores resolvidos em Janeiro"
              className="w-full rounded-lg border border-border px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
            />
          </div>
          <p className="text-xs text-muted-foreground mb-2 italic">
            Liste até 9 domínios principais (cada um vai virar um card no slide).
          </p>
          <div className="grid grid-cols-3 gap-2">
            {resolved.map((r, i) => (
              <div key={i} className="flex gap-2">
                <input
                  type="text" value={r.domain}
                  onChange={(e) => updateResolved(i, e.target.value)}
                  placeholder="dominio.com.br"
                  className="flex-1 rounded-lg border border-border px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                />
                {resolved.length > 1 && (
                  <button
                    onClick={() => removeResolved(i)}
                    className="w-8 h-8 flex items-center justify-center rounded-lg text-muted-foreground hover:text-destructive hover:bg-destructive/5 border border-border transition-colors"
                  >
                    <Trash2 size={12} />
                  </button>
                )}
              </div>
            ))}
          </div>
          {resolved.length < 9 && (
            <button
              onClick={addResolved}
              className="mt-3 flex items-center gap-2 text-sm text-primary hover:text-primary/80 font-medium transition-colors"
            >
              <Plus size={14} />Adicionar resolvido
            </button>
          )}
        </div>

        {/* Próximos Passos */}
        <div className="rounded-xl border border-border bg-white p-5">
          <SectionLabel number={8} title="Próximos Passos" />
          <p className="text-xs text-muted-foreground mb-3 italic">
            Marque os passos que se aplicam. Os textos podem ser editados.
          </p>
          <div className="space-y-2">
            {proximosPassos.map((p, i) => (
              <div key={i} className="flex items-start gap-2">
                <input
                  type="checkbox"
                  checked={p.enabled}
                  onChange={() => toggleProximo(i)}
                  className="mt-2 w-4 h-4 rounded text-primary focus:ring-primary"
                />
                <input
                  type="text" value={p.text}
                  onChange={(e) => updateProximoText(i, e.target.value)}
                  className="flex-1 rounded-lg border border-border px-3 py-2 text-xs focus:outline-none focus:ring-2 focus:ring-primary/20 focus:border-primary"
                />
                <button
                  onClick={() => removeProximo(i)}
                  className="w-8 h-8 flex items-center justify-center rounded-lg text-muted-foreground hover:text-destructive hover:bg-destructive/5 border border-border transition-colors"
                >
                  <Trash2 size={12} />
                </button>
              </div>
            ))}
            <button
              onClick={addProximo}
              className="flex items-center gap-2 text-sm text-primary hover:text-primary/80 font-medium transition-colors"
            >
              <Plus size={14} />Adicionar próximo passo
            </button>
          </div>
        </div>

        <div className="flex justify-between pt-1">
          <button
            onClick={() => setStep(2)}
            className="flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-medium text-muted-foreground hover:text-foreground hover:bg-secondary transition-all"
          >
            <ChevronLeft size={15} />Voltar
          </button>
          <button
            onClick={() => setStep(4)}
            className="flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-semibold bg-primary text-white hover:bg-primary/90 transition-all shadow-sm"
          >
            Ver Preview<Eye size={15} />
          </button>
        </div>
      </div>
    );
  }

  function renderStep4() {
    const slidesPreview = [
      { num: 1, title: "Capa", desc: `${clientName || "—"} · ${monthYear || "—"}` },
      { num: 2, title: "Brand Bidding", desc: "Slide divisor" },
      { num: 3, title: "Big Numbers", desc: bigNumbersAnalysis ? `Análise: ${bigNumbersAnalysis.slice(0, 60)}...` : "Indicadores principais" },
      { num: 4, title: "Branddi Score", desc: bsAnalysis ? bsAnalysis.slice(0, 80) + "..." : "Sem análise" },
      { num: 5, title: "Agressores - Visão Total", desc: atAnalysis ? atAnalysis.slice(0, 80) + "..." : "Sem análise" },
      { num: 6, title: "Agressores - Visão Semanal", desc: asAnalysis ? asAnalysis.slice(0, 80) + "..." : "Sem análise" },
      { num: 7, title: "Heatmap", desc: hmAnalysis ? hmAnalysis.slice(0, 80) + "..." : "Sem análise" },
    ];
    const tratCount = tratativas.filter((t) => t.agressor.trim()).length;
    if (tratCount > 0) slidesPreview.push({ num: 8, title: "Tratativas em Andamento", desc: `${tratCount} agressor(es) listado(s)` });
    const resolvedCount = resolved.filter((r) => r.domain.trim()).length;
    if (resolvedCount > 0) slidesPreview.push({ num: 9, title: "Resolvidos", desc: `${resolvedCount} agressor(es)` });
    const passosCount = proximosPassos.filter((p) => p.enabled).length;
    if (passosCount > 0) slidesPreview.push({ num: 10, title: "Próximos Passos", desc: `${passosCount} passo(s)` });

    return (
      <div className="space-y-4">
        <div className="flex items-center justify-between">
          <div>
            <h3 className="font-semibold text-foreground">Preview da Apresentação</h3>
            <p className="text-xs text-muted-foreground mt-0.5">
              {slidesPreview.length} slides serão gerados. Clique em "Baixar PPT" pra abrir no Google Slides.
            </p>
          </div>
          <button
            onClick={downloadPpt}
            disabled={generating}
            className="flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold bg-primary text-white hover:bg-primary/90 transition-all shadow-sm disabled:opacity-60"
          >
            {generating ? <Loader2 size={14} className="animate-spin" /> : <Presentation size={14} />}
            {generating ? "Gerando..." : "Baixar PPT"}
          </button>
        </div>

        {/* Capa preview visual */}
        <div className="rounded-xl border border-border overflow-hidden shadow-sm">
          <div
            className="aspect-[16/9] flex relative"
            style={{ background: "linear-gradient(135deg, #0d3349 0%, #0a4d5c 100%)" }}
          >
            <div className="flex-[0.6] flex flex-col justify-center px-10">
              <div className="flex items-center gap-2 absolute top-6 left-6">
                <div className="w-6 h-6 rounded bg-cyan-300/30 flex items-center justify-center">
                  <span className="text-white text-xs font-bold">b</span>
                </div>
                <span className="text-white font-bold text-sm">branddi</span>
              </div>
              <h2 className="text-white font-bold text-4xl mb-1">Status Mensal</h2>
              <p className="text-cyan-200 text-lg">{monthYear || "Mês | Ano"}</p>
            </div>
            <div className="flex-[0.4] bg-white flex items-center justify-center">
              <p className="text-3xl font-bold text-primary uppercase">
                {clientName || "CLIENTE"}
              </p>
            </div>
          </div>
        </div>

        {/* Lista de slides */}
        <div className="rounded-xl border border-border bg-white p-5">
          <p className="text-xs font-semibold text-primary uppercase tracking-wide mb-3">
            Slides incluídos
          </p>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
            {slidesPreview.map((s) => (
              <div key={s.num} className="rounded-lg border border-border bg-background/50 p-3 flex gap-3">
                <div className="w-8 h-8 rounded-lg bg-primary/10 text-primary text-xs font-bold flex items-center justify-center shrink-0">
                  {s.num}
                </div>
                <div className="flex-1 min-w-0">
                  <p className="text-sm font-semibold text-foreground">{s.title}</p>
                  <p className="text-xs text-muted-foreground line-clamp-2">{s.desc}</p>
                </div>
              </div>
            ))}
          </div>
        </div>

        <div className="rounded-xl border border-dashed border-border p-4">
          <p className="text-xs text-muted-foreground leading-relaxed">
            <strong className="text-foreground">Próximos passos:</strong> baixe o arquivo .pptx, abra no Google Slides (Arquivo → Importar slides ou faça upload no Drive).
            Refine layout, ajuste textos da IA se necessário e adicione slides extras (Trademark, Afiliados, Saving) que ainda não estão no MVP.
          </p>
        </div>

        <div className="flex justify-between pt-1">
          <button
            onClick={() => setStep(3)}
            className="flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-medium text-muted-foreground hover:text-foreground hover:bg-secondary transition-all"
          >
            <ChevronLeft size={15} />Voltar
          </button>
          <button
            onClick={downloadPpt}
            disabled={generating}
            className="flex items-center gap-2 px-6 py-2.5 rounded-xl text-sm font-semibold bg-primary text-white hover:bg-primary/90 transition-all shadow-sm disabled:opacity-60"
          >
            {generating ? <Loader2 size={14} className="animate-spin" /> : <Presentation size={14} />}
            {generating ? "Gerando..." : "Baixar PPT"}
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="flex flex-col flex-1 bg-background overflow-hidden">
      <div className="flex-1 overflow-y-auto p-6">
        <div className="max-w-3xl mx-auto">
          <StepIndicator current={step} />
          <div className="bg-white rounded-2xl border border-border shadow-sm p-6">
            {step === 1 && renderStep1()}
            {step === 2 && renderStep2()}
            {step === 3 && renderStep3()}
            {step === 4 && renderStep4()}
          </div>
        </div>
      </div>
    </div>
  );
}
