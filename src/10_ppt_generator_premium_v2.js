const fs = require('fs');
const path = require('path');
const pptxgen = require('pptxgenjs');
const XLSX = require('xlsx');

// ============================================================
// 1. CAMINHOS E ARQUIVOS
// ============================================================
const BASE_DIR = path.resolve(__dirname, '..');
const OUTPUT_DIR = path.join(BASE_DIR, 'output');

const FILES = {
  summary: path.join(OUTPUT_DIR, 'executive_summary.xlsx'),
  actions: path.join(OUTPUT_DIR, 'action_plan.xlsx'),
  insights: path.join(OUTPUT_DIR, 'insights_dataset.xlsx'),
  budgetChart: path.join(OUTPUT_DIR, 'budget_vs_actual.png'),
  varianceChart: path.join(OUTPUT_DIR, 'variance_chart.png'),
  output: path.join(OUTPUT_DIR, 'executive_deck_premium_v2.pptx'),
};

fs.mkdirSync(OUTPUT_DIR, { recursive: true });

for (const [key, file] of Object.entries(FILES)) {
  if (key !== 'output' && !fs.existsSync(file)) {
    throw new Error(`Arquivo obrigatório não encontrado: ${file}`);
  }
}

// ============================================================
// 2. DESIGN SYSTEM
// ============================================================
const C = {
  navy: '081F3D',
  darkBlue: '0B2E59',
  royalBlue: '1769E0',
  lightBlue: 'EAF2FD',
  orange: 'F28C28',
  lightOrange: 'FFF4E5',
  green: '2E7D32',
  lightGreen: 'EAF6EC',
  red: 'C62828',
  lightRed: 'FCECEC',
  gray900: '253746',
  gray700: '5F6B7A',
  gray500: '98A2B3',
  gray300: 'D0D5DD',
  gray200: 'E4E7EC',
  gray100: 'F2F4F7',
  gray50: 'F8FAFC',
  white: 'FFFFFF',
};

const FONT = 'Aptos';
const SW = 13.333;
const SH = 7.5;

// ============================================================
// 3. LEITURA E TRATAMENTO
// ============================================================
function readSheet(file) {
  const workbook = XLSX.readFile(file, { cellDates: true });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sheet, { defval: '' });
}

function text(value) {
  return String(value ?? '').trim();
}

function formatBRL(value) {
  const number = Number(value || 0);
  const absolute = Math.abs(number);
  const sign = number < 0 ? '-' : '';

  if (absolute >= 1_000_000) {
    return `${sign}R$ ${(absolute / 1_000_000).toLocaleString('pt-BR', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    })} MM`;
  }

  if (absolute >= 1_000) {
    return `${sign}R$ ${(absolute / 1_000).toLocaleString('pt-BR', {
      maximumFractionDigits: 0,
    })} mil`;
  }

  return `${sign}R$ ${absolute.toLocaleString('pt-BR')}`;
}

function formatPercent(value) {
  return `${Number(value || 0).toLocaleString('pt-BR', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  })}%`;
}

function formatDate(value) {
  if (!value) return 'Não informado';
  const date = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(date.getTime())) return text(value);
  return new Intl.DateTimeFormat('pt-BR').format(date);
}

function normalizePriority(value) {
  const p = text(value).toLowerCase();
  if (p === 'alta') return 'Alta';
  if (p === 'média' || p === 'media') return 'Média';
  if (p === 'baixa') return 'Baixa';
  return 'Não definida';
}

function parseSummary(rows) {
  const result = {};

  for (const row of rows) {
    const key = text(row.KPI || row.kpi).toLowerCase();
    const value = Number(row.Valor ?? row.valor ?? 0);

    if (key === 'budget') result.budget = value;
    else if (key === 'actual') result.actual = value;
    else if (key === 'forecast') result.forecast = value;
    else if (key.includes('variance')) result.variance = value;
    else if (key.includes('consumption') || key.includes('consumo')) {
      result.consumption = value;
    }
  }

  result.budget ??= 0;
  result.actual ??= 0;
  result.forecast ??= 0;
  result.variance ??= result.actual - result.budget;
  result.consumption ??= result.budget
    ? (result.actual / result.budget) * 100
    : 0;

  return result;
}

const summary = parseSummary(readSheet(FILES.summary));

const actions = readSheet(FILES.actions)
  .map((row) => ({
    pacote: text(row.Pacote || row.Subpacote),
    prioridade: normalizePriority(row.Prioridade),
    justificativa: text(row.Justificativa),
    plano: text(row['Plano de ação']),
    responsavel: text(row['Responsável ação']),
    prazo: formatDate(row['Prazo ação']),
    ordem: Number(row['Prioridade Ordem'] || 99),
  }))
  .filter((row) => row.justificativa || row.plano)
  .sort((a, b) => a.ordem - b.ordem)
  .slice(0, 4);

const insightRows = readSheet(FILES.insights)
  .map((row) => ({
    pacote: text(row.Pacote || row.Subpacote || row['Row Labels']),
    budget: Number(row.Budget || 0),
    actual: Number(row.Actual || 0),
    forecast: Number(row.Forecast || 0),
    variance: Number(row.Variance || 0),
    variancePct: Number(row['Variance %'] || 0),
  }))
  .filter((row) => row.pacote);

const biggestSaving = [...insightRows]
  .filter((row) => row.variance < 0)
  .sort((a, b) => a.variance - b.variance)[0] || {
    pacote: 'Não identificado',
    variance: 0,
    variancePct: 0,
  };

const biggestOverrun = [...insightRows]
  .filter((row) => row.variance > 0)
  .sort((a, b) => b.variance - a.variance)[0] || {
    pacote: 'Sem estouro',
    variance: 0,
    variancePct: 0,
  };

// ============================================================
// 4. CONFIGURAÇÃO DO POWERPOINT
// ============================================================
const pptx = new pptxgen();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = 'Budget Variance Analysis';
pptx.company = 'Finance';
pptx.subject = 'Budget, Actual, Forecast e Plano de Ação';
pptx.title = 'Budget Variance Analysis - Premium V2';
pptx.lang = 'pt-BR';
pptx.theme = {
  headFontFace: FONT,
  bodyFontFace: FONT,
  lang: 'pt-BR',
};

pptx.defineSlideMaster({
  title: 'MASTER',
  background: { color: C.white },
  objects: [
    {
      rect: {
        x: 0,
        y: 0,
        w: SW,
        h: 0.12,
        fill: { color: C.royalBlue },
        line: { color: C.royalBlue },
      },
    },
    {
      text: {
        text: 'BUDGET VARIANCE ANALYSIS',
        options: {
          x: 0.5,
          y: 7.12,
          w: 3.5,
          h: 0.16,
          fontFace: FONT,
          fontSize: 7.5,
          color: C.gray500,
          margin: 0,
        },
      },
    },
    {
      text: {
        text: 'Finance Transformation',
        options: {
          x: 10.25,
          y: 7.12,
          w: 2.5,
          h: 0.16,
          fontFace: FONT,
          fontSize: 7.5,
          color: C.gray500,
          align: 'right',
          margin: 0,
        },
      },
    },
  ],
  slideNumber: {
    x: 12.87,
    y: 7.12,
    w: 0.2,
    h: 0.16,
    fontFace: FONT,
    fontSize: 7.5,
    color: C.gray500,
    align: 'right',
    margin: 0,
  },
});

// ============================================================
// 5. HELPERS VISUAIS
// ============================================================
function addTitle(slide, title, subtitle = '') {
  slide.addText(title, {
    x: 0.5,
    y: 0.33,
    w: 9.2,
    h: 0.42,
    fontFace: FONT,
    fontSize: 22,
    bold: true,
    color: C.navy,
    margin: 0,
  });

  if (subtitle) {
    slide.addText(subtitle, {
      x: 0.5,
      y: 0.80,
      w: 10.7,
      h: 0.24,
      fontFace: FONT,
      fontSize: 9.5,
      color: C.gray700,
      margin: 0,
    });
  }
}

function addSectionTag(slide, label, color = C.royalBlue) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 11.15,
    y: 0.36,
    w: 1.62,
    h: 0.32,
    rectRadius: 0.06,
    fill: { color },
    line: { color },
  });

  slide.addText(label.toUpperCase(), {
    x: 11.15,
    y: 0.425,
    w: 1.62,
    h: 0.12,
    fontFace: FONT,
    fontSize: 7.5,
    bold: true,
    color: C.white,
    align: 'center',
    margin: 0,
  });
}

function addMessageBox(slide, options) {
  const {
    x,
    y,
    w,
    h,
    title,
    message,
    accent = C.royalBlue,
  } = options;

  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    rectRadius: 0.06,
    fill: { color: C.gray50 },
    line: { color: C.gray200, width: 0.7 },
  });

  slide.addShape(pptx.ShapeType.rect, {
    x,
    y,
    w: 0.07,
    h,
    fill: { color: accent },
    line: { color: accent },
  });

  slide.addText(title, {
    x: x + 0.25,
    y: y + 0.16,
    w: w - 0.42,
    h: 0.16,
    fontFace: FONT,
    fontSize: 7.5,
    bold: true,
    color: accent,
    margin: 0,
  });

  slide.addText(message, {
    x: x + 0.25,
    y: y + 0.42,
    w: w - 0.42,
    h: h - 0.54,
    fontFace: FONT,
    fontSize: 10,
    bold: true,
    color: C.gray900,
    margin: 0.01,
    valign: 'mid',
    fit: 'shrink',
  });
}

function addKpiCard(slide, options) {
  const { x, y, w, h, label, value, color, note } = options;

  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    rectRadius: 0.07,
    fill: { color: C.white },
    line: { color: C.gray200, width: 0.8 },
    shadow: {
      type: 'outer',
      color: 'B8C1CC',
      blur: 1,
      angle: 45,
      distance: 1,
      opacity: 0.15,
    },
  });

  slide.addShape(pptx.ShapeType.rect, {
    x,
    y,
    w: 0.08,
    h,
    fill: { color },
    line: { color },
  });

  slide.addText(label.toUpperCase(), {
    x: x + 0.25,
    y: y + 0.24,
    w: w - 0.45,
    h: 0.18,
    fontFace: FONT,
    fontSize: 8.5,
    bold: true,
    color: C.gray700,
    margin: 0,
  });

  slide.addText(value, {
    x: x + 0.25,
    y: y + 0.58,
    w: w - 0.45,
    h: 0.42,
    fontFace: FONT,
    fontSize: 20,
    bold: true,
    color: C.navy,
    margin: 0,
    fit: 'shrink',
  });

  slide.addText(note, {
    x: x + 0.25,
    y: y + h - 0.35,
    w: w - 0.45,
    h: 0.17,
    fontFace: FONT,
    fontSize: 7.5,
    color: C.gray500,
    margin: 0,
  });
}

function addChart(slide, imagePath) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.5,
    y: 1.18,
    w: 12.32,
    h: 4.52,
    rectRadius: 0.05,
    fill: { color: C.white },
    line: { color: C.gray200, width: 0.7 },
  });

  slide.addImage({
    path: imagePath,
    x: 0.58,
    y: 1.26,
    w: 12.16,
    h: 4.36,
  });
}

function actionFooterText() {
  if (!actions.length) {
    return 'Preencher justificativa, impacto e expectativa de regularização no arquivo Excel.';
  }

  const action = actions[0];
  return `${action.pacote}: ${action.justificativa}`;
}

function priorityStyle(priority) {
  if (priority === 'Alta') {
    return { fill: C.lightRed, color: C.red, label: 'ALTA' };
  }
  if (priority === 'Média') {
    return { fill: C.lightOrange, color: C.orange, label: 'MÉDIA' };
  }
  if (priority === 'Baixa') {
    return { fill: C.lightGreen, color: C.green, label: 'BAIXA' };
  }
  return { fill: C.gray100, color: C.gray700, label: 'N/D' };
}

function addPriorityPill(slide, priority, x, y) {
  const style = priorityStyle(priority);

  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w: 0.72,
    h: 0.27,
    rectRadius: 0.06,
    fill: { color: style.fill },
    line: { color: style.color, width: 0.7 },
  });

  slide.addText(style.label, {
    x,
    y: y + 0.055,
    w: 0.72,
    h: 0.12,
    fontFace: FONT,
    fontSize: 7.2,
    bold: true,
    color: style.color,
    align: 'center',
    margin: 0,
  });
}

// ============================================================
// 6. SLIDE 1: RESUMO EXECUTIVO
// ============================================================
{
  const slide = pptx.addSlide('MASTER');
  addTitle(slide, 'Resumo Executivo', 'Budget, Actual e Forecast | visão consolidada');
  addSectionTag(slide, 'Resumo');

  addKpiCard(slide, {
    x: 0.55,
    y: 1.38,
    w: 2.85,
    h: 1.52,
    label: 'Budget',
    value: formatBRL(summary.budget),
    color: C.darkBlue,
    note: 'Orçamento anual aprovado',
  });

  addKpiCard(slide, {
    x: 3.68,
    y: 1.38,
    w: 2.85,
    h: 1.52,
    label: 'Actual',
    value: formatBRL(summary.actual),
    color: C.royalBlue,
    note: 'Realizado acumulado',
  });

  addKpiCard(slide, {
    x: 6.80,
    y: 1.38,
    w: 2.85,
    h: 1.52,
    label: 'Forecast',
    value: formatBRL(summary.forecast),
    color: C.orange,
    note: 'Estimativa de fechamento',
  });

  addKpiCard(slide, {
    x: 9.93,
    y: 1.38,
    w: 2.85,
    h: 1.52,
    label: 'Consumo',
    value: formatPercent(summary.consumption),
    color: summary.consumption <= 100 ? C.green : C.red,
    note: 'Actual / Budget',
  });

  addMessageBox(slide, {
    x: 0.55,
    y: 3.34,
    w: 8.05,
    h: 1.18,
    title: 'LEITURA EXECUTIVA',
    message: `A execução acumulada representa ${formatPercent(summary.consumption)} do orçamento. A variação total é ${formatBRL(summary.variance)}.`,
    accent: summary.variance <= 0 ? C.green : C.red,
  });

  addMessageBox(slide, {
    x: 8.88,
    y: 3.34,
    w: 3.90,
    h: 1.18,
    title: 'FORECAST',
    message: `Fechamento projetado em ${formatBRL(summary.forecast)}.`,
    accent: C.orange,
  });

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.55,
    y: 4.85,
    w: 12.23,
    h: 1.55,
    rectRadius: 0.06,
    fill: { color: C.navy },
    line: { color: C.navy },
  });

  slide.addText('PRÓXIMO FOCO DE GESTÃO', {
    x: 0.85,
    y: 5.14,
    w: 3.2,
    h: 0.18,
    fontFace: FONT,
    fontSize: 8,
    bold: true,
    color: '8EC5FF',
    margin: 0,
  });

  slide.addText(
    'Validar as causas das maiores variações e acompanhar os planos de ação por prioridade.',
    {
      x: 0.85,
      y: 5.48,
      w: 11.1,
      h: 0.42,
      fontFace: FONT,
      fontSize: 16,
      bold: true,
      color: C.white,
      margin: 0,
      fit: 'shrink',
    }
  );
}

// ============================================================
// 7. SLIDE 2: BUDGET VS ACTUAL
// ============================================================
{
  const slide = pptx.addSlide('MASTER');
  addTitle(
    slide,
    'Budget vs Actual por Subpacote',
    'Comparação da execução frente ao orçamento anual'
  );
  addSectionTag(slide, 'Desempenho', C.royalBlue);
  addChart(slide, FILES.budgetChart);

  addMessageBox(slide, {
    x: 0.5,
    y: 5.95,
    w: 12.32,
    h: 0.93,
    title: 'JUSTIFICATIVA DAS VARIAÇÕES',
    message: actionFooterText(),
    accent: C.royalBlue,
  });
}

// ============================================================
// 8. SLIDE 3: ANÁLISE DE VARIAÇÃO
// ============================================================
{
  const slide = pptx.addSlide('MASTER');
  addTitle(slide, 'Análise de Variação', 'Economias em verde e estouros em vermelho');
  addSectionTag(slide, 'Variação', C.green);
  addChart(slide, FILES.varianceChart);

  addMessageBox(slide, {
    x: 0.5,
    y: 5.95,
    w: 12.32,
    h: 0.93,
    title: 'JUSTIFICATIVA DAS VARIAÇÕES',
    message: actionFooterText(),
    accent: C.orange,
  });
}

// ============================================================
// 9. SLIDE 4: EXECUTIVE INSIGHTS REORGANIZADO
// ============================================================
{
  const slide = pptx.addSlide('MASTER');
  addTitle(slide, 'Executive Insights', 'Síntese objetiva para tomada de decisão');
  addSectionTag(slide, 'Insights', C.orange);

  // Faixa superior com uma única mensagem principal
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.55,
    y: 1.22,
    w: 12.23,
    h: 0.78,
    rectRadius: 0.06,
    fill: { color: C.navy },
    line: { color: C.navy },
  });

  slide.addText('MENSAGEM PRINCIPAL', {
    x: 0.82,
    y: 1.42,
    w: 1.80,
    h: 0.15,
    fontFace: FONT,
    fontSize: 7.5,
    bold: true,
    color: '8EC5FF',
    margin: 0,
  });

  slide.addText(
    `A execução acumulada representa ${formatPercent(summary.consumption)} do Budget, com variação total de ${formatBRL(summary.variance)}.`,
    {
      x: 2.62,
      y: 1.32,
      w: 9.60,
      h: 0.36,
      fontFace: FONT,
      fontSize: 15,
      bold: true,
      color: C.white,
      margin: 0,
      valign: 'mid',
      fit: 'shrink',
    }
  );

  const insightCards = [
    {
      x: 0.55,
      color: C.royalBlue,
      softColor: C.lightBlue,
      label: 'CONSUMO DO BUDGET',
      value: formatPercent(summary.consumption),
      headline: 'Execução acumulada',
      detail: `Actual de ${formatBRL(summary.actual)} frente ao Budget de ${formatBRL(summary.budget)}.`,
    },
    {
      x: 4.72,
      color: C.green,
      softColor: C.lightGreen,
      label: 'MAIOR ECONOMIA',
      value: formatBRL(biggestSaving.variance),
      headline: biggestSaving.pacote,
      detail: `Variação de ${formatPercent(biggestSaving.variancePct)} em relação ao Budget.`,
    },
    {
      x: 8.89,
      color: biggestOverrun.variance > 0 ? C.red : C.gray700,
      softColor: biggestOverrun.variance > 0 ? C.lightRed : C.gray100,
      label: 'MAIOR ESTOURO',
      value:
        biggestOverrun.variance > 0
          ? formatBRL(biggestOverrun.variance)
          : 'Sem estouro',
      headline: biggestOverrun.pacote,
      detail:
        biggestOverrun.variance > 0
          ? `Variação de ${formatPercent(biggestOverrun.variancePct)} em relação ao Budget.`
          : 'Nenhum pacote apresenta variação positiva.',
    },
  ];

  for (const card of insightCards) {
    slide.addShape(pptx.ShapeType.roundRect, {
      x: card.x,
      y: 2.32,
      w: 3.89,
      h: 2.05,
      rectRadius: 0.07,
      fill: { color: C.white },
      line: { color: C.gray200, width: 0.7 },
      shadow: {
        type: 'outer',
        color: 'B8C1CC',
        blur: 1,
        angle: 45,
        distance: 1,
        opacity: 0.14,
      },
    });

    slide.addShape(pptx.ShapeType.rect, {
      x: card.x,
      y: 2.32,
      w: 3.89,
      h: 0.10,
      fill: { color: card.color },
      line: { color: card.color },
    });

    slide.addShape(pptx.ShapeType.ellipse, {
      x: card.x + 0.28,
      y: 2.68,
      w: 0.34,
      h: 0.34,
      fill: { color: card.softColor },
      line: { color: card.color, width: 0.8 },
    });

    slide.addText(card.label, {
      x: card.x + 0.78,
      y: 2.60,
      w: 2.80,
      h: 0.18,
      fontFace: FONT,
      fontSize: 7.5,
      bold: true,
      color: card.color,
      margin: 0,
    });

    slide.addText(card.value, {
      x: card.x + 0.78,
      y: 2.91,
      w: 2.80,
      h: 0.38,
      fontFace: FONT,
      fontSize: 19,
      bold: true,
      color: C.navy,
      margin: 0,
      fit: 'shrink',
    });

    slide.addText(card.headline, {
      x: card.x + 0.28,
      y: 3.43,
      w: 3.30,
      h: 0.24,
      fontFace: FONT,
      fontSize: 10,
      bold: true,
      color: C.gray900,
      margin: 0,
      fit: 'shrink',
    });

    slide.addText(card.detail, {
      x: card.x + 0.28,
      y: 3.79,
      w: 3.30,
      h: 0.34,
      fontFace: FONT,
      fontSize: 8.4,
      color: C.gray700,
      margin: 0,
      fit: 'shrink',
    });
  }

  const highPriorityCount = actions.filter(
    (action) => action.prioridade === 'Alta'
  ).length;

  const nextAction = actions[0];
  const focusMessage = nextAction
    ? `${nextAction.pacote}: ${nextAction.plano || nextAction.justificativa}. Responsável: ${nextAction.responsavel || 'não informado'} | Prazo: ${nextAction.prazo}.`
    : 'Não existem ações priorizadas. Atualize as colunas de justificativa e plano de ação no Excel.';

  addMessageBox(slide, {
    x: 0.55,
    y: 4.72,
    w: 8.62,
    h: 1.45,
    title: 'PRÓXIMA DECISÃO / FOCO DE GESTÃO',
    message: focusMessage,
    accent: C.orange,
  });

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 9.43,
    y: 4.72,
    w: 3.35,
    h: 1.45,
    rectRadius: 0.06,
    fill: { color: C.gray50 },
    line: { color: C.gray200, width: 0.7 },
  });

  slide.addText('AÇÕES PRIORIZADAS', {
    x: 9.72,
    y: 4.96,
    w: 2.75,
    h: 0.16,
    fontFace: FONT,
    fontSize: 7.5,
    bold: true,
    color: C.darkBlue,
    margin: 0,
  });

  slide.addText(String(actions.length), {
    x: 9.72,
    y: 5.25,
    w: 0.85,
    h: 0.42,
    fontFace: FONT,
    fontSize: 24,
    bold: true,
    color: C.navy,
    margin: 0,
  });

  slide.addText(`${highPriorityCount} de alta prioridade`, {
    x: 10.60,
    y: 5.38,
    w: 1.80,
    h: 0.20,
    fontFace: FONT,
    fontSize: 8.5,
    bold: true,
    color: highPriorityCount > 0 ? C.red : C.gray700,
    margin: 0,
  });
}

// ============================================================
// 10. SLIDE 5: PLANO DE AÇÃO
// ============================================================
{
  const slide = pptx.addSlide('MASTER');
  addTitle(slide, 'Plano de Ação', 'Prioridade, justificativa, responsáveis e prazos');
  addSectionTag(slide, 'Ações', C.red);

  const columns = {
    priority: { x: 0.55, w: 0.95 },
    package: { x: 1.50, w: 1.95 },
    justification: { x: 3.45, w: 3.05 },
    plan: { x: 6.50, w: 3.05 },
    owner: { x: 9.55, w: 1.55 },
    deadline: { x: 11.10, w: 1.68 },
  };

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.55,
    y: 1.18,
    w: 12.23,
    h: 0.50,
    rectRadius: 0.04,
    fill: { color: C.navy },
    line: { color: C.navy },
  });

  const headers = [
    ['PRIORIDADE', columns.priority],
    ['PACOTE', columns.package],
    ['JUSTIFICATIVA', columns.justification],
    ['PLANO DE AÇÃO', columns.plan],
    ['RESPONSÁVEL', columns.owner],
    ['PRAZO', columns.deadline],
  ];

  for (const [label, column] of headers) {
    slide.addText(label, {
      x: column.x + 0.08,
      y: 1.36,
      w: column.w - 0.16,
      h: 0.14,
      fontFace: FONT,
      fontSize: 7.2,
      bold: true,
      color: C.white,
      margin: 0,
    });
  }

  const displayActions = actions.length
    ? actions
    : [
        {
          prioridade: 'Não definida',
          pacote: 'Sem ações cadastradas',
          justificativa: 'Preencher a coluna Justificativa no Excel.',
          plano: 'Preencher a coluna Plano de ação no Excel.',
          responsavel: 'Não informado',
          prazo: 'Não informado',
        },
      ];

  const rowHeight = 1.12;
  let y = 1.78;

  for (let i = 0; i < Math.min(displayActions.length, 4); i += 1) {
    const action = displayActions[i];
    const fillColor = i % 2 === 0 ? C.white : C.gray50;

    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.55,
      y,
      w: 12.23,
      h: rowHeight - 0.06,
      rectRadius: 0.03,
      fill: { color: fillColor },
      line: { color: C.gray200, width: 0.55 },
    });

    addPriorityPill(slide, action.prioridade, columns.priority.x + 0.10, y + 0.39);

    const cells = [
      [action.pacote || 'Não informado', columns.package, true],
      [action.justificativa || 'Não informado', columns.justification, false],
      [action.plano || 'Não informado', columns.plan, false],
      [action.responsavel || 'Não informado', columns.owner, true],
      [action.prazo || 'Não informado', columns.deadline, true],
    ];

    for (const [value, column, bold] of cells) {
      slide.addText(value, {
        x: column.x + 0.08,
        y: y + 0.16,
        w: column.w - 0.16,
        h: rowHeight - 0.34,
        fontFace: FONT,
        fontSize:
          column === columns.justification || column === columns.plan
            ? 8
            : 8.3,
        bold,
        color: C.gray900,
        margin: 0.02,
        valign: 'mid',
        fit: 'shrink',
      });
    }

    y += rowHeight;
  }

  addMessageBox(slide, {
    x: 0.55,
    y: 6.35,
    w: 12.23,
    h: 0.55,
    title: 'GOVERNANÇA',
    message:
      'Atualizar justificativas, responsáveis, prazos e prioridade no Excel antes de gerar uma nova versão.',
    accent: C.royalBlue,
  });
}

// ============================================================
// 11. SALVAR
// ============================================================
(async () => {
  await pptx.writeFile({ fileName: FILES.output });
  console.log('PowerPoint Premium V2 criado com sucesso:');
  console.log(FILES.output);
})().catch((error) => {
  console.error('Erro ao gerar o PowerPoint:', error);
  process.exit(1);
});
