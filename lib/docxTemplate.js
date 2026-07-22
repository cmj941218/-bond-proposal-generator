/**
 * 파싱된 데이터(data) -> 채권 절세형 고객 제안서 DOCX Buffer
 * 채권 개수(N)에 관계없이 동적으로 생성한다.
 *
 * 폰트 관련 참고: 이 문서는 사용자의 PC(Windows, 기본 한글 폰트 "맑은 고딕" 보유)에서
 * Word로 열어보는 것을 전제로 하므로, 별도의 폰트 임베딩 없이 "맑은 고딕"을
 * rFonts로 지정한다. (서버 쪽에서 PDF 미리보기를 만들 필요가 없다면 폰트 설치/
 * 임베딩 이슈가 발생하지 않는다.)
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, ShadingType, AlignmentType, BorderStyle,
  Header, Footer, PageNumber, VerticalAlign, ExternalHyperlink,
} = require("docx");

const NAVY = "0F2C4C";
const NAVY_LIGHT = "1C4A7A";
const GOLD = "B8893F";
const GREEN = "1F7A4D";
const RED = "B23B3B";
const MUTED = "66788C";
const KOREAN_FONT = "맑은 고딕";

const TABLE_WIDTH = 9360;

function cell(text, { width, bold = false, color, shading, align = AlignmentType.CENTER, size = 20 } = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: shading ? { type: ShadingType.CLEAR, color: "auto", fill: shading } : undefined,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    children: [new Paragraph({
      alignment: align,
      children: [new TextRun({ text: text === null || text === undefined ? "" : String(text), bold, color, size })],
    })],
  });
}

function sectionHeading(numText, title) {
  return new Paragraph({
    spacing: { before: 320, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY_LIGHT, space: 4 } },
    children: [
      new TextRun({ text: `${numText}  `, bold: true, color: GOLD, size: 24 }),
      new TextRun({ text: title, bold: true, color: NAVY, size: 24 }),
    ],
  });
}

function bodyText(text, { size = 20, color = "333333", bold = false, italics = false } = {}) {
  return new Paragraph({
    spacing: { after: 120 },
    children: [new TextRun({ text, size, color, bold, italics })],
  });
}

function makeHeader(title) {
  return new Header({
    children: [new Paragraph({
      alignment: AlignmentType.RIGHT,
      children: [new TextRun({ text: title, size: 16, color: MUTED })],
    })],
  });
}

function makeFooter() {
  return new Footer({
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: "본 제안서는 업로드된 엑셀로부터 자동 생성된 설명용 단순 계산 예시이며, 세무 관련 사항은 세무전문가 확인이 필요합니다.  |  페이지 ", size: 14, color: MUTED }),
        new TextRun({ children: [PageNumber.CURRENT], size: 14, color: MUTED }),
      ],
    })],
  });
}

function bondTable(bonds) {
  const cols = [
    { key: "label", label: "구분", width: 560 },
    { key: "name", label: "채권명", width: 2000 },
    { key: "maturity", label: "만기", width: 1000 },
    { key: "coupon", label: "표면이율", width: 900 },
    { key: "preTaxYield", label: "개인 세전 연", width: 1000 },
    { key: "proposedYield", label: "제안 환산", width: 1000 },
    { key: "highlight", label: "핵심 포인트", width: 1500 },
    { key: "suitableFor", label: "적합 고객", width: 1500 },
  ];
  const widths = cols.map((c) => c.width);
  const headerRow = new TableRow({
    tableHeader: true,
    children: cols.map((c) => cell(c.label, { width: c.width, bold: true, color: "FFFFFF", shading: NAVY, size: 18 })),
  });
  const bodyRows = bonds.map((b, idx) => new TableRow({
    children: cols.map((c) => {
      const raw = b[c.key];
      const lines = raw ? String(raw).split("\n") : [""];
      return new TableCell({
        width: { size: c.width, type: WidthType.DXA },
        shading: idx % 2 === 1 ? { type: ShadingType.CLEAR, color: "auto", fill: "F9FAFB" } : undefined,
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 80, bottom: 80, left: 100, right: 100 },
        children: lines.map((line) => new Paragraph({
          alignment: c.key === "name" ? AlignmentType.LEFT : AlignmentType.CENTER,
          children: [new TextRun({ text: line, size: 18, bold: c.key === "proposedYield", color: c.key === "proposedYield" ? GOLD : "333333" })],
        })),
      });
    }),
  }));
  return new Table({ width: { size: TABLE_WIDTH, type: WidthType.DXA }, columnWidths: widths, rows: [headerRow, ...bodyRows] });
}

function dataTable(headers, rows, widths, { highlightCols = [] } = {}) {
  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => cell(h, { width: widths[i], bold: true, color: "FFFFFF", shading: NAVY, size: 17 })),
  });
  const bodyRows = rows.map((r, idx) => new TableRow({
    children: r.map((v, i) => cell(v === null || v === undefined ? "-" : String(v), {
      width: widths[i],
      align: i === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
      bold: i === 0,
      color: highlightCols.includes(i) ? GREEN : (i === 0 ? NAVY : "333333"),
      shading: idx % 2 === 1 ? "F9FAFB" : undefined,
      size: 17,
    })),
  }));
  return new Table({ width: { size: TABLE_WIDTH, type: WidthType.DXA }, columnWidths: widths, rows: [headerRow, ...bodyRows] });
}

function compareBoxTable(compareBox) {
  const widths = [4680, 4680];
  function col(title, lines, fill, titleColor) {
    return new TableCell({
      width: { size: widths[0], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill },
      margins: { top: 160, bottom: 160, left: 160, right: 160 },
      children: [
        new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: title, bold: true, size: 19, color: titleColor })] }),
        ...lines.map((l) => new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: l, size: 18, color: "333333" })] })),
      ],
    });
  }
  return new Table({
    width: { size: TABLE_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [new TableRow({ children: [
      col(compareBox.leftTitle || "일반 예금·고쿠폰 채권", compareBox.leftLines || [], "FBECEB", RED),
      col(compareBox.rightTitle || "저쿠폰 채권", compareBox.rightLines || [], "EAF5EF", GREEN),
    ] })],
  });
}

function warnBoxTable(items) {
  return new Table({
    width: { size: TABLE_WIDTH, type: WidthType.DXA },
    columnWidths: [TABLE_WIDTH],
    rows: [new TableRow({ children: [new TableCell({
      width: { size: TABLE_WIDTH, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: "FFF8EC" },
      margins: { top: 160, bottom: 160, left: 200, right: 200 },
      children: items.map((t) => new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: "•  " + t, size: 18, color: "7A5A20" })] })),
    })] })],
  });
}

function sourceLine(label, url) {
  return new Paragraph({
    spacing: { after: 40 },
    children: [
      new TextRun({ text: "· " + label + "  ", size: 16, color: MUTED }),
      new ExternalHyperlink({ link: url, children: [new TextRun({ text: url, size: 16, color: NAVY_LIGHT, underline: {} })] }),
    ],
  });
}

async function generateDocx(data) {
  const bonds = data.bonds || [];
  const ci = data.commonInputs || {};
  const hasAnnual = bonds.some((b) => b.annual);
  const hasRealPeriod = bonds.some((b) => b.realPeriod);

  const children = [];

  children.push(new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text: data.title || "채권 절세형 고객 제안", bold: true, size: 40, color: NAVY })],
  }));
  if (data.subtitle) {
    children.push(new Paragraph({
      spacing: { after: 160 },
      children: [new TextRun({ text: data.subtitle, size: 20, color: MUTED, italics: true })],
    }));
  }

  const metaCells = [
    ci.baseDate && ["기준일", ci.baseDate],
    ci.investment && ["투자금액(예시)", ci.investment],
    ci.generalTaxRate && ["일반 원천징수세율", ci.generalTaxRate],
    ci.topTaxRate && ["최고 한계세율", ci.topTaxRate],
    ci.comprehensiveTaxThreshold && ["금융소득 종합과세기준", ci.comprehensiveTaxThreshold],
  ].filter(Boolean);
  if (metaCells.length) {
    const w = Math.floor(TABLE_WIDTH / metaCells.length);
    children.push(new Table({
      width: { size: TABLE_WIDTH, type: WidthType.DXA },
      columnWidths: metaCells.map(() => w),
      rows: [new TableRow({ children: metaCells.map(([label, value]) => cell(`${label}\n${value}`, { width: w, size: 16, shading: "F4F7FB" })) })],
    }));
  }

  let sec = 1;
  children.push(sectionHeading(`①`, "추천 채권 비교"));
  children.push(bondTable(bonds));
  sec++;

  if (data.compareBox) {
    children.push(sectionHeading(`②`, "왜 종합과세 대상자에게 유리할까요?"));
    children.push(compareBoxTable(data.compareBox));
    sec++;
  }

  const circled = ["①", "②", "③", "④", "⑤", "⑥", "⑦"];

  if (hasAnnual) {
    children.push(sectionHeading(circled[sec - 1], "세제효과 예시 (연환산 기준)"));
    children.push(dataTable(
      ["채권", "총 연환산 수익", "과세 이자 추정", "비과세 차익 추정", "일반세율 세후", "최고세율 세후", "제안 환산수익률"],
      bonds.map((b) => [
        `${b.label || ""} ${b.name}`.trim(),
        (b.annual && b.annual.totalReturn) || "-",
        (b.annual && b.annual.taxedInterest) || "-",
        (b.annual && b.annual.taxFreeGain) || "-",
        (b.annual && b.annual.afterGeneral) || "-",
        (b.annual && b.annual.afterTop) || "-",
        b.proposedYield || (b.annual && b.annual.simpleYield) || "-",
      ]),
      [2000, 1300, 1350, 1400, 1350, 1350, 1310],
      { highlightCols: [4, 5] },
    ));
    children.push(bodyText("낮은 표면이율(쿠폰)만 과세되고, 매입가와 상환가의 차익은 비과세되므로 세율 구간이 높을수록 절세 효과가 커집니다.", { size: 18, color: MUTED, italics: true }));
    sec++;
  }

  if (hasRealPeriod) {
    children.push(sectionHeading(circled[sec - 1], `${ci.baseDate ? `작성일(${ci.baseDate}) ` : ""}매수 시, 만기까지 실제 투자기간 기준 손익`));
    children.push(dataTable(
      ["채권", "투자기간", "기간 총수익", "과세표준 추정", "예상 세금", "비과세 차익 추정", "세후 실제이익", "실제 기간수익률"],
      bonds.map((b) => {
        const p = b.realPeriod || {};
        return [
          `${b.label || ""} ${b.name}`.trim(),
          p.period !== undefined && p.period !== null ? `${p.period}일` : "-",
          p.totalReturn || "-",
          p.taxBase || "-",
          p.tax || "-",
          p.taxFreeGain || "-",
          p.afterTaxProfit || "-",
          p.periodYield || "-",
        ];
      }),
      [1650, 900, 1350, 1350, 1150, 1500, 1400, 1060],
      { highlightCols: [6] },
    ));
    children.push(bodyText("과세표준과 세금은 작성일부터 만기까지 표면이율을 일할 적용한 추정치입니다. 실제 이자지급일·보유기간 과표·세금 절사 방식에 따라 달라질 수 있습니다.", { size: 18, color: MUTED, italics: true }));
    sec++;
  }

  if (data.warnItems && data.warnItems.length) {
    children.push(sectionHeading(circled[sec - 1], "투자 전 확인사항"));
    children.push(warnBoxTable(data.warnItems));
    sec++;
  }

  if (data.sources && data.sources.length) {
    children.push(new Paragraph({ spacing: { before: 320, after: 80 }, children: [new TextRun({ text: "근거자료", bold: true, size: 18, color: NAVY })] }));
    data.sources.forEach((s) => children.push(sourceLine(s.label, s.url)));
  }

  const doc = new Document({
    styles: { default: { document: { run: { font: KOREAN_FONT } } } },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 900, bottom: 900, left: 900, right: 900 },
        },
      },
      headers: { default: makeHeader(data.title || "채권 절세형 고객 제안서") },
      footers: { default: makeFooter() },
      children,
    }],
  });

  return Packer.toBuffer(doc);
}

module.exports = { generateDocx };
