/**
 * 유연한 채권 제안서 엑셀 파서
 *
 * 목표: "채권 절세형 고객제안서" 계열 템플릿이 100% 동일하지 않아도
 * (시트 이름이 다르거나, 채권 수가 다르거나, 행이 몇 칸 밀려 있어도)
 * 라벨(문자열) 기반으로 값을 찾아내 최대한 견고하게 데이터를 추출한다.
 *
 * 전략:
 *  - 정확한 셀 주소(B4, F9 등)에 의존하지 않는다.
 *  - 시트 전체를 2차원 배열로 변환한 뒤, 라벨 텍스트를 검색해서
 *    "라벨 오른쪽" 또는 "라벨 아래" 셀을 값으로 추정한다.
 *  - 표는 "헤더 행"을 먼저 찾고(여러 헤더 후보 중 매칭 개수가 가장 많은 행),
 *    그 아래로 내려가며 데이터가 있는 동안 계속 읽는다(행 개수 고정 X).
 *  - 못 찾은 항목은 조용히 생략하고 계속 진행한다(전체 실패시키지 않음).
 */

const XLSX = require("xlsx");

// ---------- 공통 유틸 ----------

function sheetToGrid(ws) {
  // defval:"" 로 빈칸도 "" 문자열로 채워서 인덱싱 편하게.
  // 날짜 셀(t==='d')은 SheetJS가 이미 계산해 둔 표시용 문자열(w, 예: "2026-07-21")을
  // 그대로 사용한다. cellDates로 변환된 JS Date 객체에서 년/월/일을 다시 뽑아내면
  // 시간대(timezone) 처리 방식에 따라 하루가 밀리는 문제가 생길 수 있기 때문이다.
  const grid = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
  if (!ws["!ref"]) return grid;
  const range = XLSX.utils.decode_range(ws["!ref"]);
  for (let r = range.s.r; r <= range.e.r; r++) {
    const gridRow = grid[r - range.s.r];
    if (!gridRow) continue;
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell && cell.t === "d" && cell.w) {
        const idx = c - range.s.c;
        const m = cell.w.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
        if (m) {
          gridRow[idx] = `${m[1]}.${m[2].padStart(2, "0")}.${m[3].padStart(2, "0")}`;
        }
      }
    }
  }
  return grid;
}

function norm(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) {
    return toDateStr(v);
  }
  return String(v).trim();
}

function isBlank(v) {
  return v === null || v === undefined || String(v).trim() === "";
}

function toPercent(v) {
  // 0.0376 -> "3.76%", 이미 "3.76%" 문자열이면 그대로, 3.76 이면 "3.76%"
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "string" && v.includes("%")) return v.trim();
  const n = Number(v);
  if (Number.isNaN(n)) return String(v);
  const pct = Math.abs(n) <= 1 ? n * 100 : n;
  return `${pct.toFixed(2)}%`;
}

function round2(n) {
  return Math.round(n * 100) / 100;
}

function toWon(v) {
  if (v === null || v === undefined || v === "") return null;
  const n = Number(v);
  if (Number.isNaN(n)) return String(v);
  return `${Math.round(n).toLocaleString("ko-KR")}원`;
}

function toDateStr(v) {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date) {
    // xlsx(cellDates:true)는 날짜를 UTC 자정 기준으로 만들기 때문에,
    // 로컬 타임존이 UTC보다 뒤에 있으면 getDate() 등 로컬 getter를 쓸 경우
    // 하루가 밀리는 문제가 생긴다. 반드시 UTC getter를 사용한다.
    const y = v.getUTCFullYear();
    const m = String(v.getUTCMonth() + 1).padStart(2, "0");
    const d = String(v.getUTCDate()).padStart(2, "0");
    return `${y}.${m}.${d}`;
  }
  // 엑셀 시리얼 넘버로 온 경우
  if (typeof v === "number") {
    const d = XLSX.SSF.parse_date_code(v);
    if (d) return `${d.y}.${String(d.m).padStart(2, "0")}.${String(d.d).padStart(2, "0")}`;
  }
  return String(v).trim();
}

// 라벨 검색: grid 전체에서 label을 포함하는 셀 좌표 목록 반환
function findLabelCells(grid, label) {
  const hits = [];
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = norm(row[c]);
      if (typeof cell === "string" && cell.includes(label)) {
        hits.push({ r, c, text: cell });
      }
    }
  }
  return hits;
}

// 라벨 셀 기준으로 "값"으로 추정되는 인접 셀 하나 찾기
// 우선순위: 같은 행의 오른쪽 첫 비어있지 않은 셀 -> 바로 아래 셀
function valueNear(grid, r, c) {
  const row = grid[r] || [];
  for (let cc = c + 1; cc < row.length; cc++) {
    if (!isBlank(row[cc])) return row[cc];
  }
  const below = grid[r + 1] || [];
  if (!isBlank(below[c])) return below[c];
  return null;
}

// 공통 입력값으로 쓰이는 라벨들(서로 다른 필드끼리 옆 칸에 나란히 놓이는 경우가 많음).
// 값 후보 셀이 우연히 "다른 공통 입력값의 라벨"이면(예: 기준일 옆 셀이 비어 있어서
// 그 다음 라벨인 "투자금액(원)"을 잘못 값으로 집어오는 경우) 값으로 인정하지 않는다.
const COMMON_INPUT_LABELS = [
  "기준일", "투자금액", "일반 원천징수세율", "일반 원천세율", "일반세율",
  "최고 한계세율", "최고한계세율", "최고세율", "금융소득 종합과세", "종합과세 기준",
];

function isAnotherCommonInputLabel(text) {
  const t = norm(text);
  if (!t) return false;
  return COMMON_INPUT_LABELS.some((l) => t.includes(l) && t.length <= l.length + 6);
}

// 라벨 셀 기준으로 "값"으로 추정되는 셀을 찾는다.
// 곧바로 다음 셀이 "다른 공통 입력값의 라벨"이면, 그건 이 라벨의 값이 원래 비어있고
// 옆에 바로 다음 라벨이 붙어있는 상황이므로 값을 못 찾은 것으로 처리한다
// (그 다음 라벨에 딸린 값을 엉뚱하게 가져오면 안 되기 때문에 계속 진행하지 않고 멈춘다).
function valueNearSkippingLabels(grid, r, c) {
  const row = grid[r] || [];
  for (let cc = c + 1; cc < row.length; cc++) {
    if (isBlank(row[cc])) continue;
    if (isAnotherCommonInputLabel(row[cc])) return null; // 다른 라벨을 만나면 값 없음으로 처리
    return row[cc];
  }
  const below = grid[r + 1] || [];
  if (!isBlank(below[c]) && !isAnotherCommonInputLabel(below[c])) return below[c];
  return null;
}

function getCommonInput(grid, labels) {
  for (const label of labels) {
    const hits = findLabelCells(grid, label);
    for (const h of hits) {
      const v = valueNear(grid, h.r, h.c);
      if (!isBlank(v)) return v;
    }
  }
  return null;
}

// 여러 시트를 대상으로, "더 구체적인 라벨"을 모든 시트에서 먼저 찾아본 뒤
// 그래도 없으면 더 넓은(느슨한) 라벨로 넘어간다.
// 라벨 셀 자체가 긴 문장(비교 문구, 유의사항 등)의 일부인 경우는
// "라벨 셀"로 치지 않는다 (예: "...종합과세 최고세율 적용 시..." 라는 문장이
// "최고세율"을 포함한다고 해서 라벨로 오인하면 안 됨).
function getCommonInputAcrossSheets(sheetGrids, labels) {
  const isLikelyLabelCell = (text, label) => text.length <= label.length + 10;

  // 1차: 정확히 라벨과 같은 텍스트인 셀 우선 (모든 라벨, 모든 시트)
  for (const label of labels) {
    for (const s of sheetGrids) {
      const hits = findLabelCells(s.grid, label).filter((h) => h.text === label);
      for (const h of hits) {
        const v = valueNearSkippingLabels(s.grid, h.r, h.c);
        if (!isBlank(v)) return v;
      }
    }
  }
  // 2차: 부분 포함 매치이되, 셀 텍스트가 라벨보다 지나치게 길지 않은 경우만
  for (const label of labels) {
    for (const s of sheetGrids) {
      const hits = findLabelCells(s.grid, label).filter((h) => isLikelyLabelCell(h.text, label));
      for (const h of hits) {
        const v = valueNearSkippingLabels(s.grid, h.r, h.c);
        if (!isBlank(v)) return v;
      }
    }
  }
  return null;
}

// ---------- 헤더 행(표) 탐지 ----------

// headerCandidates: [{key, labels:[...]}] labels 중 하나라도 셀 텍스트에 포함되면 매치
function findBestHeaderRow(grid, headerCandidates, { minMatches = 3 } = {}) {
  let best = null;
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r] || [];
    const colMap = {};
    let matches = 0;
    for (let c = 0; c < row.length; c++) {
      const cell = norm(row[c]);
      if (!cell) continue;
      for (const cand of headerCandidates) {
        if (cand.key in colMap) continue;
        if (cand.labels.some((l) => cell.includes(l))) {
          colMap[cand.key] = c;
          matches++;
          break;
        }
      }
    }
    if (matches >= minMatches && (!best || matches > best.matches)) {
      best = { r, colMap, matches };
    }
  }
  return best;
}

// 모든 표 헤더 후보들이 쓰는 키워드를 한데 모아둔다. 데이터 행을 읽어 내려가다가
// "다른 표의 헤더처럼 보이는 행"(이 키워드들과 여러 개 매치되는 행)을 만나면
// 그건 지금 읽고 있는 표가 끝나고 다음 표가 시작된 것으로 보고 멈춘다.
// (예: 채권 비교 표 바로 밑에 노트 한 줄만 끼고 자동계산 표가 바로 이어지는 경우)
const ALL_HEADER_KEYWORDS = [
  "구분", "채권명", "만기", "표면이율", "개인 세전", "세전 연", "최고세율 환산",
  "제안 최고세율", "제안 환산", "신용", "발행기관", "비고", "핵심 포인트", "적합 고객",
  "잔존일수", "연환산 총수익", "총 연환산 수익", "과세 이자", "비과세 차익",
  "일반 세후", "일반세율 세후", "최고세율 세후", "단순 최고세율 환산수익률",
  "투자기간", "기간 총수익", "과세표준", "예상 세금", "세후 실제이익", "실제 기간수익률",
];

function looksLikeAnotherHeaderRow(row, excludeColIdx) {
  let matches = 0;
  for (let c = 0; c < row.length; c++) {
    if (c === excludeColIdx) continue;
    const cell = norm(row[c]);
    if (!cell) continue;
    if (ALL_HEADER_KEYWORDS.some((kw) => cell.includes(kw))) matches++;
  }
  return matches >= 2;
}

// 헤더 행 아래로 내려가며 keyCol(보통 첫 식별 컬럼)이 비어있지 않은 동안 계속 읽기
function readRowsBelow(grid, headerRowIdx, colMap, keyColKey, maxRows = 50) {
  const rows = [];
  const keyCol = colMap[keyColKey];
  if (keyCol === undefined) return rows;
  let blankStreak = 0;
  for (let r = headerRowIdx + 1; r < grid.length && rows.length < maxRows; r++) {
    const row = grid[r] || [];
    const keyVal = row[keyCol];
    if (isBlank(keyVal)) {
      blankStreak++;
      if (blankStreak >= 2) break; // 빈 행 2개 연속이면 표 종료로 판단
      continue;
    }
    blankStreak = 0;
    // 다음 "섹션 제목"처럼 보이는 한 칸짜리 텍스트(다른 열이 전부 비어있음)는 표가 아니므로 종료
    const nonBlankCount = row.filter((v) => !isBlank(v)).length;
    if (nonBlankCount <= 1 && r !== headerRowIdx + 1) break;
    // 다른 표의 헤더 행으로 보이면 여기서 종료 (이 행 자체는 데이터로 넣지 않는다)
    if (looksLikeAnotherHeaderRow(row, keyCol)) break;
    rows.push({ r, row });
  }
  return rows;
}

function cellAt(row, colMap, key) {
  const idx = colMap[key];
  if (idx === undefined) return null;
  const v = row[idx];
  return isBlank(v) ? null : v;
}

// ---------- 시트별 파서 ----------

function parseBondTableFromSheet(grid) {
  // "채권별 입력값" 또는 "추천 채권 비교" 형태의 표를 라벨 기반으로 탐지
  const headerCandidates = [
    { key: "no", labels: ["구분"] },
    { key: "name", labels: ["채권명"] },
    { key: "maturity", labels: ["만기"] },
    { key: "coupon", labels: ["표면이율"] },
    { key: "preTaxYield", labels: ["개인 세전", "세전 연"] },
    { key: "proposedYield", labels: ["최고세율 환산", "제안 최고세율", "제안 환산"] },
    { key: "issuer", labels: ["신용", "발행기관"] },
    { key: "note", labels: ["비고"] },
    { key: "highlight", labels: ["핵심 포인트", "핵심포인트"] },
    { key: "suitableFor", labels: ["적합 고객", "적합고객"] },
  ];
  const header = findBestHeaderRow(grid, headerCandidates, { minMatches: 3 });
  if (!header || header.colMap.name === undefined) return null;

  const dataRows = readRowsBelow(grid, header.r, header.colMap, "name");
  const bonds = dataRows.map(({ row }, idx) => {
    const name = cellAt(row, header.colMap, "name");
    if (!name) return null;
    return {
      label: cellAt(row, header.colMap, "no") || `${idx + 1}`,
      name: norm(name),
      maturity: toDateStr(cellAt(row, header.colMap, "maturity")),
      coupon: toPercent(cellAt(row, header.colMap, "coupon")),
      preTaxYield: toPercent(cellAt(row, header.colMap, "preTaxYield")),
      proposedYield: toPercent(cellAt(row, header.colMap, "proposedYield")),
      issuer: cellAt(row, header.colMap, "issuer") ? norm(cellAt(row, header.colMap, "issuer")) : null,
      note: cellAt(row, header.colMap, "note") ? norm(cellAt(row, header.colMap, "note")) : null,
      highlight: cellAt(row, header.colMap, "highlight") ? norm(cellAt(row, header.colMap, "highlight")) : null,
      suitableFor: cellAt(row, header.colMap, "suitableFor") ? norm(cellAt(row, header.colMap, "suitableFor")) : null,
    };
  }).filter(Boolean);

  return bonds.length ? bonds : null;
}

function parseAnnualCalcFromSheet(grid) {
  const headerCandidates = [
    { key: "no", labels: ["구분"] },
    { key: "remainDays", labels: ["잔존일수"] },
    { key: "totalReturn", labels: ["연환산 총수익", "총 연환산 수익"] },
    { key: "taxedInterest", labels: ["과세 이자"] },
    { key: "taxFreeGain", labels: ["비과세 차익"] },
    { key: "afterGeneral", labels: ["일반 세후", "일반세율 세후"] },
    { key: "afterTop", labels: ["최고세율 세후"] },
    { key: "simpleYield", labels: ["단순 최고세율 환산수익률", "제안 환산수익률"] },
  ];
  const header = findBestHeaderRow(grid, headerCandidates, { minMatches: 3 });
  if (!header) return null;
  const keyCol = header.colMap.no !== undefined ? "no" : "totalReturn";
  const dataRows = readRowsBelow(grid, header.r, header.colMap, keyCol);
  const out = {};
  dataRows.forEach(({ row }) => {
    const label = cellAt(row, header.colMap, "no");
    if (!label) return;
    out[norm(label)] = {
      remainDays: cellAt(row, header.colMap, "remainDays"),
      totalReturn: toWon(cellAt(row, header.colMap, "totalReturn")),
      taxedInterest: toWon(cellAt(row, header.colMap, "taxedInterest")),
      taxFreeGain: toWon(cellAt(row, header.colMap, "taxFreeGain")),
      afterGeneral: toWon(cellAt(row, header.colMap, "afterGeneral")),
      afterTop: toWon(cellAt(row, header.colMap, "afterTop")),
      simpleYield: toPercent(cellAt(row, header.colMap, "simpleYield")),
    };
  });
  return Object.keys(out).length ? out : null;
}

function parseRealPeriodCalcFromSheet(grid) {
  const headerCandidates = [
    { key: "no", labels: ["구분"] },
    { key: "period", labels: ["투자기간"] },
    { key: "totalReturn", labels: ["기간 총수익"] },
    { key: "taxBase", labels: ["과세표준"] },
    { key: "tax", labels: ["예상 세금"] },
    { key: "taxFreeGain", labels: ["비과세 차익"] },
    { key: "afterTaxProfit", labels: ["세후 실제이익", "세후 실제 이익"] },
    { key: "periodYield", labels: ["실제 기간수익률"] },
  ];
  const header = findBestHeaderRow(grid, headerCandidates, { minMatches: 3 });
  if (!header) return null;
  const keyCol = header.colMap.no !== undefined ? "no" : "totalReturn";
  const dataRows = readRowsBelow(grid, header.r, header.colMap, keyCol);
  const out = {};
  dataRows.forEach(({ row }) => {
    const label = cellAt(row, header.colMap, "no");
    if (!label) return;
    out[norm(label)] = {
      period: cellAt(row, header.colMap, "period"),
      totalReturn: toWon(cellAt(row, header.colMap, "totalReturn")),
      taxBase: toWon(cellAt(row, header.colMap, "taxBase")),
      tax: toWon(cellAt(row, header.colMap, "tax")),
      taxFreeGain: toWon(cellAt(row, header.colMap, "taxFreeGain")),
      afterTaxProfit: toWon(cellAt(row, header.colMap, "afterTaxProfit")),
      periodYield: toPercent(cellAt(row, header.colMap, "periodYield")),
    };
  });
  return Object.keys(out).length ? out : null;
}

// 텍스트 블록(유의사항, 비교박스 등): 라벨 셀을 찾고 그 주변의 긴 텍스트 셀들을 수집
function findLongTextNear(grid, label, { maxLines = 12 } = {}) {
  const hits = findLabelCells(grid, label);
  for (const h of hits) {
    const collected = [];
    // 오른쪽으로
    const row = grid[h.r] || [];
    for (let c = h.c + 1; c < row.length; c++) {
      if (!isBlank(row[c])) collected.push(norm(row[c]));
    }
    // 아래로 여러 행
    for (let r = h.r + 1; r < Math.min(grid.length, h.r + 1 + maxLines); r++) {
      const v = (grid[r] || [])[h.c];
      if (isBlank(v)) break;
      collected.push(norm(v));
    }
    if (collected.length) return collected;
  }
  return null;
}

function parseWarnings(grid) {
  const text = findLongTextNear(grid, "투자 전 확인");
  if (!text) return null;
  const joined = text.join("\n");
  return joined
    .split(/\n|•/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function parseCompareBox(grid) {
  const hits = findLabelCells(grid, "종합과세 대상자");
  const titleHit = hits.find((h) => norm(grid[h.r][h.c]).includes("유리"));
  if (!titleHit) return null;
  // 보통 다음 행에 좌/우 두 컬럼 제목, 그 아래 본문
  for (let r = titleHit.r + 1; r < Math.min(grid.length, titleHit.r + 3); r++) {
    const row = grid[r] || [];
    const nonBlank = row.map((v, c) => ({ v: norm(v), c })).filter((x) => x.v);
    if (nonBlank.length >= 2) {
      const leftCol = nonBlank[0].c;
      const rightCol = nonBlank[1].c;
      const leftTitle = nonBlank[0].v;
      const rightTitle = nonBlank[1].v;
      const leftLines = [];
      const rightLines = [];
      for (let rr = r + 1; rr < Math.min(grid.length, r + 8); rr++) {
        const rrow = grid[rr] || [];
        const lv = norm(rrow[leftCol]);
        const rv = norm(rrow[rightCol]);
        if (!lv && !rv) break;
        if (lv) leftLines.push(...lv.split("\n"));
        if (rv) rightLines.push(...rv.split("\n"));
      }
      return { leftTitle, rightTitle, leftLines, rightLines };
    }
  }
  return null;
}

function parseSources(grid) {
  const hits = findLabelCells(grid, "URL");
  if (!hits.length) return null;
  const headerRow = hits[0].r;
  const labelCol = 0;
  const urlHits = [];
  for (let r = headerRow + 1; r < grid.length; r++) {
    const row = grid[r] || [];
    const label = norm(row[labelCol]);
    const url = row.find((v) => typeof v === "string" && /^https?:\/\//.test(v));
    if (label && url) urlHits.push({ label, url });
    else if (!label && !url) continue;
  }
  return urlHits.length ? urlHits : null;
}

function findTitleAndSubtitle(grid) {
  // 첫 시트 상단에서 가장 긴 텍스트 두 줄을 제목/부제목으로 추정
  const candidates = [];
  for (let r = 0; r < Math.min(grid.length, 10); r++) {
    const row = grid[r] || [];
    for (const v of row) {
      const s = norm(v);
      if (s && s.length >= 6) candidates.push({ r, text: s });
    }
    if (candidates.length >= 2) break;
  }
  return {
    title: candidates[0] ? candidates[0].text : "채권 절세형 고객 제안서",
    subtitle: candidates[1] ? candidates[1].text : "",
  };
}

// ---------- 메인 엔트리 ----------

function parseWorkbook(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer", cellDates: true });
  const sheetGrids = wb.SheetNames.map((name) => ({
    name,
    grid: sheetToGrid(wb.Sheets[name]),
  }));

  const warnings = [];

  // 제목/부제목: 이름에 "제안" 또는 "고객"이 들어간 시트 우선, 없으면 첫 시트
  const titleSheet =
    sheetGrids.find((s) => /제안|고객/.test(s.name)) || sheetGrids[0];
  const { title, subtitle } = findTitleAndSubtitle(titleSheet.grid);

  // 공통 입력값: 모든 시트에서 라벨 검색 (구체적인 라벨을 모든 시트에서 먼저 시도)
  const commonInputs = {
    baseDate: getCommonInputAcrossSheets(sheetGrids, ["기준일"]),
    investment: getCommonInputAcrossSheets(sheetGrids, ["투자금액"]),
    generalTaxRate: getCommonInputAcrossSheets(sheetGrids, ["일반 원천징수세율", "일반 원천세율", "일반세율"]),
    topTaxRate: getCommonInputAcrossSheets(sheetGrids, ["최고 한계세율", "최고한계세율", "최고세율"]),
    comprehensiveTaxThreshold: getCommonInputAcrossSheets(sheetGrids, ["금융소득 종합과세", "종합과세 기준"]),
  };

  // 채권 표: 모든 시트를 훑어 가장 매치가 좋은 표를 채택 (핵심포인트/적합고객 있는 표 우선)
  let bondTable = null;
  let bestScore = -1;
  for (const s of sheetGrids) {
    const t = parseBondTableFromSheet(s.grid);
    if (t) {
      const score = t.length * 10 + (t[0].highlight ? 2 : 0) + (t[0].suitableFor ? 2 : 0);
      if (score > bestScore) {
        bestScore = score;
        bondTable = t;
      }
    }
  }
  if (!bondTable) warnings.push("채권 비교 표를 찾지 못했습니다.");

  // 연환산 자동계산 / 실제기간 계산: 모든 시트 검색해서 첫 매치 사용
  let annualCalc = null;
  let realPeriodCalc = null;
  for (const s of sheetGrids) {
    if (!annualCalc) annualCalc = parseAnnualCalcFromSheet(s.grid);
    if (!realPeriodCalc) realPeriodCalc = parseRealPeriodCalcFromSheet(s.grid);
  }
  if (!annualCalc) warnings.push("연환산 세제효과 표를 찾지 못했습니다.");
  if (!realPeriodCalc) warnings.push("실제 투자기간 손익 표를 찾지 못했습니다.");

  // 채권별로 연환산/실기간 데이터 병합 (구분 라벨 매칭: "①","채권 1","채권1" 등 유연하게 매칭)
  function matchCalcEntry(calcObj, bond, idx) {
    if (!calcObj) return null;
    const candidates = [
      bond.label,
      `채권 ${idx + 1}`,
      `채권${idx + 1}`,
      `①②③④⑤⑥⑦⑧⑨`[idx],
    ].filter(Boolean);
    for (const key of Object.keys(calcObj)) {
      if (candidates.some((c) => key.includes(c) || c.includes(key))) return calcObj[key];
    }
    // fallback: index 순서대로
    const values = Object.values(calcObj);
    return values[idx] || null;
  }

  const bonds = (bondTable || []).map((b, idx) => ({
    ...b,
    annual: matchCalcEntry(annualCalc, b, idx),
    realPeriod: matchCalcEntry(realPeriodCalc, b, idx),
  }));

  // 텍스트 블록들
  let compareBox = null;
  let warnItems = null;
  let sources = null;
  for (const s of sheetGrids) {
    if (!compareBox) compareBox = parseCompareBox(s.grid);
    if (!warnItems) warnItems = parseWarnings(s.grid);
    if (!sources) sources = parseSources(s.grid);
  }

  return {
    title,
    subtitle,
    commonInputs: {
      baseDate: toDateStr(commonInputs.baseDate) || norm(commonInputs.baseDate) || null,
      investment: toWon(commonInputs.investment),
      generalTaxRate: toPercent(commonInputs.generalTaxRate),
      topTaxRate: toPercent(commonInputs.topTaxRate),
      comprehensiveTaxThreshold: toWon(commonInputs.comprehensiveTaxThreshold),
    },
    bonds,
    compareBox,
    warnItems,
    sources,
    parseWarnings: warnings,
  };
}

module.exports = { parseWorkbook };
