 JS
/**
 * 파싱된 데이터(data) -> 채권 절세형 고객 제안서 HTML 문자열
 * 채권 개수(N)에 관계없이 동적으로 렌더링한다.
 * 업로드된 파일에서 온 텍스트는 전부 escapeHtml 처리하여 XSS를 방지한다.
 */
 
function escapeHtml(s) {
  if (s === null || s === undefined) return "";
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}
 
function nl2br(s) {
  return escapeHtml(s).replace(/\n/g, "<br>");
}
 
function wonToNumber(s) {
  if (s === null || s === undefined) return 0;
  const n = Number(String(s).replace(/[^\d.-]/g, ""));
  return Number.isNaN(n) ? 0 : n;
}
 
function renderHtml(data) {
  const bonds = data.bonds || [];
 
  const bondCards = bonds
    .map((b, i) => {
      const badgeLabel = b.label ? escapeHtml(b.label) : `${i + 1}`;
      return `
      <div class="bond-card">
        <span class="badge">${badgeLabel} 채권</span>
        <h4>${escapeHtml(b.name)}</h4>
        <table>
          ${b.maturity ? `<tr><td>만기일</td><td>${escapeHtml(b.maturity)}</td></tr>` : ""}
          ${b.coupon ? `<tr><td>표면이율</td><td>${escapeHtml(b.coupon)}</td></tr>` : ""}
          ${b.preTaxYield ? `<tr><td>개인 세전 연수익률</td><td>${escapeHtml(b.preTaxYield)}</td></tr>` : ""}
          ${b.issuer ? `<tr><td>발행/신용</td><td>${escapeHtml(b.issuer)}</td></tr>` : ""}
          ${b.annual && b.annual.remainDays ? `<tr><td>잔존일수</td><td>${escapeHtml(b.annual.remainDays)}일</td></tr>` : ""}
        </table>
        ${b.proposedYield ? `
        <div class="rate-highlight">
          <span>제안 환산 수익률</span>
          <b>${escapeHtml(b.proposedYield)}</b>
        </div>` : ""}
        ${(b.highlight || b.suitableFor) ? `
        <div class="points">
          ${(b.highlight || "").split("\n").filter(Boolean).map((t) => `<span>${escapeHtml(t)}</span>`).join("")}
          ${(b.suitableFor || "").split("\n").filter(Boolean).map((t) => `<span>${escapeHtml(t)}</span>`).join("")}
        </div>` : ""}
      </div>`;
    })
    .join("\n");
 
  const hasAnnual = bonds.some((b) => b.annual);
  const hasRealPeriod = bonds.some((b) => b.realPeriod);
 
  const annualRows = bonds
    .map((b, i) => {
      const a = b.annual || {};
      return `<tr>
        <td class="label">${escapeHtml(b.label || i + 1)} ${escapeHtml(b.name)}</td>
        <td>${escapeHtml(a.totalReturn || "-")}</td>
        <td>${escapeHtml(a.taxedInterest || "-")}</td>
        <td>${escapeHtml(a.taxFreeGain || "-")}</td>
        <td class="pos">${escapeHtml(a.afterGeneral || "-")}</td>
        <td class="pos">${escapeHtml(a.afterTop || "-")}</td>
        <td>${escapeHtml(b.proposedYield || a.simpleYield || "-")}</td>
      </tr>`;
    })
    .join("\n");
 
  const realPeriodRows = bonds
    .map((b, i) => {
      const p = b.realPeriod || {};
      return `<tr>
        <td class="label">${escapeHtml(b.label || i + 1)} ${escapeHtml(b.name)}</td>
        <td>${p.period !== undefined && p.period !== null ? escapeHtml(p.period) + "일" : "-"}</td>
        <td>${escapeHtml(p.totalReturn || "-")}</td>
        <td>${escapeHtml(p.taxBase || "-")}</td>
        <td>${escapeHtml(p.tax || "-")}</td>
        <td>${escapeHtml(p.taxFreeGain || "-")}</td>
        <td class="pos">${escapeHtml(p.afterTaxProfit || "-")}</td>
        <td>${escapeHtml(p.periodYield || "-")}</td>
      </tr>`;
    })
    .join("\n");
 
  const ci = data.commonInputs || {};
  const metaChips = [
    ci.baseDate ? `<div>기준일 <strong>${escapeHtml(ci.baseDate)}</strong></div>` : "",
    ci.investment ? `<div>투자금액(예시) <strong>${escapeHtml(ci.investment)}</strong></div>` : "",
    ci.generalTaxRate ? `<div>일반 원천징수세율 <strong>${escapeHtml(ci.generalTaxRate)}</strong></div>` : "",
    ci.topTaxRate ? `<div>최고 한계세율 <strong>${escapeHtml(ci.topTaxRate)}</strong></div>` : "",
    ci.comprehensiveTaxThreshold ? `<div>금융소득 종합과세 기준 <strong>${escapeHtml(ci.comprehensiveTaxThreshold)}</strong></div>` : "",
  ].filter(Boolean).join("\n");
 
  const compareBoxHtml = data.compareBox ? `
  <section>
    <h2><span class="num">2</span>왜 종합과세 대상자에게 유리할까요?</h2>
    <div class="compare-box">
      <div class="col bad">
        <h4>${escapeHtml(data.compareBox.leftTitle || "일반 예금·고쿠폰 채권")}</h4>
        ${(data.compareBox.leftLines || []).map((l) => escapeHtml(l)).join("<br>")}
      </div>
      <div class="col good">
        <h4>${escapeHtml(data.compareBox.rightTitle || "저쿠폰 채권")}</h4>
        ${(data.compareBox.rightLines || []).map((l) => escapeHtml(l)).join("<br>")}
      </div>
    </div>
  </section>` : "";
 
  const warnHtml = (data.warnItems && data.warnItems.length) ? `
  <section>
    <h2><span class="num">${data.compareBox ? "5" : "4"}</span>투자 전 확인사항</h2>
    <div class="warn">
      <ul>
        ${data.warnItems.map((w) => `<li>${escapeHtml(w)}</li>`).join("\n")}
      </ul>
    </div>
  </section>` : "";
 
  const sourcesHtml = (data.sources && data.sources.length) ? `
    <div class="sources">
      근거자료:
      ${data.sources.map((s) => `<a href="${escapeHtml(s.url)}" target="_blank" rel="noopener">${escapeHtml(s.label)}</a>`).join(" · ")}
    </div>` : "";
 
  const annualChartLabels = JSON.stringify(bonds.map((b) => b.name));
  const annualChartGeneral = JSON.stringify(bonds.map((b) => wonToNumber(b.annual && b.annual.afterGeneral)));
  const annualChartTop = JSON.stringify(bonds.map((b) => wonToNumber(b.annual && b.annual.afterTop)));
 
  const periodChartLabels = JSON.stringify(bonds.map((b) => `${b.name}${b.realPeriod && b.realPeriod.period ? ` (${b.realPeriod.period}일)` : ""}`));
  const periodChartTax = JSON.stringify(bonds.map((b) => wonToNumber(b.realPeriod && b.realPeriod.tax)));
  const periodChartFree = JSON.stringify(bonds.map((b) => wonToNumber(b.realPeriod && b.realPeriod.taxFreeGain)));
  const periodChartAfter = JSON.stringify(bonds.map((b) => wonToNumber(b.realPeriod && b.realPeriod.afterTaxProfit)));
 
  return `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escapeHtml(data.title || "채권 절세형 고객 제안서")}</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.0/chart.umd.min.js"></script>
<style>
  :root{
    --navy:#0f2c4c; --navy-light:#1c4a7a; --gold:#b8893f; --gold-light:#e8d5b5;
    --bg:#f5f6f8; --card:#ffffff; --text:#22303f; --muted:#66788c; --line:#e3e7ec;
    --green:#1f7a4d; --red:#b23b3b;
  }
  *{box-sizing:border-box;}
  body{margin:0;font-family:'Pretendard','Malgun Gothic','Apple SD Gothic Neo',sans-serif;background:var(--bg);color:var(--text);line-height:1.55;}
  .wrap{max-width:1000px;margin:0 auto;padding:32px 24px 80px;}
  header.hero{background:linear-gradient(135deg,var(--navy) 0%, var(--navy-light) 100%);color:#fff;border-radius:16px;padding:40px 36px;margin-bottom:28px;position:relative;overflow:hidden;}
  header.hero::after{content:"";position:absolute;right:-60px;top:-60px;width:220px;height:220px;background:rgba(255,255,255,0.08);border-radius:50%;}
  header.hero .tag{display:inline-block;background:rgba(255,255,255,0.15);padding:4px 12px;border-radius:20px;font-size:12px;letter-spacing:.05em;margin-bottom:14px;}
  header.hero h1{font-size:26px;margin:0 0 10px;font-weight:700;}
  header.hero p{font-size:15px;color:#d8e3f0;margin:0;max-width:640px;}
  header.hero .meta{margin-top:20px;display:flex;gap:24px;flex-wrap:wrap;font-size:13px;color:#c7d6e8;}
  header.hero .meta strong{color:#fff;}
  section{background:var(--card);border-radius:14px;padding:28px 30px;margin-bottom:20px;box-shadow:0 1px 3px rgba(15,44,76,0.06);border:1px solid var(--line);}
  h2{font-size:18px;color:var(--navy);margin:0 0 18px;display:flex;align-items:center;gap:8px;}
  h2 .num{display:inline-flex;align-items:center;justify-content:center;width:26px;height:26px;border-radius:50%;background:var(--navy);color:#fff;font-size:13px;}
  .bond-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:18px;}
  .bond-card{border:1px solid var(--line);border-radius:12px;padding:18px 20px;background:#fbfcfd;position:relative;}
  .bond-card .badge{position:absolute;top:-12px;left:16px;background:var(--gold);color:#fff;font-size:12px;padding:3px 10px;border-radius:10px;font-weight:600;}
  .bond-card h4{margin:8px 0 12px;font-size:15px;color:var(--navy);}
  .bond-card table{width:100%;border-collapse:collapse;font-size:13px;}
  .bond-card table td{padding:5px 0;border-bottom:1px dashed var(--line);}
  .bond-card table td:first-child{color:var(--muted);width:38%;}
  .bond-card table td:last-child{text-align:right;font-weight:600;}
  .bond-card .rate-highlight{margin-top:12px;padding:10px 12px;background:var(--gold-light);border-radius:8px;display:flex;justify-content:space-between;align-items:center;}
  .bond-card .rate-highlight span{font-size:12px;color:#7a5a2a;}
  .bond-card .rate-highlight b{font-size:20px;color:#7a4a10;}
  .bond-card .points{margin-top:12px;font-size:12.5px;color:var(--muted);}
  .bond-card .points span{display:inline-block;background:#eef2f6;color:var(--navy-light);padding:2px 8px;border-radius:6px;margin:2px 4px 2px 0;font-size:11.5px;}
  .compare-box{display:grid;grid-template-columns:1fr 1fr;gap:16px;}
  @media (max-width:720px){.compare-box{grid-template-columns:1fr;} .bond-grid{grid-template-columns:1fr;}}
  .compare-box .col{border-radius:10px;padding:16px 18px;font-size:13px;}
  .compare-box .col.bad{background:#fbeceb;border:1px solid #f0cfcd;color:#7a2e2e;}
  .compare-box .col.good{background:#eaf5ef;border:1px solid #cfe9d9;color:#1f5c3a;}
  .compare-box .col h4{margin:0 0 8px;font-size:14px;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;margin-top:6px;}
  table.data th{background:var(--navy);color:#fff;padding:9px 10px;text-align:center;font-weight:600;font-size:12.5px;}
  table.data td{padding:9px 10px;border-bottom:1px solid var(--line);text-align:center;}
  table.data tbody tr:nth-child(even){background:#f9fafb;}
  table.data td.label{text-align:left;font-weight:600;color:var(--navy);}
  table.data td.pos{color:var(--green);font-weight:600;}
  .chart-wrap{margin-top:20px;height:260px;position:relative;}
  .callout{background:#f4f7fb;border-left:4px solid var(--navy-light);border-radius:0 8px 8px 0;padding:14px 18px;font-size:13px;color:var(--muted);margin-top:16px;}
  .warn{background:#fff8ec;border:1px solid #f0dfb8;border-radius:10px;padding:16px 20px;font-size:13px;color:#7a5a20;}
  .warn ul{margin:0;padding-left:18px;}
  .warn li{margin-bottom:6px;}
  footer{text-align:center;font-size:11.5px;color:var(--muted);margin-top:24px;padding-top:16px;}
  .sources{font-size:11.5px;color:var(--muted);margin-top:10px;}
  .sources a{color:var(--navy-light);text-decoration:none;}
  .noticebar{background:#fff3cd;border:1px solid #ffe08a;color:#7a5a00;font-size:12.5px;padding:10px 16px;border-radius:8px;margin-bottom:16px;}
  .print-fab{position:fixed;right:24px;bottom:24px;z-index:50;background:var(--navy);color:#fff;border:none;border-radius:28px;padding:14px 22px;font-size:14px;font-weight:600;box-shadow:0 4px 14px rgba(15,44,76,0.3);cursor:pointer;display:flex;align-items:center;gap:8px;}
  .print-fab:hover{background:var(--navy-light);}
  @media print{
    #downloadBar, .no-print, .print-fab{display:none !important;}
    body{background:#fff;}
    .wrap{max-width:none;padding:0;margin:0;}
    section{box-shadow:none;border:1px solid #d7dde4;break-inside:avoid;page-break-inside:avoid;}
    header.hero{-webkit-print-color-adjust:exact;print-color-adjust:exact;break-inside:avoid;}
    table.data th{-webkit-print-color-adjust:exact;print-color-adjust:exact;}
    .bond-card .badge{-webkit-print-color-adjust:exact;print-color-adjust:exact;}
    .chart-wrap{break-inside:avoid;page-break-inside:avoid;}
    a[href]:after{content:"";}
  }
</style>
</head>
<body>
<div class="wrap">
 
  ${(data.parseWarnings && data.parseWarnings.length) ? `<div class="noticebar">⚠ 일부 항목을 자동으로 찾지 못했습니다: ${data.parseWarnings.map(escapeHtml).join(", ")}</div>` : ""}
 
  <header class="hero">
    <div class="tag">채권 절세형 고객 제안서 (자동 생성)</div>
    <h1>${escapeHtml(data.title || "채권 절세형 고객 제안")}</h1>
    <p>${escapeHtml(data.subtitle || "")}</p>
    <div class="meta">${metaChips}</div>
  </header>
 
  <section>
    <h2><span class="num">1</span>추천 채권 비교</h2>
    <div class="bond-grid">
      ${bondCards}
    </div>
  </section>
 
  ${compareBoxHtml}
 
  ${hasAnnual ? `
  <section>
    <h2><span class="num">${data.compareBox ? "3" : "2"}</span>세제효과 예시 (연환산 기준)</h2>
    <table class="data">
      <thead><tr><th>채권</th><th>총 연환산 수익</th><th>과세 이자 추정</th><th>비과세 차익 추정</th><th>일반세율 세후</th><th>최고세율 세후</th><th>제안 환산수익률</th></tr></thead>
      <tbody>${annualRows}</tbody>
    </table>
    <div class="chart-wrap"><canvas id="chartAnnual"></canvas></div>
    <div class="callout">낮은 표면이율(쿠폰)만 과세되고, 매입가와 상환가의 차익은 비과세되므로 세율 구간이 높을수록 절세 효과가 커집니다.</div>
  </section>` : ""}
 
  ${hasRealPeriod ? `
  <section>
    <h2><span class="num">${data.compareBox ? "4" : "3"}</span>${ci.baseDate ? `작성일(${escapeHtml(ci.baseDate)}) ` : ""}매수 시, 만기까지 실제 투자기간 기준 손익</h2>
    <table class="data">
      <thead><tr><th>채권</th><th>투자기간</th><th>기간 총수익</th><th>과세표준 추정</th><th>예상 세금</th><th>비과세 차익 추정</th><th>세후 실제이익</th><th>실제 기간수익률</th></tr></thead>
      <tbody>${realPeriodRows}</tbody>
    </table>
    <div class="chart-wrap"><canvas id="chartPeriod"></canvas></div>
    <div class="callout">과세표준과 세금은 작성일부터 만기까지 표면이율을 일할 적용한 추정치입니다. 실제 이자지급일·보유기간 과표·세금 절사 방식에 따라 달라질 수 있습니다.</div>
  </section>` : ""}
 
  ${warnHtml}
 
  <footer>
    본 제안서는 업로드된 엑셀 파일로부터 자동 생성된 설명용 단순 계산 예시이며, 세무 관련 사항은 세무전문가 확인이 필요합니다.
    ${sourcesHtml}
  </footer>
</div>
 
<button class="print-fab no-print" onclick="window.print()">🖨️ PDF로 저장 / 인쇄</button>
 
<script>
${hasAnnual ? `
new Chart(document.getElementById('chartAnnual'), {
  type: 'bar',
  data: {
    labels: ${annualChartLabels},
    datasets: [
      { label: '일반세율 세후수익(원)', data: ${annualChartGeneral}, backgroundColor: '#1c4a7a' },
      { label: '최고세율 세후수익(원)', data: ${annualChartTop}, backgroundColor: '#b8893f' }
    ]
  },
  options: {
    responsive: true, maintainAspectRatio: false,
    plugins: { title: { display: true, text: '연환산 세후수익 비교', font: {size:13} }, legend: { position: 'bottom' } },
    scales: { y: { ticks: { callback: v => (v/10000)+'만원' } } }
  }
});` : ""}
${hasRealPeriod ? `
new Chart(document.getElementById('chartPeriod'), {
  type: 'bar',
  data: {
    labels: ${periodChartLabels},
    datasets: [
      { label: '예상 세금(원)', data: ${periodChartTax}, backgroundColor: '#b23b3b' },
      { label: '비과세 차익 추정(원)', data: ${periodChartFree}, backgroundColor: '#1f7a4d' },
      { label: '세후 실제이익(원)', data: ${periodChartAfter}, backgroundColor: '#1c4a7a' }
    ]
  },
  options: {
    responsive: true, maintainAspectRatio: false,
    plugins: { title: { display: true, text: '실제 투자기간 기준 손익 구성', font: {size:13} }, legend: { position: 'bottom' } },
    scales: { y: { ticks: { callback: v => (v/10000).toFixed(0)+'만원' } } }
  }
});` : ""}
</script>
</body>
</html>`;
}
 
module.exports = { renderHtml, escapeHtml };
