const express = require("express");
const multer = require("multer");
const { parseWorkbook } = require("./lib/parser");
const { renderHtml, escapeHtml } = require("./lib/htmlTemplate");
const { generateDocx } = require("./lib/docxTemplate");

const app = express();

// 서버리스(Netlify Functions 등) 환경에서는 요청마다 별도 인스턴스일 수 있어
// 메모리에 결과를 저장해두고 나중에 다시 꺼내오는 방식이 항상 보장되지 않는다.
// 그래서 /generate 요청 하나로 바로 HTML 결과 + 워드파일(base64 data URI 다운로드 링크)을
// 함께 만들어 응답한다 (완전히 무상태 / stateless).
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 6 * 1024 * 1024 }, // 6MB (서버리스 함수 요청 본문 제한을 고려)
});

const PAGE_SHELL = (body) => `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>채권 절세형 제안서 자동 생성기</title>
<style>
  :root{ --navy:#0f2c4c; --navy-light:#1c4a7a; --bg:#f5f6f8; --line:#e3e7ec; --muted:#66788c; }
  *{box-sizing:border-box;}
  body{ margin:0; font-family:'Pretendard','Malgun Gothic','Apple SD Gothic Neo',sans-serif; background:var(--bg); color:#22303f; min-height:100vh; display:flex; align-items:center; justify-content:center; padding:24px; }
  .card{ background:#fff; border:1px solid var(--line); border-radius:16px; padding:40px; max-width:520px; width:100%; box-shadow:0 4px 16px rgba(15,44,76,0.08); }
  h1{ font-size:20px; color:var(--navy); margin:0 0 8px; }
  p.desc{ font-size:13.5px; color:var(--muted); margin:0 0 28px; line-height:1.6; }
  .drop{ border:2px dashed var(--line); border-radius:12px; padding:36px 20px; text-align:center; cursor:pointer; transition:.15s; }
  .drop:hover, .drop.dragover{ border-color:var(--navy-light); background:#f4f7fb; }
  .drop input{ display:none; }
  .drop .icon{ font-size:32px; margin-bottom:8px; }
  .drop .filename{ margin-top:10px; font-size:13px; color:var(--navy); font-weight:600; }
  button{ margin-top:20px; width:100%; background:var(--navy); color:#fff; border:none; border-radius:10px; padding:14px; font-size:15px; font-weight:600; cursor:pointer; }
  button:disabled{ background:#9aa9b8; cursor:not-allowed; }
  .footnote{ margin-top:16px; font-size:11.5px; color:var(--muted); text-align:center; }
  .error{ background:#fbeceb; border:1px solid #f0cfcd; color:#7a2e2e; padding:14px 16px; border-radius:10px; font-size:13px; margin-bottom:20px; white-space:pre-line; }
  a.btn{ display:inline-block; text-decoration:none; }
</style>
</head>
<body>${body}</body>
</html>`;

function homePage() {
  return PAGE_SHELL(`
    <div class="card">
      <h1>채권 절세형 제안서 자동 생성기</h1>
      <p class="desc">채권 절세형 고객제안서 엑셀 파일을 올리면, 웹페이지와 워드(.docx) 제안서를 자동으로 만들어 드립니다. 시트 이름이나 채권 개수가 조금 달라도 자동으로 인식합니다.</p>
      <form id="form" action="/generate" method="post" enctype="multipart/form-data">
        <label class="drop" id="drop">
          <div class="icon">📄</div>
          <div>엑셀 파일(.xlsx)을 여기로 끌어다 놓거나 클릭해서 선택하세요</div>
          <div class="filename" id="filename"></div>
          <input type="file" name="file" id="fileInput" accept=".xlsx,.xls" required />
        </label>
        <button type="submit" id="submitBtn">제안서 만들기</button>
      </form>
      <div class="footnote">본 도구는 설명용 자동 계산 결과를 제공하며, 실제 세무 판단은 전문가 확인이 필요합니다.</div>
    </div>
    <script>
      const drop = document.getElementById('drop');
      const input = document.getElementById('fileInput');
      const filenameEl = document.getElementById('filename');
      const btn = document.getElementById('submitBtn');
      input.addEventListener('change', () => {
        if (input.files[0]) filenameEl.textContent = '선택됨: ' + input.files[0].name;
      });
      ['dragover'].forEach(evt => drop.addEventListener(evt, (e) => { e.preventDefault(); drop.classList.add('dragover'); }));
      ['dragleave','drop'].forEach(evt => drop.addEventListener(evt, (e) => { e.preventDefault(); drop.classList.remove('dragover'); }));
      drop.addEventListener('drop', (e) => {
        if (e.dataTransfer.files[0]) {
          input.files = e.dataTransfer.files;
          filenameEl.textContent = '선택됨: ' + e.dataTransfer.files[0].name;
        }
      });
      document.getElementById('form').addEventListener('submit', () => {
        btn.disabled = true;
        btn.textContent = '생성 중... (몇 초 정도 걸릴 수 있어요)';
      });
    </script>
  `);
}

app.get("/", (req, res) => {
  res.send(homePage());
});

app.post("/generate", upload.single("file"), async (req, res) => {
  if (!req.file) {
    return res.status(400).send(PAGE_SHELL(`
      <div class="card">
        <h1>채권 절세형 제안서 자동 생성기</h1>
        <div class="error">파일이 첨부되지 않았습니다. 다시 시도해주세요.</div>
        <a class="btn" href="/"><button>돌아가기</button></a>
      </div>
    `));
  }
  try {
    const data = parseWorkbook(req.file.buffer);
    if (!data.bonds || data.bonds.length === 0) {
      return res.status(422).send(PAGE_SHELL(`
        <div class="card">
          <h1>제안서를 만들 수 없었어요</h1>
          <div class="error">업로드하신 파일에서 채권 정보(채권명, 만기, 표면이율 등)를 찾지 못했습니다.\n"채권 절세형 고객제안서" 계열 템플릿 형식인지 확인해주세요.</div>
          <a class="btn" href="/"><button>다른 파일로 다시 시도</button></a>
        </div>
      `));
    }
    const html = renderHtml(data);
    const docxBuffer = await generateDocx(data);
    const filename = (data.title || "채권_절세형_고객제안서").replace(/[\\/:*?"<>|]/g, "");
    const b64 = docxBuffer.toString("base64");
    const dataUri = `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`;

    const downloadBar = `
      <div id="downloadBar" style="position:sticky;top:0;z-index:10;background:#0f2c4c;color:#fff;padding:10px 16px;display:flex;gap:12px;align-items:center;justify-content:center;font-family:sans-serif;font-size:13px;flex-wrap:wrap;">
        <span>자동 생성된 제안서입니다.</span>
        <a download="${escapeHtml(filename)}.docx" href="${dataUri}" style="color:#fff;background:#b8893f;padding:6px 14px;border-radius:20px;text-decoration:none;font-weight:600;">워드 파일 다운로드</a>
        <button onclick="window.print()" style="color:#0f2c4c;background:#fff;border:none;padding:6px 14px;border-radius:20px;font-weight:600;cursor:pointer;">PDF로 저장 / 인쇄</button>
        <a href="/" style="color:#cfe0f5;text-decoration:underline;">새로 만들기</a>
      </div>`;

    res.send(html.replace("<body>", `<body>${downloadBar}`));
  } catch (err) {
    console.error(err);
    res.status(500).send(PAGE_SHELL(`
      <div class="card">
        <h1>오류가 발생했습니다</h1>
        <div class="error">파일을 처리하는 중 문제가 생겼습니다. 엑셀(.xlsx) 파일이 맞는지 확인 후 다시 시도해주세요.</div>
        <a class="btn" href="/"><button>다시 시도</button></a>
      </div>
    `));
  }
});

app.get("/healthz", (req, res) => res.send("ok"));

// Netlify Functions 등 서버리스 환경에서는 이 모듈을 require해서 감싸 쓰고,
// 로컬/일반 Node 서버로 직접 실행할 때만 포트를 열어 리슨한다.
if (require.main === module) {
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, () => console.log(`Bond proposal app listening on :${PORT}`));
}

module.exports = app;
