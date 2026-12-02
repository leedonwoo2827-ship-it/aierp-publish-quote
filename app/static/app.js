// AI ERP — 본체 화면 + 옆 채팅 패널. 빌드 없음.
const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const fmt = (v, f) => {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") {
    if (f === "pct") return (v * 100).toFixed(1) + "%";
    if (f === "won") return Math.round(v).toLocaleString("ko-KR") + "원";
    return Number.isInteger(v) ? v.toLocaleString("ko-KR") : v.toLocaleString("ko-KR", { maximumFractionDigits: 2 });
  }
  return String(v);
};

let CFG = null;
let VIEW = { type: "dashboard" };
let MODE = "ask";
let BUSY = false;

function toast(msg) {
  const t = $("#toast");
  t.textContent = msg;
  t.classList.add("show");
  clearTimeout(t._h);
  t._h = setTimeout(() => t.classList.remove("show"), 2800);
}

async function api(path, opts = {}) {
  const r = await fetch(path, { headers: { "Content-Type": "application/json" }, ...opts });
  const data = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(data.detail || r.statusText);
  return data;
}

// ---------- 시작 ----------
async function boot() {
  CFG = await api("/api/config");
  document.title = CFG.title;
  $("#title").textContent = CFG.title;
  $("#subtitle").textContent = CFG.subtitle || "";
  $("#assistantName").textContent = CFG.assistant_name || "AI 담당자";
  if (CFG.assistant_placeholder) $("#input").placeholder = CFG.assistant_placeholder;
  const prov = $("#provider");
  for (const o of prov.options) {
    if (!CFG.providers[o.value]) { o.disabled = true; o.textContent += " (없음)"; }
  }
  if (!CFG.providers.claude && CFG.providers.codex) prov.value = "codex";
  if (!CFG.is_local) {
    // 원격 접속: 고치기는 이 PC에서만
    $('#mode [data-mode="fix"]').remove();
    for (const el of document.querySelectorAll(".top-actions label, .top-actions a")) el.remove(); // 엑셀 올리기·받기는 이 PC에서만
    $("#providerNote").textContent = "공유 PC의 AI로 답합니다";
  }
  if (CFG.hide_dashboard) {
    // 대시보드가 없으면 첫 메뉴(시트 또는 폼)로 시작
    const i = (CFG.forms || []).findIndex((f) => !f.admin);
    const s = CFG.sheets.find((x) => !x.admin);
    VIEW = i >= 0 ? { type: "form", i } : s ? { type: "sheet", name: s.name } : VIEW;
  }
  setupChatWidth();
  setupMainToggle();
  renderNav();
  renderExamples();
  addMsg("bot", CFG.assistant_hello || "무엇을 도와드릴까요?");
  if (CFG.assistant_guide) addMsg("bot guide", CFG.assistant_guide); // 묻는 법 안내 카드
  show(VIEW);
}

function renderNav() {
  const nav = $("#nav");
  const link = (v, label) => `<a data-v='${esc(JSON.stringify(v))}'>${esc(label)}</a>`;
  const sheets = CFG.sheets.map((s) => [s, link({ type: "sheet", name: s.name }, s.label || s.name)]);
  const forms = (CFG.forms || []).map((f, i) => [f, link({ type: "form", i }, f.label)]);
  let h = CFG.hide_dashboard ? "" : link({ type: "dashboard" }, "대시보드");
  const userSheets = sheets.filter(([x]) => !x.admin), userForms = forms.filter(([x]) => !x.admin);
  if (userSheets.length) h += `<div class="group">대장</div>` + userSheets.map(([, a]) => a).join("");
  if (userForms.length) h += `<div class="group">도구</div>` + userForms.map(([, a]) => a).join("");
  const admin = [...sheets, ...forms].filter(([x]) => x.admin);
  if (admin.length) {
    const cur = esc(JSON.stringify(VIEW));
    const open = admin.some(([, a]) => a.includes(cur));
    h += `<details class="admin" ${open ? "open" : ""}><summary>관리 (이 PC 전용)</summary>${admin.map(([, a]) => a).join("")}</details>`;
  }
  nav.innerHTML = h;
  nav.onclick = (e) => {
    const a = e.target.closest("a[data-v]");
    if (a) show(JSON.parse(a.dataset.v));
  };
}

function markNav() {
  for (const a of $("#nav").querySelectorAll("a")) a.classList.toggle("on", a.dataset.v === JSON.stringify(VIEW));
}

async function show(v) {
  VIEW = v;
  markNav();
  try {
    if (v.type === "dashboard") await showDashboard();
    else if (v.type === "sheet") await showSheet(v.name);
    else if (v.type === "form") showForm(CFG.forms[v.i]);
  } catch (e) {
    $("#main").innerHTML = `<h2>열 수 없습니다</h2><p class="desc">${esc(e.message)}</p>`;
  }
}

// ---------- 대시보드 ----------
async function showDashboard() {
  const d = await api("/api/dashboard");
  let h = `<h2>대시보드</h2><p class="desc">${esc(d.month)} 기준 · 숫자는 엑셀에서 바로 계산합니다</p><div class="cards">`;
  for (const c of d.cards) h += `<div class="card"><div class="label">${esc(c.label)}</div><div class="value">${esc(fmt(c.value, c.format))}</div></div>`;
  h += `</div><div class="bars">`;
  for (const b of d.breakdowns) {
    const max = Math.max(1, ...b.items.map((i) => i.value));
    h += `<div class="card"><div class="label">${esc(b.label)}</div>`;
    for (const it of b.items.slice(0, 8))
      h += `<div class="bar-row"><span class="lbl">${esc(it.label)}</span><span class="track"><span class="fill" style="width:${(it.value / max) * 100}%"></span></span><span class="num">${esc(fmt(it.value, b.format))}</span></div>`;
    h += `</div>`;
  }
  $("#main").innerHTML = h + `</div>`;
}

// ---------- 시트 ----------
async function showSheet(name, keep = {}) {
  const s = CFG.sheets.find((x) => x.name === name);
  const st = { q: keep.q || "", status: keep.status || "" };
  const where = st.status && s.status_column ? JSON.stringify({ [s.status_column]: st.status }) : "";
  const d = await api(`/api/sheet/${encodeURIComponent(name)}?q=${encodeURIComponent(st.q)}&where=${encodeURIComponent(where)}`);
  const cols = (s.columns || []).map((c) => c.name);
  let h = `<h2>${esc(s.label || s.name)}</h2><p class="desc">${esc(s.desc || "")}${s.key ? " · 칸을 눌러 바로 고칠 수 있습니다" : ""}</p>`;
  h += `<div class="toolbar"><input type="search" id="q" placeholder="검색" value="${esc(st.q)}">`;
  if (s.statuses) {
    h += `<button class="chip ${st.status ? "" : "on"}" data-st="">전체</button>`;
    for (const x of s.statuses) h += `<button class="chip ${st.status === x ? "on" : ""}" data-st="${esc(x)}">${esc(x)}</button>`;
  }
  h += `<span class="count">${d.total}건</span></div><div class="tablewrap"><table><thead><tr>`;
  for (const c of cols) h += `<th>${esc(c)}</th>`;
  h += `</tr></thead><tbody>`;
  for (const r of d.rows) {
    h += `<tr data-key="${esc(s.key ? r[s.key] : "")}">`;
    for (const c of cols) {
      const v = r[c];
      const isNum = typeof v === "number";
      const editable = s.key && c !== s.key;
      if (c === s.status_column && s.statuses && editable) {
        h += `<td><select data-col="${esc(c)}">${s.statuses.map((x) => `<option ${x === v ? "selected" : ""}>${esc(x)}</option>`).join("")}</select></td>`;
      } else {
        h += `<td class="${isNum ? "num" : ""}" ${editable ? `contenteditable="true" data-col="${esc(c)}"` : ""}>${esc(fmt(v))}</td>`;
      }
    }
    h += `</tr>`;
  }
  $("#main").innerHTML = h + `</tbody></table></div>`;

  const q = $("#q");
  q.onkeydown = (e) => e.key === "Enter" && showSheet(name, { q: q.value, status: st.status });
  for (const b of $("#main").querySelectorAll("[data-st]")) b.onclick = () => showSheet(name, { q: q.value, status: b.dataset.st });

  const save = async (el, value) => {
    const key = el.closest("tr").dataset.key;
    const col = el.dataset.col;
    let val = value.trim();
    if (val !== "" && /^-?[\d,]+(\.\d+)?$/.test(val)) val = Number(val.replace(/,/g, ""));
    el.classList.add("saving");
    try {
      await api(`/api/sheet/${encodeURIComponent(name)}/row`, { method: "POST", body: JSON.stringify({ key, changes: { [col]: val } }) });
      toast(`${key} · ${col} 저장`);
    } catch (e) { toast("저장 실패: " + e.message); }
    el.classList.remove("saving");
  };
  for (const td of $("#main").querySelectorAll("td[contenteditable]")) {
    td.dataset.orig = td.textContent;
    td.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); td.blur(); } };
    td.onblur = () => td.textContent !== td.dataset.orig && save(td, td.textContent).then(() => (td.dataset.orig = td.textContent));
  }
  for (const sel of $("#main").querySelectorAll("td select")) sel.onchange = () => save(sel, sel.value);
}

// ---------- 도구 폼 ----------
function showForm(f) {
  let h = `<h2>${esc(f.label)}</h2><p class="desc">${esc(f.desc || "본체에서 바로 계산합니다. 같은 도구를 옆 AI 담당자도 씁니다.")}</p><div class="formcard"><form id="tf"><div class="formgrid">`;
  for (const x of f.fields) {
    h += `<label>${esc(x.label || x.name)}`;
    if (x.options) h += `<select name="${esc(x.name)}">${x.options.map((o) => `<option ${o === x.default ? "selected" : ""}>${esc(o)}</option>`).join("")}</select>`;
    else h += `<input name="${esc(x.name)}" type="${x.type === "number" ? "number" : "text"}" value="${esc(x.default ?? "")}" ${x.placeholder ? `placeholder="${esc(x.placeholder)}"` : ""}>`;
    h += `</label>`;
  }
  h += `</div><button class="btn primary">${esc(f.button || "계산")}</button></form><div class="result" id="res"></div></div>`;
  $("#main").innerHTML = h;
  $("#tf").onsubmit = async (e) => {
    e.preventDefault();
    const args = {};
    for (const x of f.fields) {
      const v = e.target.elements[x.name].value;
      if (v === "") continue;
      args[x.name] = x.type === "number" ? Number(v) : v;
    }
    $("#res").innerHTML = `<span class="thinking muted">계산 중</span>`;
    try {
      const d = await api(`/api/tool/${f.tool}`, { method: "POST", body: JSON.stringify({ args }) });
      $("#res").innerHTML = renderValue(d.result);
    } catch (err) { $("#res").innerHTML = `<div class="msg error">${esc(err.message)}</div>`; }
  };
}

function renderValue(v) {
  if (Array.isArray(v)) {
    if (!v.length) return `<p class="muted">결과 없음</p>`;
    if (typeof v[0] !== "object") return `<p>${v.map(esc).join(", ")}</p>`;
    const cols = [...new Set(v.flatMap((r) => Object.keys(r)))];
    return `<div class="tablewrap"><table><thead><tr>${cols.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${v
      .map((r) => `<tr>${cols.map((c) => `<td class="${typeof r[c] === "number" ? "num" : ""}">${typeof r[c] === "object" && r[c] !== null ? esc(JSON.stringify(r[c])) : esc(fmt(r[c]))}</td>`).join("")}</tr>`)
      .join("")}</tbody></table></div>`;
  }
  if (v && typeof v === "object") {
    let h = `<table class="kv">`;
    const nested = [];
    for (const [k, x] of Object.entries(v)) {
      if (k === "ok") continue; // 내부 표시값
      if (x && typeof x === "object") nested.push([k, x]);
      else h += `<tr><td>${esc(k)}</td><td class="${typeof x === "number" ? "num" : ""}">${esc(fmt(x))}</td></tr>`;
    }
    h += `</table>`;
    // 표(객체 배열)를 먼저, 그다음 요약값, 나머지 묶음
    const isTable = (x) => Array.isArray(x) && x.length && typeof x[0] === "object";
    let top = "";
    for (const [k, x] of nested.filter(([, x]) => isTable(x))) top += `<h4 style="margin:4px 0 6px">${esc(k)}</h4>${renderValue(x)}`;
    for (const [k, x] of nested.filter(([, x]) => !isTable(x))) h += `<h4 style="margin:14px 0 6px">${esc(k)}</h4>${renderValue(x)}`;
    return top + (top ? `<div style="height:12px"></div>` : "") + h;
  }
  return `<p>${esc(fmt(v))}</p>`;
}

// ---------- 엑셀 올리기 ----------
$("#upload").onchange = async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  const fd = new FormData();
  fd.append("file", f);
  try {
    const r = await fetch("/api/upload", { method: "POST", body: fd });
    const d = await r.json();
    if (!r.ok) throw new Error(d.detail);
    toast(d.report.join(" / "));
    show(VIEW);
  } catch (err) { toast("올리기 실패: " + err.message); }
  e.target.value = "";
};

// ---------- 채팅 패널 폭 ----------
const WIDTH_KEY = "erp_chat_w";
const MAIN_DEFAULT_W = 420; // 처음 열 때 본체(대시보드) 폭. 나머지는 모두 채팅
function defaultChatWidth() {
  const nav = $("#nav") ? $("#nav").offsetWidth || 200 : 200;
  return window.innerWidth - nav - MAIN_DEFAULT_W;
}
function applyChatWidth(w) {
  const nav = $("#nav") ? $("#nav").offsetWidth || 200 : 200;
  const max = Math.max(360, window.innerWidth - nav - 360); // 본체가 360px 밑으로 줄지 않게
  w = Math.min(max, Math.max(320, w));
  document.documentElement.style.setProperty("--chat-w", w + "px");
  return w;
}
function setupChatWidth() {
  let saved = null;
  try { saved = Number(localStorage.getItem(WIDTH_KEY)) || null; } catch (e) { saved = null; }
  applyChatWidth(saved || defaultChatWidth());
  // 창 크기가 바뀌면 다시 맞춘다 (직접 끌어 정한 폭이 없으면 기본 비율 유지)
  window.addEventListener("resize", () => {
    let s = null;
    try { s = Number(localStorage.getItem(WIDTH_KEY)) || null; } catch (e) { s = null; }
    applyChatWidth(s || defaultChatWidth());
  });
  const bar = $("#chatResize");
  if (!bar) return;
  bar.onmousedown = (e) => {
    e.preventDefault();
    bar.classList.add("on");
    document.body.classList.add("resizing");
    const move = (ev) => applyChatWidth(window.innerWidth - ev.clientX);
    const up = (ev) => {
      const w = applyChatWidth(window.innerWidth - ev.clientX);
      try { localStorage.setItem(WIDTH_KEY, String(w)); } catch (e2) { /* 저장 못 해도 동작 */ }
      bar.classList.remove("on");
      document.body.classList.remove("resizing");
      window.removeEventListener("mousemove", move);
      window.removeEventListener("mouseup", up);
    };
    window.addEventListener("mousemove", move);
    window.addEventListener("mouseup", up);
  };
  bar.ondblclick = () => {
    try { localStorage.removeItem(WIDTH_KEY); } catch (e) { /* 무시 */ }
    applyChatWidth(defaultChatWidth());
  };
}

// ---------- 채팅 ----------
$("#toggleChat").onclick = () => $(".layout").classList.toggle("nochat");

// ---------- 본체 접기 (채팅만 넓게) ----------
const MAIN_KEY = "erp_main_off";
function setMainOff(off, save = true) {
  $(".layout").classList.toggle("mainoff", off);
  if (off) $(".layout").classList.remove("nochat");
  $("#toggleMain").textContent = off ? "본체 펼치기 ▸" : "본체 접기 ◂";
  if (save) { try { localStorage.setItem(MAIN_KEY, off ? "1" : "0"); } catch (e) { /* 무시 */ } }
}
function setupMainToggle() {
  let saved = null;
  try { saved = localStorage.getItem(MAIN_KEY); } catch (e) { saved = null; }
  // 다른 PC는 채팅 위주라 처음엔 접어 둔다. 한 번 바꾸면 그 선택을 기억.
  const off = saved === null ? (!CFG.is_local || !!CFG.main_collapsed) : saved === "1";
  setMainOff(off, false);
  $("#toggleMain").onclick = () => setMainOff(!$(".layout").classList.contains("mainoff"));
}
for (const b of $("#mode").querySelectorAll("button"))
  b.onclick = () => {
    MODE = b.dataset.mode;
    for (const x of $("#mode").querySelectorAll("button")) x.classList.toggle("on", x === b);
    if (MODE === "fix") toast("고치기 모드: 시작 전에 git 스냅샷과 데이터 백업을 남깁니다");
  };

function renderExamples(list) {
  $("#examples").innerHTML = (list || CFG.assistant_examples || []).map((x) => `<button type="button">${esc(x)}</button>`).join("");
  // 추천 질문은 누르면 바로 보낸다
  $("#examples").onclick = (e) => {
    if (e.target.tagName === "BUTTON" && !BUSY) send(e.target.textContent);
  };
}

// AI 답 끝의 "**다음 질문**" 목록을 떼어 내 버튼으로 바꾼다
function takeSuggestions(text) {
  const m = String(text).match(/\n?\s*(?:#+\s*)?\**다음 질문\**\s*:?\s*\n((?:\s*[-*]\s+.+\n?)+)\s*$/);
  if (!m) return { body: text, next: null };
  const next = m[1].split("\n").map((l) => l.replace(/^\s*[-*]\s+/, "").trim()).filter(Boolean);
  return { body: text.slice(0, m.index).trimEnd(), next };
}

function md(src) {
  // 작은 마크다운: 표, 목록, 굵게, 코드, 제목
  const lines = String(src).replace(/\r/g, "").split("\n");
  let out = "", i = 0;
  const inline = (s) => esc(s).replace(/`([^`]+)`/g, "<code>$1</code>").replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>");
  while (i < lines.length) {
    const l = lines[i];
    if (/^\s*\|.*\|\s*$/.test(l) && i + 1 < lines.length && /^\s*\|[\s:|-]+\|\s*$/.test(lines[i + 1])) {
      const row = (x) => x.trim().replace(/^\||\|$/g, "").split("|").map((c) => c.trim());
      const head = row(l);
      i += 2;
      let t = `<table><thead><tr>${head.map((c) => `<th>${inline(c)}</th>`).join("")}</tr></thead><tbody>`;
      while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) {
        t += `<tr>${row(lines[i]).map((c) => `<td class="${/^[\d,.\-원%]+$/.test(c) ? "num" : ""}">${inline(c)}</td>`).join("")}</tr>`;
        i++;
      }
      out += `<div class="tscroll">${t}</tbody></table></div>`;
      continue;
    }
    if (/^\s*[-*] /.test(l)) {
      out += "<ul>";
      while (i < lines.length && /^\s*[-*] /.test(lines[i])) out += `<li>${inline(lines[i++].replace(/^\s*[-*] /, ""))}</li>`;
      out += "</ul>";
      continue;
    }
    if (/^\s*\d+\. /.test(l)) {
      out += "<ol>";
      while (i < lines.length && /^\s*\d+\. /.test(lines[i])) out += `<li>${inline(lines[i++].replace(/^\s*\d+\. /, ""))}</li>`;
      out += "</ol>";
      continue;
    }
    const hm = l.match(/^(#{1,4})\s+(.*)/);
    if (hm) { out += `<p><b>${inline(hm[2])}</b></p>`; i++; continue; }
    if (l.trim()) out += /^\s*⚠/.test(l) ? `<p class="warn">${inline(l)}</p>` : `<p>${inline(l)}</p>`; // ⚠ 줄은 강조
    i++;
  }
  return out;
}

function addMsg(kind, text) {
  const d = document.createElement("div");
  d.className = "msg " + kind;
  if (kind.startsWith("bot")) d.innerHTML = md(text);
  else d.textContent = text;
  $("#msgs").appendChild(d);
  $("#msgs").scrollTop = 1e9;
  return d;
}

function addTool(name, input) {
  const d = document.createElement("div");
  d.className = "tool";
  const args = Object.entries(input || {}).map(([k, v]) => `${k}=${typeof v === "object" ? JSON.stringify(v) : v}`).join(", ");
  d.innerHTML = `도구 <b>${esc(name)}</b>${args ? " · " + esc(args.slice(0, 120)) : ""}`;
  $("#msgs").appendChild(d);
  $("#msgs").scrollTop = 1e9;
}

async function send(text) {
  if (BUSY || !text.trim()) return;
  BUSY = true;
  $("#send").disabled = true;
  addMsg("user", text);
  const wait = addMsg("info", "생각 중");
  wait.classList.add("thinking");
  try {
    const r = await fetch("/api/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ message: text, session: CFG.session, provider: $("#provider").value, mode: MODE }),
    });
    const reader = r.body.getReader();
    const dec = new TextDecoder();
    let buf = "";
    for (;;) {
      const { value, done } = await reader.read();
      if (done) break;
      buf += dec.decode(value, { stream: true });
      let k;
      while ((k = buf.indexOf("\n\n")) >= 0) {
        const chunk = buf.slice(0, k).replace(/^data: /, "");
        buf = buf.slice(k + 2);
        let ev;
        try { ev = JSON.parse(chunk); } catch { continue; }
        if (ev.kind === "text") {
          const { body, next } = takeSuggestions(ev.text);
          if (body.trim()) addMsg("bot", body);
          if (next && next.length) renderExamples(next);
        }
        else if (ev.kind === "tool") addTool(ev.name, ev.input);
        else if (ev.kind === "info") addMsg("info", ev.text);
        else if (ev.kind === "error") addMsg("error", ev.text);
        $("#msgs").appendChild(wait);
      }
    }
  } catch (e) {
    addMsg("error", e.message);
  }
  wait.remove();
  BUSY = false;
  $("#send").disabled = false;
  show(VIEW); // AI가 데이터를 바꿨을 수 있다
  if (MODE === "fix") {
    const keep = CFG.session; // 대화는 이어 간다
    CFG = await api("/api/config");
    CFG.session = keep;
    renderNav(); markNav();
  }
}

$("#composer").onsubmit = (e) => {
  e.preventDefault();
  const v = $("#input").value;
  $("#input").value = "";
  send(v);
};
$("#input").onkeydown = (e) => {
  if (e.key === "Enter" && !e.shiftKey && !e.isComposing) { e.preventDefault(); $("#composer").requestSubmit(); }
};

boot();
