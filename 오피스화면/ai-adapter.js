"use strict";
// AI 오피스 ↔ 개구리 사무실 화면 연결
// 개구리 사무실 화면은 원래 로컬 서버(/api/office)에서 '사람들' 목록을 받는다.
// 여기서는 그 요청을 가로채, AI 오피스 업무 데이터(office/company.json · board.json · status/*.json)로
// 같은 모양의 목록을 만들어 넘긴다. 데이터 출처: 미리보기(예시) · 내 폴더 · GitHub 비공개 저장소.
(() => {
  const store = {
    get(k) { try { return localStorage.getItem(k) || sessionStorage.getItem(k); } catch { return null; } },
    set(k, v, persist) { try { (persist ? localStorage : sessionStorage).setItem(k, v); } catch {} },
    del(k) { try { localStorage.removeItem(k); sessionStorage.removeItem(k); } catch {} },
  };
  const IDB = { open() { return new Promise((res, rej) => { const r = indexedDB.open("ai-office", 1); r.onupgradeneeded = () => r.result.createObjectStore("kv"); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); },
    async get(k) { const db = await this.open(); return new Promise(res => { const q = db.transaction("kv").objectStore("kv").get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(undefined); }); },
    async set(k, v) { const db = await this.open(); return new Promise(res => { const tx = db.transaction("kv", "readwrite"); tx.objectStore("kv").put(v, k); tx.oncomplete = () => res(); tx.onerror = () => res(); }); } };
  const DEPT_HOME = {};               // 필요하면 부서별 자리 지정(지금은 화면이 알아서 배치)
  const isoOf = s => { const m = String(s || "").match(/(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/);
    return m ? new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]).toISOString() : new Date().toISOString(); };

  // ---------- 데이터 출처 ----------
  function folderSource(root) {
    const get = async (path, dir) => { const parts = path.split("/"); let h = root;
      for (let i = 0; i < parts.length; i++) { const last = i === parts.length - 1;
        if (last && !dir) return h.getFileHandle(parts[i]); h = await h.getDirectoryHandle(parts[i]); } return h; };
    return { kind: "folder", label: "내 폴더 · " + root.name, every: 3000,
      async write(path, text) {
        if (await root.queryPermission({ mode: "readwrite" }) !== "granted" && await root.requestPermission({ mode: "readwrite" }) !== "granted") throw new Error("쓰기 권한이 없어요");
        const parts = path.split("/"); let d = root; for (const n of parts.slice(0, -1)) d = await d.getDirectoryHandle(n, { create: true });
        const w = await (await d.getFileHandle(parts[parts.length - 1], { create: true })).createWritable(); await w.write(text); await w.close(); },
      async read(p) { return (await (await get(p)).getFile()).text(); },
      async list(p) { const d = await get(p, true), out = []; for await (const [n, h] of d.entries()) if (h.kind === "file") out.push(n); return out; } };
  }
  function githubSource(repo, token) {
    const enc = p => p.split("/").map(encodeURIComponent).join("/");
    const api = async (path, accept) => { const r = await fetch(`https://api.github.com/repos/${repo}/${path}`, { cache: "no-store",
      headers: { Authorization: `Bearer ${token}`, Accept: accept || "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28" } });
      if (!r.ok) { const e = new Error("GitHub " + r.status); e.status = r.status; throw e; } return r; };
    return { kind: "github", label: "GitHub · " + repo, every: 20000,
      async write(path, text) { const bytes = new TextEncoder().encode(text); let bin = ""; bytes.forEach(b => bin += String.fromCharCode(b));
        const r = await fetch(`https://api.github.com/repos/${repo}/contents/${enc(path)}`, { method: "PUT",
          headers: { Authorization: `Bearer ${token}`, Accept: "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28" },
          body: JSON.stringify({ message: "업무 요청: " + path.split("/").pop(), content: btoa(bin), branch: "main" }) });
        if (!r.ok) { const e = new Error("GitHub " + r.status); e.status = r.status; throw e; } },
      async read(p) { return (await api(`contents/${enc(p)}?ref=main`, "application/vnd.github.raw+json")).text(); },
      async list(p) { const j = await (await api(`contents/${enc(p)}?ref=main`)).json(); return (Array.isArray(j) ? j : []).filter(x => x.type === "file").map(x => x.name); } };
  }

  // ---------- 예시 데이터 ----------
  const DEMO = {
    company: { name: "심훈철 AI 오피스", staff: [
      { id: "chief", name: "나비서", dept: "비서실" }, { id: "training", name: "한연수", dept: "연수자료팀" },
      { id: "webapp", name: "고코딩", dept: "웹앱개발팀" }, { id: "media", name: "윤영상", dept: "영상홍보팀" },
      { id: "admin", name: "정문서", dept: "행정문서팀" }, { id: "qa", name: "꼼꼼이", dept: "품질검수팀" } ] },
    status: {
      chief: { state: "working", task: "T-104", message: "오늘 업무 5건 나눠 주는 중" },
      training: { state: "working", task: "T-101", message: "NotebookLM 연수 슬라이드 3/8 작성 중" },
      webapp: { state: "working", task: "T-102", message: "수업 퀴즈 웹앱 버튼 동작 테스트" },
      media: { state: "idle", task: "", message: "커피 한 잔" },
      admin: { state: "waiting", task: "T-103", message: "공문 발송 전에 대표님 확인 필요" },
      qa: { state: "reviewing", task: "T-101", message: "연수 자료 4~6장 검수 중" } },
    board: { tasks: [
      { id: "T-101", title: "NotebookLM 교원 연수 자료", team: "training", status: "진행", log: [{ t: "2026-12-02 09:10", who: "한연수", msg: "목차 확정" }, { t: "2026-12-02 09:40", who: "꼼꼼이", msg: "1~3장 검수 통과" }] },
      { id: "T-102", title: "수업 퀴즈 웹앱", team: "webapp", status: "진행", log: [{ t: "2026-12-02 09:20", who: "고코딩", msg: "문제 불러오기 완성" }] },
      { id: "T-103", title: "AI 융합실 물품 공문", team: "admin", status: "보류", question: "공문을 이대로 발송해도 될까요?", log: [{ t: "2026-12-02 09:30", who: "정문서", msg: "공문 초안 완성 — 대표 확인 요청" }] },
      { id: "T-104", title: "오늘 업무 정리", team: "chief", status: "진행", log: [{ t: "2026-12-02 08:50", who: "나비서", msg: "업무 요청 5건 접수" }] } ] },
  };

  // ---------- AI 오피스 데이터 → 개구리 사무실 '사람들' ----------
  const STATE = { working: "working", reviewing: "working", meeting: "working", waiting: "decision", blocked: "decision",
                  question: "decision", idle: "rest", done: "rest" };
  function toPeople(D) {
    const staff = (D.company && D.company.staff) || DEMO.company.staff;
    const tasks = (D.board && D.board.tasks) || [];
    return staff.map(s => {
      const st = D.status[s.id] || {}, status = STATE[st.state] || "rest";
      const task = tasks.find(t => t.id === st.task);
      const mine = tasks.filter(t => t.team === s.id);
      const log = [];
      for (const t of tasks) for (const l of (t.log || [])) if (l.who === s.name) log.push({ at: isoOf(l.t), k: "text", a: `${t.id} ${l.msg}`.slice(0, 60) });
      log.sort((a, b) => a.at.localeCompare(b.at));
      const msg = st.message || (task ? task.title : "");
      return {
        id: s.id, name: `${s.name} · ${s.dept}`, path: task ? `${task.id} ${task.title}` : (s.dept || ""),
        status, pending: status === "decision" ? 1 : 0,
        ask: status === "decision" ? String((task && task.question) || msg || "대표님 확인 필요").slice(0, 80) : "",
        sessions: 1, source: "hook", commits: mine.filter(t => t.status === "완료").length, kid: false, home: DEPT_HOME[s.id] || null,
        subs: [], subCount: 0, doing: msg && status !== "rest" ? { k: "text", a: msg.slice(0, 60) } : null, log: log.slice(-8),
      };
    });
  }

  let last = null;
  let src = null, cache = null, lastAt = 0, err = "", pendingFolder = null;
  // 처음 열 때: 저장해 둔 GitHub 연결 → 기억해 둔 폴더(업무 보드와 같이 씀) → 미리보기 순서
  const ready = (async () => {
    const repo = store.get("ghRepo"), token = store.get("ghToken");
    if (repo && token) { src = githubSource(repo, token); return; }
    if (!window.showDirectoryPicker || !window.indexedDB) return;
    try { const h = await IDB.get("root"); if (!h) return;
      if (await h.queryPermission({ mode: "read" }) === "granted") src = folderSource(h); else pendingFolder = h; } catch {}
  })();
  async function loadData() {
    if (!src) return { company: DEMO.company, board: DEMO.board, status: DEMO.status, inbox: [{ name: "demo.md", title: "학부모 상담 안내문", team: "행정문서팀", due: "" }], demo: true };
    if (cache && Date.now() - lastAt < src.every) return cache;
    const D = { company: null, board: null, status: {}, demo: false };
    try {
      try { D.company = JSON.parse(await src.read("office/company.json")); } catch (e) { if (e.status) throw e; }
      try { D.board = JSON.parse(await src.read("office/board.json")); } catch (e) { if (e.status) throw e; }
      for (const n of await src.list("office/status")) if (n.endsWith(".json")) {
        try { const j = JSON.parse(await src.read("office/status/" + n)); D.status[j.id || n.slice(0, -5)] = j; } catch {}
      }
      D.inbox = [];
      try { for (const n of (await src.list("업무요청함")).filter(n => /\.md$/i.test(n)).sort()) {
        const t = await src.read("업무요청함/" + n);
        D.inbox.push({ name: n, title: ((t.match(/^#\s*(?:업무\s*요청\s*:\s*)?(.+)$/m) || [, n.replace(/\.md$/i, "")])[1]).trim(),
          team: ((t.match(/담당 희망:\s*(.+)/) || [, ""])[1]).trim(), due: ((t.match(/마감:\s*(\d{4}-\d{2}-\d{2})/) || [, ""])[1]) }); } } catch {}
      err = ""; cache = D; lastAt = Date.now();
    } catch (e) {
      err = e.status === 401 || e.status === 403 ? "GitHub 토큰이 맞지 않거나 권한이 부족해요 — 🔗 GitHub 연결에서 다시 넣어 주세요."
          : e.status === 404 ? "저장소를 찾지 못했어요 — 저장소 이름과 토큰 권한을 확인해 주세요." : "업무 데이터를 잠시 읽지 못했어요 — 곧 다시 시도합니다.";
      if (!cache) throw e;
    }
    return cache;
  }

  // 화면의 /api/office · /api/config 요청을 가로챈다
  const realFetch = window.fetch.bind(window);
  window.fetch = async (url, opt) => {
    const u = String(url && url.url || url);
    if (u.endsWith("/api/config")) return new Response(JSON.stringify({ lang: "ko" }), { headers: { "content-type": "application/json" } });
    if (u.endsWith("/api/office")) {
      await ready;
      const D = await loadData(); last = D;
      renderConn(D);
      return new Response(JSON.stringify({ version: 1, now: new Date().toISOString(), hooks: true, demo: !!D.demo, people: toPeople(D) }),
                          { headers: { "content-type": "application/json" } });
    }
    return realFetch(url, opt);
  };

  // ---------- 위 막대 단추 ----------
  const $ = id => document.getElementById(id);
  function renderConn(D) {
    const el = $("ai-conn"); if (!el) return;
    el.textContent = src ? src.label : "미리보기(예시 데이터)";
    el.className = "ai-conn " + (src ? src.kind : "demo");
    const n = $("ai-err"); if (n) { n.textContent = err; n.hidden = !err; }
    const open = (D.board && D.board.tasks ? D.board.tasks.filter(t => t.status !== "완료").length : 0) + (D.inbox || []).length;
    const b = $("ai-open"); if (b) b.textContent = `📋 업무 보드 ${open ? "(" + open + ")" : ""}`;
    if (!$("ai-board").hidden) drawBoard();
  }

  // ---------- 업무 보드 ----------
  const esc = v => String(v == null ? "" : v).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const COLS = [["접수", "inbox"], ["대기", "wait"], ["진행", "work"], ["검수", "work"], ["보류", "ask"], ["완료", "done"]];
  function teamName(D, id) { const s = ((D.company && D.company.staff) || []).find(x => x.id === id); return s ? `${s.name} · ${s.dept}` : (id || ""); }
  function drawBoard() {
    const D = last; if (!D) return;
    const tasks = (D.board && D.board.tasks) || [], box = $("ai-cols");
    box.innerHTML = COLS.map(([st, tone]) => {
      const items = st === "접수" ? (D.inbox || []).map(x => ({ id: "📮", title: x.title, team: x.team || "자동 배정", due: x.due, inbox: true }))
        : tasks.filter(t => t.status === st).slice().reverse();
      const cards = items.map(t => {
        const lg = (t.log || []).slice(-4).map(l => `<li><time>${esc(String(l.t || "").slice(5, 16))}</time> ${esc(l.who)} — ${esc(l.msg)}</li>`).join("");
        const out = (t.outputs || []).map(o => `<li>${esc(o)}</li>`).join("");
        return `<details class="k ${tone}"><summary><span class="kid">${esc(t.id)}</span><b>${esc(t.title)}</b>
          <span class="meta">${esc(t.inbox ? t.team : teamName(D, t.team))}${t.due && t.due !== "없음" ? " · 마감 " + esc(t.due) : ""}</span>
          ${t.question ? `<span class="q">❓ ${esc(t.question)}</span>` : ""}</summary>
          ${t.inbox ? `<p class="small">지시서가 업무요청함에 있어요. Claude Code에서 <code>/work</code> 하면 접수됩니다.</p>` : ""}
          ${t.report ? `<p class="rep">${esc(t.report)}</p>` : ""}${out ? `<ul class="out">${out}</ul>` : ""}${lg ? `<ol class="lg">${lg}</ol>` : ""}</details>`;
      }).join("") || `<p class="none">없음</p>`;
      return `<section class="col"><h3>${st} <small>${items.length}</small></h3>${cards}</section>`;
    }).join("");
  }
  // ---------- 업무 지시 ----------
  function fillTeams() { const D = last || {}; const staff = ((D.company && D.company.staff) || DEMO.company.staff).filter(s => s.id !== "chief" && s.id !== "qa");
    $("ai-oteam").innerHTML = `<option value="">자동 배정</option>` + staff.map(s => `<option>${esc(s.dept)}</option>`).join(""); }
  async function submitOrder() {
    const title = $("ai-otitle").value.trim(), body = $("ai-obody").value.trim(), msg = $("ai-omsg");
    if (!title) { msg.textContent = "업무 제목을 적어 주세요."; $("ai-otitle").focus(); return; }
    const d = new Date(), p = n => String(n).padStart(2, "0");
    const now = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
    const md = `# 업무 요청: ${title}\n\n- 요청일: ${now}\n- 담당 희망: ${$("ai-oteam").value || "자동 배정"}\n- 마감: ${$("ai-odue").value || "없음"}\n- 중요도: ${$("ai-opri").value}\n\n## 내용\n${body || "(추가 설명 없음)"}\n`;
    if (!src) { msg.textContent = "지금은 미리보기예요. 📂 내 폴더 연결이나 🔗 GitHub 연결을 먼저 해 주세요."; return; }
    const stamp = `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
    const safe = title.replace(/[\\/:*?"<>|#%]/g, "").replace(/\s+/g, "_").slice(0, 30);
    $("ai-osend").disabled = true; msg.textContent = "보내는 중…";
    try { await src.write(`업무요청함/${stamp}_${safe}.md`, md); cache = null;
      $("ai-order").hidden = true; ["ai-otitle", "ai-obody", "ai-odue"].forEach(id => $(id).value = "");
      toast(src.kind === "github" ? "📮 업무요청함에 넣었어요. Claude Code에서 /work 하면 처리됩니다." : "📮 업무요청함에 넣었어요. Claude Code에 /work 를 입력하세요.");
    } catch (e) { msg.textContent = e.status === 403 || e.status === 401 ? "토큰에 쓰기 권한(Contents: Read and write)이 없어요." : "저장하지 못했어요. 연결을 확인해 주세요."; }
    finally { $("ai-osend").disabled = false; }
  }
  function toast(t) { const n = $("ai-toast"); n.textContent = t; n.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => n.hidden = true, 5000); }
  function useSource(s) { src = s; cache = null; lastAt = 0; err = ""; }

  document.addEventListener("DOMContentLoaded", () => {
    document.title = "심훈철 AI 오피스";
    if (pendingFolder) { const h = pendingFolder, b = $("ai-folder"); b.textContent = `🔄 ${h.name} 다시 연결`;
      b.onclick = async () => { if (await h.requestPermission({ mode: "read" }) === "granted") location.reload(); }; }

    $("ai-folder").onclick = pickFolder;
    async function pickFolder() {
      if (!window.showDirectoryPicker) { alertBox("이 브라우저는 폴더 연결을 지원하지 않아요. 크롬이나 엣지에서 열어 주세요."); return; }
      try { const h = await window.showDirectoryPicker({ id: "ai-office", mode: "readwrite" });
        try { await h.getDirectoryHandle("office"); } catch { alertBox("이 폴더에는 office 폴더가 없어요. AI 오피스 폴더(F:\\Claude\\ai-office)를 골라 주세요."); return; }
        try { await IDB.set("root", h); store.del("ghToken"); location.reload(); return; } catch {}
        useSource(folderSource(h)); }
      catch (e) { if (e.name !== "AbortError") alertBox("폴더를 열지 못했어요. AI 오피스 폴더(office 폴더가 들어 있는 곳)를 골라 주세요."); }
    }
    $("ai-gh").onclick = () => { $("ai-repo").value = store.get("ghRepo") || "shimhuncheol/ai-office-work"; $("ai-token").value = ""; $("ai-modal").hidden = false; $("ai-token").focus(); };
    $("ai-cancel").onclick = () => { $("ai-modal").hidden = true; };
    $("ai-open").onclick = () => { $("ai-board").hidden = false; drawBoard(); };
    $("ai-bclose").onclick = () => { $("ai-board").hidden = true; };
    $("ai-orderbtn").onclick = () => { fillTeams(); $("ai-omsg").textContent = src ? "" : "지금은 미리보기예요. 먼저 📂 내 폴더 연결이나 🔗 GitHub 연결을 해 주세요."; $("ai-order").hidden = false; $("ai-otitle").focus(); };
    $("ai-ocancel").onclick = () => { $("ai-order").hidden = true; };
    $("ai-osend").onclick = submitOrder;
    document.addEventListener("keydown", e => { if (e.key === "Escape") ["ai-board", "ai-order", "ai-modal"].forEach(id => $(id).hidden = true); });
    $("ai-forget").onclick = () => { store.del("ghToken"); location.reload(); };
    $("ai-save").onclick = () => {
      const r = $("ai-repo").value.trim(), t = $("ai-token").value.trim() || store.get("ghToken") || "";
      if (!/^[\w.-]+\/[\w.-]+$/.test(r) || !t) { $("ai-msg").textContent = "저장소(아이디/이름)와 토큰을 모두 넣어 주세요."; return; }
      store.del("ghToken"); store.set("ghRepo", r, true); store.set("ghToken", t, $("ai-remember").checked);
      $("ai-modal").hidden = true; location.reload();
    };
    function alertBox(m) { const n = $("ai-err"); n.textContent = m; n.hidden = false; }
  });
})();
