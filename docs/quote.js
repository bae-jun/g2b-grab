// 견적서 작성기: 품목·수량·단가만 넣으면 견적서(A4)를 만들고, PDF 저장·메일 작성까지 돕는다.
// 모든 내용은 이 기기 브라우저(localStorage)에만 저장된다.
(function () {
  const SKEY = "ledger-supplier-v1";   // 공급자(내 회사) 정보
  const IKEY = "ledger-items-v1";      // 전에 쓴 품목·단가 (자동완성)
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const load = (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch (e) { return d; } };
  const save = (k, v) => localStorage.setItem(k, JSON.stringify(v));
  const won = n => Math.round(n || 0).toLocaleString("ko-KR");
  const num = v => Number(String(v ?? "").replace(/[^\d.-]/g, "")) || 0;
  const YT_URL = "https://www.youtube.com/@알쓸안전";
  const SITE = "https://bae-jun.github.io/g2b-grab/";
  const REPO = "bae-jun/g2b-grab";
  const YT_LINK = "https://www.youtube.com/@" + encodeURIComponent("알쓸안전");
  const BLOG_URL = "https://blog.naver.com/07safety";
  const YT_MSG = "현장에서 바로 쓰는 안전 지식을 영상과 글로 전합니다\n안전보건대장·위험성평가 등 발주자 실무 내용 수록\nQR코드를 찍으면 채널로 바로 연결됩니다";
  const today = () => new Date().toLocaleDateString("sv-SE");

  // 12,345,000 → "일천이백삼십사만오천"
  function hangulWon(n) {
    n = Math.round(n);
    if (!n) return "영";
    const d = ["", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"], u = ["", "십", "백", "천"], big = ["", "만", "억", "조"];
    let out = "", g = 0;
    while (n > 0) {
      const part = n % 10000; n = Math.floor(n / 10000);
      if (part) {
        let s = "", p = part, i = 0;
        while (p > 0) { const x = p % 10; if (x) s = d[x] + u[i] + s; p = Math.floor(p / 10); i++; }
        out = s + big[g] + out;
      }
      g++;
    }
    return out;
  }

  const css = `
  .qm { position: fixed; inset: 0; z-index: 50; background: rgba(0,0,0,.45); display: flex; justify-content: center; align-items: flex-start; overflow-y: auto; }
  .qm[hidden] { display: none; }
  .qbox { background: var(--card); color: var(--ink); width: 100%; max-width: 640px; min-height: 100%; padding: 14px 14px 90px; }
  @media (min-width: 680px) { .qbox { margin: 24px 0; min-height: 0; border-radius: 14px; } }
  .qbox h2 { font-size: 18px; margin: 0 0 4px; display: flex; justify-content: space-between; align-items: center; }
  .qbox h2 button { border: 0; background: none; font-size: 22px; color: var(--sub); cursor: pointer; }
  .qbox h3 { font-size: 14px; margin: 16px 0 6px; color: var(--sub); }
  .qbox label { display: block; font-size: 12px; color: var(--sub); margin-top: 6px; }
  .qbox input, .qbox textarea, .qbox select { width: 100%; padding: 8px 9px; border: 1px solid var(--line); border-radius: 8px;
     background: var(--bg); color: var(--ink); font: inherit; font-size: 15px; }
  .qgrid { display: grid; grid-template-columns: 1fr 1fr; gap: 0 8px; }
  .qsup summary { cursor: pointer; font-size: 14px; color: var(--accent); margin-top: 10px; }
  .qitem { border: 1px solid var(--line); border-radius: 10px; padding: 8px; margin: 6px 0; position: relative; }
  .qitem .row { display: grid; grid-template-columns: 1fr 70px 56px; gap: 6px; }
  .qitem .row2 { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; margin-top: 6px; align-items: center; }
  .qitem .amt { text-align: right; font-weight: 700; }
  .qitem .del { position: absolute; top: -8px; right: -6px; width: 24px; height: 24px; border-radius: 50%; border: 1px solid var(--line);
     background: var(--card); color: var(--sub); cursor: pointer; line-height: 20px; }
  .qadd { width: 100%; padding: 9px; border: 1px dashed var(--accent); border-radius: 10px; background: none; color: var(--accent); font-size: 14px; cursor: pointer; }
  .qtot { margin-top: 12px; padding: 10px 12px; border-radius: 10px; background: var(--bg); font-size: 14px; }
  .qtot div { display: flex; justify-content: space-between; }
  .qtot .sum { font-size: 17px; font-weight: 700; margin-top: 4px; }
  .qact { position: fixed; left: 0; right: 0; bottom: 0; display: flex; gap: 8px; padding: 10px 14px; background: var(--card); border-top: 1px solid var(--line); z-index: 51; max-width: 640px; margin: 0 auto; }
  .qact button { flex: 1; padding: 12px 0; border-radius: 10px; font-size: 15px; font-weight: 700; cursor: pointer; border: 1px solid var(--ok); }
  .qact .pdf { background: var(--card); color: var(--ok); }
  .qact .mail { background: var(--card); color: var(--ok); }
  .qact .send { background: var(--ok); color: #fff; flex: 1.3; }
  .qact button:disabled { opacity: .6; }
  .qstat { margin-top: 12px; padding: 10px 12px; border-radius: 10px; font-size: 14px; line-height: 1.5; }
  .qstat.wait { background: #eff6ff; color: #1e40af; }
  .qstat.ok { background: #ecfdf3; color: #166534; font-weight: 700; }
  .qstat.err { background: #fef2f2; color: #b91c1c; }
  .qsent { font-size: 12px; color: var(--sub); margin-top: 4px; }
  .qbtn { margin-top: 8px; width: 100%; padding: 9px 0; border: 1px solid var(--ok); border-radius: 9px; background: none; color: var(--ok); font-size: 14px; cursor: pointer; }
  #qprint { display: none; }
  .qpv { position: fixed; inset: 0; z-index: 60; background: #6b7280; overflow: auto; }
  .qpv[hidden] { display: none; }
  .qpv .bar { position: sticky; top: 0; z-index: 2; display: flex; gap: 8px; padding: 10px 12px; background: #1f2937; }
  .qpv .bar button { padding: 9px 14px; border-radius: 9px; font-size: 14px; font-weight: 700; cursor: pointer; border: 1px solid #fff; background: none; color: #fff; }
  .qpv .bar .sp { flex: 1; }
  .qpv .bar .go { background: var(--ok); border-color: var(--ok); }
  .qpv .wrap { padding: 14px 0 40px; }
  .qpv .paper { width: 794px; background: #fff; color: #000; padding: 53px; box-shadow: 0 4px 18px rgba(0,0,0,.35); transform-origin: top left;
                font-family: "Malgun Gothic", "Apple SD Gothic Neo", sans-serif; }
  @media print {
    @page { size: A4; margin: 14mm; }
    body > *:not(#qprint) { display: none !important; }
    #qprint { display: block !important; color: #000; background: #fff; font-family: "Malgun Gothic", "Apple SD Gothic Neo", sans-serif; }
  }
  .qs { font-size: 12.5px; color: #000; }
  .qs h1 { text-align: center; font-size: 30px; letter-spacing: 18px; margin: 0 0 16px; }
  .qs table { width: 100%; border-collapse: collapse; }
  .qs td, .qs th { border: 1px solid #333; padding: 5px 6px; }
  .qs th { background: #eef1f5; font-weight: 600; }
  .qs .head { display: grid; grid-template-columns: 1fr 1.25fr; gap: 12px; align-items: start; }
  .qs .to { font-size: 14px; line-height: 1.9; }
  .qs .to b { font-size: 17px; }
  .qs .sup th { width: 17%; white-space: nowrap; }
  .qs .yt { margin-top: 14px; border: 1px solid #333; padding: 12px 16px; break-inside: avoid;
             display: grid; grid-template-columns: 1fr 128px 128px; gap: 10px; align-items: stretch; }
  .qs .yt .txt { display: flex; flex-direction: column; justify-content: center; word-break: keep-all; }
  .qs .yt .t1 { font-size: 19px; font-weight: 700; padding-bottom: 7px; margin-bottom: 7px; border-bottom: 2px solid #333; }
  .qs .yt .t1 small { font-size: 13px; font-weight: 400; color: #444; margin-left: 4px; }
  .qs .yt ul { margin: 0; padding: 0; list-style: none; }
  .qs .yt li { font-size: 14px; line-height: 1.75; padding-left: 12px; position: relative; }
  .qs .yt li::before { content: ""; position: absolute; left: 1px; top: .78em; width: 5px; height: 5px; background: #333; border-radius: 50%; }
  .qs .yt .qr { text-align: center; display: flex; flex-direction: column; align-items: center; justify-content: center;
                border-left: 1px dashed #bbb; padding-left: 10px; }
  .qs .yt .qr img { width: 92px; height: 92px; display: block; margin-bottom: 5px; }
  .qs .yt .tag { display: inline-block; color: #fff; border-radius: 4px; font-size: 10.5px; padding: 0 7px; font-weight: 700; }
  .qs .yt .k { font-weight: 700; font-size: 12px; margin-top: 3px; white-space: nowrap; }
  .qs .yt .u { color: #555; font-size: 10px; white-space: nowrap; letter-spacing: -.2px; }
  .qs .seal { position: relative; }
  .qs .seal img { position: absolute; right: 2px; top: -10px; width: 46px; height: 46px; opacity: .85; }
  .qs .total { margin: 14px 0 10px; border: 2px solid #333; padding: 9px 12px; font-size: 15px; font-weight: 700; display: flex; justify-content: space-between; }
  .qs .items td { text-align: center; }
  .qs .items td.l { text-align: left; }
  .qs .items td.r { text-align: right; }
  .qs .items tfoot td { font-weight: 700; }
  .qs .note { margin-top: 10px; white-space: pre-line; border: 1px solid #333; padding: 8px; min-height: 50px; }
  `;
  document.head.insertAdjacentHTML("beforeend", `<style>${css}</style>`);
  document.body.insertAdjacentHTML("beforeend", `<div class="qm" id="qm" hidden><div class="qbox" id="qbox"></div></div><div id="qprint"></div>
    <div class="qpv" id="qpv" hidden><div class="bar"><button type="button" data-pvclose>← 돌아가기</button><span class="sp"></span>
      <button type="button" data-pvpdf>PDF 저장</button><button type="button" class="go" data-pvsend>📨 바로 발송</button></div>
      <div class="wrap"><div class="paper" id="qpaper"></div></div></div>`);
  const pv = document.getElementById("qpv");
  // 화면 폭에 맞춰 A4 견적서를 줄여서 보여준다
  function fitPreview() {
    const paper = document.getElementById("qpaper"), wrap = paper.parentElement;
    const k = Math.min(1, (window.innerWidth - 16) / 794);
    paper.style.transform = `scale(${k})`;
    paper.style.marginLeft = Math.max(8, (window.innerWidth - 794 * k) / 2) + "px";
    wrap.style.height = (paper.offsetHeight * k + 60) + "px";
  }
  function showPreview() {
    rememberItems();
    document.getElementById("qpaper").innerHTML = sheetHtml();
    if (pv.hidden) pushLayer();
    pv.hidden = false; pv.scrollTop = 0; fitPreview();
    document.querySelectorAll("#qpaper img").forEach(i => i.complete || (i.onload = fitPreview));
  }
  window.addEventListener("resize", () => { if (!pv.hidden) fitPreview(); });
  pv.addEventListener("click", e => {
    if (e.target.closest("[data-pvclose]")) closeLayer(() => { pv.hidden = true; });
    else if (e.target.closest("[data-pvpdf]")) printQuote();
    else if (e.target.closest("[data-pvsend]")) { closeLayer(() => { pv.hidden = true; }); sendQuote(); }
  });

  // 휴대폰 '뒤로가기'를 누르면 페이지를 떠나지 않고 열린 창(미리보기 → 견적서)만 하나씩 닫는다.
  // 창을 열 때마다 방문 기록을 한 칸 쌓고, 버튼으로 닫을 때는 그 칸을 되돌린다.
  let layers = 0, skipPop = 0;
  function pushLayer() { history.pushState({ qlayer: Date.now() }, ""); layers++; }
  function closeLayer(fn, n = 1) {
    fn();
    const k = Math.min(n, layers);
    if (k > 0) { layers -= k; skipPop++; history.go(-k); }
  }
  window.addEventListener("popstate", () => {
    if (skipPop > 0) { skipPop--; return; }
    if (layers === 0) return;
    layers--;
    if (!pv.hidden) pv.hidden = true;
    else if (!qm.hidden) closeNow();
  });

  const qm = document.getElementById("qm"), box = document.getElementById("qbox");
  let cur = null;   // { row, marks, no, q }

  function blankQuote(r) {
    const sup = load(SKEY, {});
    return {
      date: today(), valid: "견적일로부터 30일",
      toOrg: r["발주기관"] || "", toName: r["실무담당"] || "", toMail: "",
      title: `${r["공사명"] || ""} 안전보건대장 작성`,
      vat: "별도",
      items: [{ name: "안전보건대장 작성", spec: "", unit: "식", qty: 1, price: 0, memo: "" }],
      note: sup.note || "",
    };
  }

  function totals(q) {
    const supply = q.items.reduce((a, it) => a + num(it.qty) * num(it.price), 0);
    const vat = q.vat === "포함" ? 0 : Math.round(supply * 0.1);
    return { supply, vat, total: supply + vat };
  }

  function itemHtml(it, i) {
    return `<div class="qitem" data-i="${i}">
      <button type="button" class="del" data-del="${i}" title="삭제">×</button>
      <div class="row">
        <input data-k="name" list="qitems" placeholder="품명 (예: 안전보건대장 작성)" value="${esc(it.name)}">
        <input data-k="qty" inputmode="decimal" placeholder="수량" value="${esc(it.qty)}">
        <input data-k="unit" placeholder="단위" value="${esc(it.unit)}">
      </div>
      <div class="row2">
        <input data-k="price" inputmode="numeric" placeholder="단가 (원)" value="${it.price ? won(it.price) : ""}">
        <div class="amt" data-amt>${won(num(it.qty) * num(it.price))}원</div>
      </div>
      <div class="row2"><input data-k="spec" placeholder="규격·내용 (선택)" value="${esc(it.spec)}"><input data-k="memo" placeholder="비고 (선택)" value="${esc(it.memo)}"></div>
    </div>`;
  }

  function draw() {
    const q = cur.q, sup = load(SKEY, {}), t = totals(q), past = load(IKEY, {});
    const supOk = sup.name && sup.ceo;
    box.innerHTML = `
      <h2>📄 견적서 작성 <button type="button" data-close>×</button></h2>
      <div style="font-size:13px;color:var(--sub)">${esc(cur.row["공사명"])}</div>

      <details class="qsup" ${supOk ? "" : "open"}><summary>내 회사 정보 (공급자) ${supOk ? "· " + esc(sup.name) : "— 처음 한 번만 입력"}</summary>
        <div class="qgrid">
          <div><label>상호</label><input data-s="name" value="${esc(sup.name)}"></div>
          <div><label>대표자</label><input data-s="ceo" value="${esc(sup.ceo)}"></div>
          <div><label>사업자등록번호</label><input data-s="bizno" value="${esc(sup.bizno)}"></div>
          <div><label>전화</label><input data-s="tel" inputmode="tel" value="${esc(sup.tel)}"></div>
          <div><label>업태</label><input data-s="biz" value="${esc(sup.biz)}"></div>
          <div><label>종목</label><input data-s="item" value="${esc(sup.item)}"></div>
        </div>
        <label>주소</label><input data-s="addr" value="${esc(sup.addr)}">
        <label>이메일</label><input data-s="mail" inputmode="email" value="${esc(sup.mail)}">
        <label>도장 이미지 (선택, 견적서 대표자 옆에 찍힘)</label><input type="file" accept="image/*" data-seal>
        ${sup.seal ? `<img src="${sup.seal}" style="width:48px;height:48px;margin-top:6px"> <button type="button" class="qadd" style="width:auto;padding:4px 10px" data-noseal>도장 지우기</button>` : ""}
        <label><input type="checkbox" data-yt ${sup.ytOff ? "" : "checked"} style="width:auto;vertical-align:-2px"> 견적서에 '알쓸안전' 유튜브·블로그 안내(QR) 넣기</label>
        <label>채널 안내 문구</label><textarea data-s="ytMsg" rows="3" placeholder="한 줄에 한 항목씩">${esc(sup.ytMsg ?? YT_MSG)}</textarea>
        <label>바로 발송 키 (처음 한 번만, 이 휴대폰에만 저장)</label><input type="password" data-s="ghKey" autocomplete="off" placeholder="github_pat_..." value="${esc(sup.ghKey)}">
        <label>기본 비고 문구 (견적서마다 자동으로 들어감)</label><textarea data-s="note" rows="2">${esc(sup.note)}</textarea>
      </details>

      <h3>받는 곳</h3>
      <label>기관명</label><input data-q="toOrg" value="${esc(q.toOrg)}">
      <div class="qgrid">
        <div><label>담당자</label><input data-q="toName" value="${esc(q.toName)}"></div>
        <div><label>담당자 이메일</label><input data-q="toMail" inputmode="email" placeholder="통화 때 받은 주소" value="${esc(q.toMail)}"></div>
      </div>
      <label>건명</label><input data-q="title" value="${esc(q.title)}">
      <div class="qgrid">
        <div><label>견적일</label><input type="date" data-q="date" value="${esc(q.date)}"></div>
        <div><label>부가세</label><select data-q="vat"><option ${q.vat === "별도" ? "selected" : ""}>별도</option><option ${q.vat === "포함" ? "selected" : ""}>포함</option></select></div>
      </div>

      <h3>견적 목록</h3>
      <datalist id="qitems">${Object.keys(past).map(k => `<option value="${esc(k)}">`).join("")}</datalist>
      <div id="qitemlist">${q.items.map(itemHtml).join("")}</div>
      <button type="button" class="qadd" data-add>+ 품목 추가</button>

      <div class="qtot" id="qtot"></div>

      <h3>비고</h3>
      <label>유효기간</label><input data-q="valid" value="${esc(q.valid)}">
      <label>비고</label><textarea data-q="note" rows="3">${esc(q.note)}</textarea>

      <h3>✉ 메일 문구 <small style="font-weight:400">(보낼 메일에 그대로 들어가요. 자유롭게 고치세요)</small></h3>
      <label>제목</label><input data-m="subj" value="${esc(mailText().subject)}">
      <label>본문</label><textarea data-m="body" rows="14">${esc(mailText().body)}</textarea>
      <div style="display:flex;gap:6px;margin-top:6px">
        <button type="button" class="qadd" style="flex:1" data-mreset>처음 문구로 되돌리기</button>
        <button type="button" class="qadd" style="flex:1" data-msave>이 문구를 다음 견적에도 쓰기</button>
      </div>
      <div style="font-size:12px;color:var(--sub);margin-top:6px">메일 맨 아래에는 회사 정보와 알쓸안전 유튜브·블로그(QR) 서명이 자동으로 붙어요.</div>
      <div id="qmnote" style="font-size:12px;color:var(--sub);margin-top:4px"></div>

      <div id="qstat"></div>
      ${(cur.marks[cur.no] || {}).sent ? `<div class="qsent">보낸 기록: ${(cur.marks[cur.no].sent || []).map(x => esc(x.d + " → " + x.to)).join(", ")}</div>` : ""}
      <div class="qact"><button type="button" class="pdf" data-preview>👁 미리보기</button><button type="button" class="mail" data-mail>메일 앱</button><button type="button" class="send" data-send>📨 바로 발송</button></div>
    `;
    drawTotal();
  }

  function drawTotal() {
    const q = cur.q, t = totals(q);
    document.getElementById("qtot").innerHTML = `
      <div><span>공급가액</span><span>${won(t.supply)}원</span></div>
      <div><span>부가세 ${q.vat === "포함" ? "(포함)" : "10%"}</span><span>${q.vat === "포함" ? "-" : won(t.vat) + "원"}</span></div>
      <div class="sum"><span>합계</span><span>${won(t.total)}원</span></div>
      <div style="color:var(--sub);font-size:12px;margin-top:2px">일금 ${hangulWon(t.total)}원정</div>`;
  }

  function persist() {
    cur.marks[cur.no] = cur.marks[cur.no] || {};
    cur.marks[cur.no].quote = cur.q;
    cur.save();
  }

  box.addEventListener("input", e => {
    const el = e.target, sup = load(SKEY, {});
    if (el.dataset.m) {
      cur.q.mailEdited = true;
      cur.q[el.dataset.m === "subj" ? "mailSubj" : "mailBody"] = el.value;
      if (el.dataset.m === "subj") cur.q.mailBody = box.querySelector('[data-m="body"]').value;
      else cur.q.mailSubj = box.querySelector('[data-m="subj"]').value;
      persist(); return;
    }
    if (el.dataset.s) { sup[el.dataset.s] = el.value; save(SKEY, sup); syncMail(); return; }
    if (el.dataset.q) { cur.q[el.dataset.q] = el.value; if (el.dataset.q === "vat") drawTotal(); persist(); syncMail(); return; }
    const wrap = el.closest(".qitem");
    if (wrap && el.dataset.k) {
      const it = cur.q.items[+wrap.dataset.i];
      it[el.dataset.k] = (el.dataset.k === "price" || el.dataset.k === "qty") ? num(el.value) : el.value;
      if (el.dataset.k === "price") el.value = el.value ? won(num(el.value)) : "";
      if (el.dataset.k === "name") {           // 전에 쓴 품목이면 단가·단위 채움
        const p = load(IKEY, {})[el.value];
        if (p && !it.price) { it.price = p.price; it.unit = it.unit || p.unit;
          wrap.querySelector('[data-k="price"]').value = won(p.price); wrap.querySelector('[data-k="unit"]').value = it.unit; }
      }
      wrap.querySelector("[data-amt]").textContent = won(num(it.qty) * num(it.price)) + "원";
      drawTotal(); persist(); syncMail();
    }
  });
  box.addEventListener("change", e => {
    if (e.target.dataset.yt !== undefined) { const sup = load(SKEY, {}); sup.ytOff = !e.target.checked; save(SKEY, sup); return; }
    if (e.target.dataset.q === "vat") { cur.q.vat = e.target.value; drawTotal(); persist(); }
    if (e.target.dataset.seal !== undefined && e.target.files[0]) {
      const fr = new FileReader();
      fr.onload = () => {   // 작게 줄여 저장
        const img = new Image();
        img.onload = () => {
          const c = document.createElement("canvas"), s = 160 / Math.max(img.width, img.height);
          c.width = img.width * s; c.height = img.height * s;
          c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
          const sup = load(SKEY, {}); sup.seal = c.toDataURL("image/png"); save(SKEY, sup); draw();
        };
        img.src = fr.result;
      };
      fr.readAsDataURL(e.target.files[0]);
    }
  });
  box.addEventListener("click", e => {
    const t = e.target;
    if (t.closest("[data-close]")) return close();
    if (t.closest("[data-add]")) { cur.q.items.push({ name: "", spec: "", unit: "식", qty: 1, price: 0, memo: "" }); persist(); draw();
      box.querySelector(".qitem:last-child input").focus(); return; }
    if (t.dataset.del !== undefined) { cur.q.items.splice(+t.dataset.del, 1); if (!cur.q.items.length) cur.q.items.push({ name: "", unit: "식", qty: 1, price: 0 }); persist(); draw(); return; }
    if (t.closest("[data-noseal]")) { const sup = load(SKEY, {}); delete sup.seal; save(SKEY, sup); draw(); return; }
    if (t.closest("[data-pdf]")) return printQuote();
    if (t.closest("[data-preview]")) return showPreview();
    if (t.closest("[data-mail]")) return mailQuote();
    if (t.closest("[data-send]")) return sendQuote();
    if (t.closest("[data-mreset]")) {
      cur.q.mailEdited = false; delete cur.q.mailSubj; delete cur.q.mailBody; persist(); syncMail();
      document.getElementById("qmnote").textContent = "기본 문구로 되돌렸어요.";
      return;
    }
    if (t.closest("[data-msave]")) {
      const sup = load(SKEY, {});
      sup.mailSubj = toTemplate(box.querySelector('[data-m="subj"]').value);
      sup.mailBody = toTemplate(box.querySelector('[data-m="body"]').value);
      save(SKEY, sup);
      cur.q.mailEdited = false; delete cur.q.mailSubj; delete cur.q.mailBody; persist(); syncMail();
      document.getElementById("qmnote").textContent = "저장했어요. 다음 견적부터 이 문구로 시작합니다. (담당자·금액 같은 값은 견적마다 자동으로 바뀌어요)";
      return;
    }
  });
  qm.addEventListener("click", e => { if (e.target === qm) close(); });

  function rememberItems() {
    const past = load(IKEY, {});
    cur.q.items.forEach(it => { if (it.name && it.price) past[it.name] = { price: it.price, unit: it.unit }; });
    save(IKEY, past);
  }

  function sheetHtml() {
    const q = cur.q, s = load(SKEY, {}), t = totals(q);
    const rows = q.items.filter(it => it.name || it.price).map((it, i) => `<tr>
      <td>${i + 1}</td><td class="l">${esc(it.name)}</td><td class="l">${esc(it.spec)}</td>
      <td>${esc(it.qty)}</td><td>${esc(it.unit)}</td><td class="r">${won(it.price)}</td>
      <td class="r">${won(num(it.qty) * num(it.price))}</td><td class="l">${esc(it.memo)}</td></tr>`).join("");
    const pad = Math.max(0, 8 - q.items.length);
    return `<div class="qs">
      <h1>견 적 서</h1>
      <div class="head">
        <div class="to">
          <div>견적일 : ${esc(q.date)}</div>
          <div><b>${esc(q.toOrg)}</b> 귀중</div>
          ${q.toName ? `<div>담당 : ${esc(q.toName)}</div>` : ""}
          <div>건명 : ${esc(q.title)}</div>
          <div style="margin-top:6px">아래와 같이 견적합니다.</div>
        </div>
        <table class="sup">
          <tr><th>등록번호</th><td colspan="3">${esc(s.bizno)}</td></tr>
          <tr><th>상호</th><td>${esc(s.name)}</td><th>대표자</th><td class="seal">${esc(s.ceo)} (인)${s.seal ? `<img src="${s.seal}">` : ""}</td></tr>
          <tr><th>주소</th><td colspan="3">${esc(s.addr)}</td></tr>
          <tr><th>업태</th><td>${esc(s.biz)}</td><th>종목</th><td>${esc(s.item)}</td></tr>
          <tr><th>전화</th><td>${esc(s.tel)}</td><th>메일</th><td style="font-size:11px">${esc(s.mail)}</td></tr>
        </table>
      </div>
      <div class="total"><span>합계금액 (부가세 포함)</span><span>일금 ${hangulWon(t.total)}원정 (₩${won(t.total)})</span></div>
      <table class="items">
        <thead><tr><th style="width:6%">번호</th><th>품명</th><th style="width:17%">규격·내용</th><th style="width:7%">수량</th><th style="width:7%">단위</th><th style="width:13%">단가</th><th style="width:14%">금액</th><th style="width:11%">비고</th></tr></thead>
        <tbody>${rows}${"<tr><td>&nbsp;</td><td></td><td></td><td></td><td></td><td></td><td></td><td></td></tr>".repeat(pad)}</tbody>
        <tfoot>
          <tr><td colspan="6">공급가액</td><td class="r">${won(t.supply)}</td><td></td></tr>
          <tr><td colspan="6">부가세</td><td class="r">${q.vat === "포함" ? "포함" : won(t.vat)}</td><td></td></tr>
          <tr><td colspan="6">합계</td><td class="r">${won(t.total)}</td><td></td></tr>
        </tfoot>
      </table>
      <div class="note">유효기간 : ${esc(q.valid)}${q.note ? "\n" + esc(q.note) : ""}</div>
      ${s.ytOff ? "" : `<div class="yt">
        <div class="txt"><div class="t1">알쓸안전<small>알아두면 쓸모있는 안전지식</small></div>
          <ul>${String(s.ytMsg ?? YT_MSG).split("\n").filter(x => x.trim()).map(x => `<li>${esc(x)}</li>`).join("")}</ul></div>
        <div class="qr"><img src="yt-qr.svg" alt="유튜브 QR">
          <span class="tag" style="background:#e00">YouTube</span><div class="k">짧은 영상으로 보기</div>
          <div class="u">youtube.com/@알쓸안전</div></div>
        <div class="qr"><img src="blog-qr.svg" alt="블로그 QR">
          <span class="tag" style="background:#03c75a">blog</span><div class="k">법령·실무 해설 읽기</div>
          <div class="u">blog.naver.com/07safety</div></div>
      </div>`}
    </div>`;
  }

  function printQuote() {
    rememberItems();
    document.getElementById("qprint").innerHTML = sheetHtml();
    const old = document.title;
    document.title = `견적서_${(cur.q.toOrg || "").replace(/\s+/g, "")}_${cur.q.date}`;   // PDF 파일 이름
    const imgs = [...document.querySelectorAll("#qprint img")].filter(i => !i.complete);
    Promise.all(imgs.map(i => new Promise(r => { i.onload = i.onerror = r; })))
      .then(() => setTimeout(() => { window.print(); document.title = old; }, 50));
  }

  // 메일 문구 양식. {담당자} 같은 칸은 보낼 때 실제 값으로 바뀐다.
  const TPL_SUBJ = "[견적서] {건명}";
  const TPL_BODY = [
    "{담당자}님, 안녕하세요. {상호} {대표자}입니다.",
    "",
    "「{건명}」 견적서를 보내드립니다.",
    "",
    "{견적내역}",
    "공급가액 {공급가액}원 / 부가세 {부가세}",
    "합계 {합계}원 (부가세 포함)",
    "",
    "견적서 원본은 첨부 파일을 확인해 주세요.",
    "궁금하신 점은 편하게 연락 주십시오.",
    "",
    "감사합니다.",
  ].join("\n");
  const TPL_KEYS = "담당자·기관·건명·상호·대표자·견적내역·공급가액·부가세·합계·전화·메일·채널안내";

  function personName(v) {      // "경상남도창녕교육지원청 김찬욱" → "김찬욱"
    const w = String(v || "").trim().split(/\s+/).filter(Boolean);
    const last = w.length ? w[w.length - 1].replace(/님$/, "") : "";
    // 부서 이름(건축과·계약팀 등)이면 사람 이름이 아니므로 비워서 "담당자님"으로
    if (!/^[가-힣]{2,4}$/.test(last) || /(과|팀|실|청|부|처|소|국|단|원|센터|사업소|지원청)$/.test(last)) return "";
    return last;
  }
  function vals() {
    const q = cur.q, s = load(SKEY, {}), t = totals(q);
    return {
      "담당자": personName(q.toName) || "담당자",
      "기관": q.toOrg || "", "건명": q.title || "", "상호": s.name || "", "대표자": s.ceo || "",
      "견적내역": q.items.filter(it => it.name).map(it => `- ${it.name} ${it.qty}${it.unit || ""} × ${won(it.price)}원 = ${won(num(it.qty) * num(it.price))}원`).join("\n"),
      "공급가액": won(t.supply), "부가세": q.vat === "포함" ? "포함" : won(t.vat) + "원", "합계": won(t.total),
      "전화": s.tel || "", "메일": s.mail || "",
      "채널안내": "",   // 예전 양식 호환용. 채널 안내는 메일 아래 서명으로 자동으로 붙는다
    };
  }
  function fill(tpl) {
    const v = vals();
    return tpl.replace(/\{([^{}]+)\}/g, (m, k) => (k in v ? v[k] : m))
              .replace(/ \/ (?= \/|$)/gm, "").replace(/\n{3,}/g, "\n\n").trim();
  }
  function tplSubj() { return load(SKEY, {}).mailSubj || TPL_SUBJ; }
  function tplBody() { return load(SKEY, {}).mailBody || TPL_BODY; }
  // 이번 견적에서 고친 문구가 있으면 그것, 없으면 양식으로 만든 문구
  function mailText() {
    const q = cur.q;
    return q.mailEdited ? { subject: q.mailSubj || fill(tplSubj()), body: q.mailBody || fill(tplBody()) }
                        : { subject: fill(tplSubj()), body: fill(tplBody()) };
  }
  // 고친 문구를 다음 견적에도 쓰도록 실제 값 → {칸} 으로 되돌려 저장
  function toTemplate(text) {
    const v = vals();
    const pairs = Object.entries(v).filter(([k, x]) => x && String(x).trim().length >= 2)
      .sort((a, b) => String(b[1]).length - String(a[1]).length);
    let out = text;
    const reEsc = t => t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    // 숫자 일부만 바뀌지 않게 (예: 330,000 안의 30,000) 앞뒤가 숫자·쉼표가 아닐 때만 바꿈
    for (const [k, x] of pairs) out = out.replace(new RegExp(`(?<![\\d,])${reEsc(String(x).trim())}(?![\\d,])`, "g"), `{${k}}`);
    return out;
  }
  function syncMail() {      // 양식 모드일 때 금액·품목이 바뀌면 메일 미리보기도 바꿈
    if (cur.q.mailEdited) return;
    const m = mailText(), sj = box.querySelector('[data-m="subj"]'), bd = box.querySelector('[data-m="body"]');
    if (sj && document.activeElement !== sj) sj.value = m.subject;
    if (bd && document.activeElement !== bd) bd.value = m.body;
  }

  function mailQuote() {
    rememberItems();
    const m = mailText();
    location.href = `mailto:${encodeURIComponent(cur.q.toMail || "")}?subject=${encodeURIComponent(m.subject)}&body=${encodeURIComponent(m.body)}`;
  }

  // ---- 바로 발송: GitHub(send_quote.yml)가 PDF를 만들어 메일로 보낸다 ----
  function stat(cls, html) { const el = document.getElementById("qstat"); if (el) el.innerHTML = `<div class="qstat ${cls}">${html}</div>`; }

  async function gz64(text) {
    const cs = new Blob([text]).stream().pipeThrough(new CompressionStream("gzip"));
    const buf = new Uint8Array(await new Response(cs).arrayBuffer());
    let bin = ""; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    return btoa(bin);
  }

  function pdfDoc() {
    return `<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><base href="${SITE}">
      <style>${css}</style>
      <style>@page { size: A4; margin: 14mm; } body { margin: 0; }
        #qprint { display: block !important; font-family: "NanumGothic", "Nanum Gothic", "Malgun Gothic", sans-serif !important; }</style>
      </head><body><div id="qprint">${sheetHtml()}</div></body></html>`;
  }

  async function sendQuote() {
    rememberItems();
    const q = cur.q, s = load(SKEY, {}), t = totals(q);
    const to = String(q.toMail || "").trim();
    if (!/^[^@\s,;]+@[^@\s,;]+\.[A-Za-z]{2,}([,; ]+[^@\s,;]+@[^@\s,;]+\.[A-Za-z]{2,})*$/.test(to))
      return stat("err", "‘담당자 이메일’ 칸에 받는 사람 주소를 넣어 주세요.");
    if (!s.ghKey) { box.querySelector(".qsup").open = true;
      return stat("err", "‘내 회사 정보’의 <b>바로 발송 키</b>를 먼저 넣어 주세요. (처음 한 번만)"); }
    if (!s.name) return stat("err", "‘내 회사 정보’의 상호를 넣어 주세요.");
    if (!t.total) return stat("err", "견적 금액이 0원입니다. 단가를 확인해 주세요.");
    if (!confirm(`아래 내용으로 바로 보낼까요?\n\n받는 사람: ${to}\n건명: ${q.title}\n합계: ${won(t.total)}원 (부가세 포함)`)) return;

    const btn = box.querySelector("[data-send]"); btn.disabled = true;
    const rid = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    const m = mailText();
    const filename = `견적서_${(q.toOrg || "").replace(/\s+/g, "")}_${q.date}.pdf`;
    try {
      stat("wait", "견적서를 보내는 중… (보통 1~2분 걸려요. 이 창을 닫아도 발송은 계속됩니다)");
      const payload = await gz64(JSON.stringify({ to, subject: m.subject, body: m.body, html: pdfDoc(), filename,
        from_name: s.name || "", reply_to: s.mail || "",
        sig: { name: s.name || "", ceo: s.ceo || "", tel: s.tel || "", mail: s.mail || "", addr: s.addr || "",
               channel: !s.ytOff, lines: String(s.ytMsg ?? YT_MSG).split("\n").filter(x => x.trim() && !/QR/.test(x)) } }));
      if (payload.length > 60000) throw new Error("견적서가 너무 큽니다. 도장 이미지를 작은 파일로 바꿔 주세요.");
      const H = { Authorization: `Bearer ${s.ghKey}`, Accept: "application/vnd.github+json" };
      const r = await fetch(`https://api.github.com/repos/${REPO}/actions/workflows/send_quote.yml/dispatches`, {
        method: "POST", headers: H, body: JSON.stringify({ ref: "main", inputs: { payload, rid } }) });
      if (r.status === 401 || r.status === 403 || r.status === 404) throw new Error("바로 발송 키가 맞지 않거나 만료됐어요. 키를 다시 확인해 주세요.");
      if (!r.ok) throw new Error(`발송 요청 실패 (${r.status})`);

      const until = Date.now() + 5 * 60e3;
      let run = null;
      while (Date.now() < until) {
        await new Promise(res => setTimeout(res, 6000));
        const lr = await fetch(`https://api.github.com/repos/${REPO}/actions/workflows/send_quote.yml/runs?per_page=10`, { headers: H, cache: "no-store" });
        if (!lr.ok) continue;
        run = ((await lr.json()).workflow_runs || []).find(x => (x.display_title || "").includes(rid));
        if (run && run.status === "completed") break;
      }
      if (!run || run.status !== "completed") throw new Error("발송 확인이 늦어지고 있어요. 잠시 뒤 내 메일함 ‘보낸 기록(숨은참조)’을 확인해 주세요.");
      if (run.conclusion !== "success") throw new Error("발송에 실패했어요. 받는 주소를 확인하고 다시 시도해 주세요.");

      const mk = cur.marks[cur.no] = cur.marks[cur.no] || {};
      (mk.sent = mk.sent || []).push({ to, d: new Date().toLocaleString("sv-SE").slice(0, 16) });
      mk.quote = cur.q; cur.save();
      stat("ok", `✅ ${esc(to)} 로 견적서를 보냈어요. 내 메일함에도 같은 메일이 숨은참조로 들어갑니다.`);
    } catch (e) {
      stat("err", esc(e.message || e));
    } finally { btn.disabled = false; }
  }

  function closeNow() { qm.hidden = true; document.body.style.overflow = ""; if (cur && cur.onClose) cur.onClose(); }
  function close() { const n = pv.hidden ? 1 : 2; closeLayer(() => { pv.hidden = true; closeNow(); }, n); }

  // index.html에서 부른다: openQuote(행, 표시저장소, 저장함수, 닫힐 때 콜백)
  window.openQuote = function (row, marks, saveFn, onClose) {
    const no = row["공고번호"], m = marks[no] || {};
    cur = { row, marks, no, save: saveFn, onClose, q: m.quote || blankQuote(row) };
    draw();
    if (qm.hidden) pushLayer();
    qm.hidden = false; document.body.style.overflow = "hidden"; qm.scrollTop = 0;
  };
  window.hasQuote = (marks, no) => !!((marks[no] || {}).quote);
})();
