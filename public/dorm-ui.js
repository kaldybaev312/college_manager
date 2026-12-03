// Общие части интерфейса общежития (админ /dorm и кабинет мастера /dorm/check):
// карточка проживающего, месяц, отпуска, ремонт, гости, порядок в комнатах.
(function () {
  const css = `
.du-modal{position:fixed;inset:0;background:rgba(15,23,42,.5);display:flex;align-items:flex-start;justify-content:center;padding:5vh 12px;z-index:60;overflow:auto}
.du-box{background:var(--surface);color:var(--text);border-radius:18px;padding:18px;width:100%;max-width:520px}
.du-box h3{margin:0 0 4px;font-size:18px}
.du-sub{color:var(--text-2);font-size:13px;margin-bottom:10px}
.du-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.du-grid label,.du-f{display:block;font-size:12px;color:var(--text-2)}
.du-in{width:100%;border:1px solid var(--line);background:var(--surface);color:var(--text);border-radius:10px;padding:8px 10px;font:inherit;font-size:14px;margin-top:3px;min-width:0}
.du-btn{border:1px solid var(--accent);background:var(--accent);color:#fff;border-radius:10px;padding:8px 12px;font:inherit;font-weight:600;cursor:pointer;font-size:14px}
.du-btn.ghost{background:var(--surface);color:var(--accent);border-color:var(--line)}
.du-btn.danger{background:var(--surface);color:var(--bad);border-color:var(--line)}
.du-btn.sm{padding:4px 9px;font-size:12px}
.du-row{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
.du-end{justify-content:flex-end}
.du-stats{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}
.du-stat{background:var(--surface-2);border:1px solid var(--line);border-radius:10px;padding:5px 9px;font-size:13px}
.du-list{margin:6px 0}
.du-li{display:flex;justify-content:space-between;gap:8px;align-items:center;padding:8px 0;border-bottom:1px solid var(--line);font-size:14px}
.du-li small{color:var(--muted)}
.du-muted{color:var(--muted);font-size:13px}
.du-tbl-wrap{overflow:auto;border:1px solid var(--line);border-radius:12px;max-height:70vh}
.du-tbl{border-collapse:separate;border-spacing:0;font-size:12px;width:max-content;min-width:100%}
.du-tbl th,.du-tbl td{border-bottom:1px solid var(--line);padding:4px 3px;text-align:center;white-space:nowrap;background:var(--surface)}
.du-tbl th{position:sticky;top:0;z-index:2;color:var(--text-2);font-weight:700;background:var(--surface-2)}
.du-tbl .nm{position:sticky;left:0;z-index:1;text-align:left;padding:4px 8px;max-width:190px;overflow:hidden;text-overflow:ellipsis;border-right:1px solid var(--line)}
.du-tbl th.nm{z-index:3}
.du-tbl td.d{width:22px;font-size:13px;cursor:default}
.du-tbl td.plan{opacity:.5}
.du-tbl td.we{background:var(--surface-2)}
.du-tbl td.bad{color:var(--bad);font-weight:800}
.du-score button{width:38px;height:38px;border:1px solid var(--line);background:var(--surface);color:var(--text);border-radius:10px;font:700 15px inherit;cursor:pointer}
.du-score button.on{background:var(--accent);border-color:var(--accent);color:#fff}
.du-pill{display:inline-block;border-radius:999px;padding:2px 8px;font-size:12px;font-weight:700}
.du-pill.ok{background:var(--good-bg);color:var(--good)}.du-pill.bad{background:var(--bad-bg);color:var(--bad)}
.du-toast{position:fixed;bottom:84px;left:50%;transform:translateX(-50%);background:#0f172a;color:#fff;padding:10px 16px;border-radius:12px;font-weight:600;z-index:99;max-width:90vw}
.du-toast.err{background:var(--bad)}
@media (max-width:520px){.du-grid{grid-template-columns:1fr}}`;
  const st = document.createElement("style");
  st.textContent = css;
  document.head.appendChild(st);

  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
  const ddmm = (dk) => (dk ? `${dk.slice(8, 10)}.${dk.slice(5, 7)}` : "");
  const hm = (iso) => (iso ? new Date(iso).toLocaleTimeString("ru-RU", { hour: "2-digit", minute: "2-digit", timeZone: "Asia/Bishkek" }) : "");
  const today = () => new Date(Date.now() + 6 * 3600e3).toISOString().slice(0, 10);
  const ICON = { here: "✅", absent: "❌", leave: "🏠", sick: "🤒" };
  const LABEL = { here: "на месте", absent: "нет", leave: "отпущен", sick: "болеет" };

  function toast(t, err) {
    const e = document.createElement("div");
    e.className = "du-toast" + (err ? " err" : "");
    e.textContent = t;
    document.body.appendChild(e);
    setTimeout(() => e.remove(), 3000);
  }
  async function api(url, opt = {}) {
    const r = await fetch(url, { ...opt, headers: { "Content-Type": "application/json" }, body: opt.body ? JSON.stringify(opt.body) : undefined });
    const d = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(d.error || "Ошибка");
    return d;
  }
  function modal(html) {
    const m = document.createElement("div");
    m.className = "du-modal";
    m.innerHTML = `<div class="du-box">${html}</div>`;
    m.onclick = (e) => { if (e.target === m) m.remove(); };
    document.body.appendChild(m);
    m.querySelectorAll("[data-close]").forEach((b) => (b.onclick = () => m.remove()));
    return m;
  }

  let residents = []; // [{id,fio,group,room}]
  let rooms = []; // [{id,number}]
  let onChange = () => {};
  const residentOptions = (sel) => `<option value="">— выберите —</option>` + residents.map((r) => `<option value="${r.id}" ${r.id === sel ? "selected" : ""}>${esc(r.room)} · ${esc(r.fio)} (${esc(r.group)})</option>`).join("");
  const roomOptions = () => `<option value="">— комната —</option>` + rooms.map((r) => `<option value="${r.id}">${esc(r.number)}</option>`).join("");

  /* ---------- карточка проживающего ---------- */
  async function openCard(id) {
    let d;
    try { d = await api(`/api/dorm/resident/${id}`); } catch (e) { return toast(e.message, true); }
    const t = d.month || {};
    const m = modal(`<h3>${esc(d.fio)}</h3>
      <div class="du-sub">${esc(d.group)} · комната ${esc(d.room || "—")}${d.floor ? `, ${d.floor} этаж` : ""}</div>
      <div class="du-stats"><span class="du-stat">Этот месяц:</span><span class="du-stat">✅ ${t.here || 0}</span><span class="du-stat">❌ ${t.absent || 0}</span><span class="du-stat">🏠 ${t.leave || 0}</span><span class="du-stat">🤒 ${t.sick || 0}</span></div>
      <div class="du-grid">
        <label>Телефон студента<input class="du-in" data-k="phone" value="${esc(d.phone)}" inputmode="tel" placeholder="+996 …"></label>
        <label>Телефон родителя<input class="du-in" data-k="parentPhone" value="${esc(d.parentPhone)}" inputmode="tel" placeholder="+996 …"></label>
        <label>Откуда приехал<input class="du-in" data-k="hometown" value="${esc(d.hometown)}" placeholder="село, район"></label>
        <label>Дата заселения<input class="du-in" type="date" data-k="since" value="${esc(d.since)}"></label>
      </div>
      <label class="du-f" style="margin-top:8px">Заметка<input class="du-in" data-k="note" value="${esc(d.note)}"></label>
      <div class="du-row" style="margin-top:8px">${d.phone ? `<a class="du-btn ghost sm" href="tel:${esc(d.phone)}">📞 Студенту</a>` : ""}${d.parentPhone ? `<a class="du-btn ghost sm" href="tel:${esc(d.parentPhone)}">📞 Родителю</a>` : ""}
        ${d.parentLink ? `<button class="du-btn ghost sm" data-plink>🔗 Ссылка для родителей</button>` : `<span class="du-muted">Нет ИНН — ссылку для родителей сделать нельзя</span>`}</div>
      <div style="margin-top:14px"><b>Отпуск домой</b>
        <div class="du-list">${d.leaves.map((l) => `<div class="du-li"><span>${ddmm(l.from)}–${ddmm(l.to)} ${esc(l.reason)} <small>${esc(l.by || "")}</small></span><button class="du-btn danger sm" data-dl="${l.id}">✕</button></div>`).join("") || `<div class="du-muted">нет</div>`}</div>
        <div class="du-row"><input class="du-in" type="date" data-lf style="flex:1 1 140px"><input class="du-in" type="date" data-lt style="flex:1 1 140px"><input class="du-in" data-lr placeholder="причина" style="flex:2 1 140px"><button class="du-btn sm" data-la>Отпустить</button></div></div>
      <div class="du-row du-end" style="margin-top:14px"><button class="du-btn ghost" data-close>Закрыть</button><button class="du-btn" data-save>Сохранить</button></div>`);
    const q = (s) => m.querySelector(s);
    q("[data-lf]").value = today();
    q("[data-lt]").value = today();
    q("[data-save]").onclick = async () => {
      const body = {};
      m.querySelectorAll("[data-k]").forEach((i) => (body[i.dataset.k] = i.value));
      try { await api(`/api/dorm/resident/${id}`, { method: "PUT", body }); toast("Сохранено"); m.remove(); } catch (e) { toast(e.message, true); }
    };
    if (q("[data-plink]")) q("[data-plink]").onclick = () => navigator.clipboard.writeText(d.parentLink).then(() => toast("Ссылка скопирована — отправьте родителям"));
    q("[data-la]").onclick = async () => {
      try { await api("/api/dorm/leaves", { method: "POST", body: { student: id, from: q("[data-lf]").value, to: q("[data-lt]").value, reason: q("[data-lr]").value } }); toast("Отпуск добавлен"); m.remove(); openCard(id); onChange(); } catch (e) { toast(e.message, true); }
    };
    m.querySelectorAll("[data-dl]").forEach((b) => (b.onclick = async () => { await api(`/api/dorm/leaves/${b.dataset.dl}`, { method: "DELETE" }); m.remove(); openCard(id); onChange(); }));
  }

  /* ---------- месяц ---------- */
  async function renderMonth(el, { groups } = {}) {
    if (!el.dataset.ready) {
      el.dataset.ready = 1;
      el.innerHTML = `<div class="du-row" style="margin-bottom:10px"><input type="month" class="du-in" data-m style="width:auto">
        ${groups ? `<select class="du-in" data-g style="width:auto"><option value="">Все группы</option>${groups.map((g) => `<option value="${g.id}">${esc(g.name)}</option>`).join("")}</select>` : ""}
        <button class="du-btn ghost" data-x>📥 Excel</button><span class="du-muted">Нажмите на имя — карточка студента. Бледный 🏠 — отпуск по заявлению без отметки.</span></div><div data-body></div>`;
      el.querySelector("[data-m]").value = today().slice(0, 7);
      el.querySelector("[data-m]").onchange = () => renderMonth(el, { groups });
      if (groups) el.querySelector("[data-g]").onchange = () => renderMonth(el, { groups });
      el.querySelector("[data-x]").onclick = () => {
        const g = el.querySelector("[data-g]")?.value;
        window.open(`/api/dorm/month.xlsx?month=${el.querySelector("[data-m]").value}${g ? `&group=${g}` : ""}`, "_blank");
      };
    }
    const g = el.querySelector("[data-g]")?.value;
    const body = el.querySelector("[data-body]");
    body.innerHTML = `<div class="du-muted">Загрузка…</div>`;
    const d = await api(`/api/dorm/month?month=${el.querySelector("[data-m]").value}${g ? `&group=${g}` : ""}`);
    if (!d.rows.length) { body.innerHTML = `<div class="du-muted">Нет проживающих.</div>`; return; }
    const we = d.days.map((k) => { const w = new Date(k + "T00:00:00Z").getUTCDay(); return w === 0 || w === 6; });
    body.innerHTML = `<div class="du-tbl-wrap"><table class="du-tbl"><thead><tr><th class="nm">Студент</th><th>Комн.</th>${d.days.map((k, i) => `<th class="${we[i] ? "we" : ""}">${Number(k.slice(8))}</th>`).join("")}<th>✅</th><th>❌</th><th>🏠</th><th>🤒</th></tr></thead>
      <tbody>${d.rows.map((r) => `<tr><td class="nm"><a href="#" data-card="${r.id}" style="color:inherit">${esc(r.fio)}</a><br><small class="du-muted">${esc(r.group)}</small></td><td>${esc(r.room)}</td>
        ${r.cells.map((c, i) => `<td class="d ${we[i] ? "we" : ""} ${c?.plan ? "plan" : ""}" title="${c?.s ? esc(LABEL[c.s] + (c.n ? ": " + c.n : "")) : c ? "не отмечен" : ""}">${c ? (c.s ? ICON[c.s] : "·") : ""}</td>`).join("")}
        <td>${r.tot.here}</td><td class="${r.tot.absent ? "bad" : ""}">${r.tot.absent}</td><td>${r.tot.leave}</td><td>${r.tot.sick}</td></tr>`).join("")}</tbody></table></div>`;
    body.querySelectorAll("[data-card]").forEach((a) => (a.onclick = (e) => { e.preventDefault(); openCard(a.dataset.card); }));
  }

  /* ---------- отпуска ---------- */
  async function renderLeaves(el) {
    const list = await api("/api/dorm/leaves");
    const t = today();
    el.innerHTML = `<div class="du-row" style="margin-bottom:10px"><select class="du-in" data-s style="flex:2 1 220px">${residentOptions()}</select>
        <input type="date" class="du-in" data-f style="width:auto"><input type="date" class="du-in" data-t style="width:auto"><input class="du-in" data-r placeholder="причина (домой, свадьба…)" style="flex:1 1 140px"><button class="du-btn" data-add>Добавить</button></div>
      <div class="du-muted" style="margin-bottom:6px">На дни отпуска студент в проверке будет сразу отмечен 🏠 — мастеру не нужно отмечать его каждый вечер.</div>
      <div class="du-list">${list.map((l) => `<div class="du-li"><span><b>${esc(l.fio)}</b> <small>${esc(l.group)}</small><br>${ddmm(l.from)} – ${ddmm(l.to)} ${l.from <= t && l.to >= t ? `<span class="du-pill ok">сейчас</span>` : l.to < t ? `<span class="du-muted">закончился</span>` : ""} ${esc(l.reason)} <small>· ${esc(l.by || "")}</small></span>
        <button class="du-btn danger sm" data-del="${l.id}">✕</button></div>`).join("") || `<div class="du-muted">Отпусков нет.</div>`}</div>`;
    el.querySelector("[data-f]").value = t;
    el.querySelector("[data-t]").value = t;
    el.querySelector("[data-add]").onclick = async () => {
      try { await api("/api/dorm/leaves", { method: "POST", body: { student: el.querySelector("[data-s]").value, from: el.querySelector("[data-f]").value, to: el.querySelector("[data-t]").value, reason: el.querySelector("[data-r]").value } }); toast("Добавлено"); renderLeaves(el); onChange(); } catch (e) { toast(e.message, true); }
    };
    el.querySelectorAll("[data-del]").forEach((b) => (b.onclick = async () => { if (!confirm("Удалить отпуск?")) return; await api(`/api/dorm/leaves/${b.dataset.del}`, { method: "DELETE" }); renderLeaves(el); onChange(); }));
  }

  /* ---------- ремонт ---------- */
  async function renderRepairs(el, { isAdmin }) {
    const all = el.dataset.all === "1";
    const list = await api(`/api/dorm/repairs${all ? "?status=all" : ""}`);
    el.innerHTML = `<div class="du-row" style="margin-bottom:10px"><select class="du-in" data-r style="width:auto">${roomOptions()}</select><input class="du-in" data-t placeholder="Что сломано: кран, розетка, окно…" style="flex:1 1 220px"><button class="du-btn" data-add>Отправить заявку</button></div>
      <div class="du-row" style="margin-bottom:6px"><label class="du-muted"><input type="checkbox" data-all ${all ? "checked" : ""}> показать выполненные</label></div>
      <div class="du-list">${list.map((x) => `<div class="du-li"><span>${x.status === "done" ? "✅" : "🔧"} <b>комн. ${esc(x.room)}</b> — ${esc(x.text)}<br><small>${new Date(x.at).toLocaleDateString("ru-RU")} · ${esc(x.by)}${x.doneAt ? ` · исправлено ${new Date(x.doneAt).toLocaleDateString("ru-RU")}` : ""}</small></span>
        ${isAdmin ? `<button class="du-btn ${x.status === "done" ? "ghost" : ""} sm" data-st="${x.id}" data-to="${x.status === "done" ? "open" : "done"}">${x.status === "done" ? "Вернуть" : "Исправлено"}</button>` : ""}</div>`).join("") || `<div class="du-muted">Открытых заявок нет.</div>`}</div>`;
    el.querySelector("[data-all]").onchange = (e) => { el.dataset.all = e.target.checked ? "1" : ""; renderRepairs(el, { isAdmin }); };
    el.querySelector("[data-add]").onclick = async () => {
      try { await api("/api/dorm/repairs", { method: "POST", body: { room: el.querySelector("[data-r]").value, text: el.querySelector("[data-t]").value } }); toast("Заявка отправлена"); renderRepairs(el, { isAdmin }); onChange(); } catch (e) { toast(e.message, true); }
    };
    el.querySelectorAll("[data-st]").forEach((b) => (b.onclick = async () => { await api(`/api/dorm/repairs/${b.dataset.st}`, { method: "PUT", body: { status: b.dataset.to } }); renderRepairs(el, { isAdmin }); onChange(); }));
  }

  /* ---------- гости ---------- */
  async function renderGuests(el) {
    const date = el.dataset.date || today();
    const list = await api(`/api/dorm/guests?date=${date}`);
    el.innerHTML = `<div class="du-row" style="margin-bottom:10px"><input class="du-in" data-g placeholder="Кто пришёл (ФИО, кем приходится)" style="flex:2 1 200px"><select class="du-in" data-s style="flex:2 1 200px">${residentOptions()}</select>
        <input class="du-in" data-p placeholder="цель визита" style="flex:1 1 140px"><button class="du-btn" data-add>Записать</button></div>
      <div class="du-row" style="margin-bottom:6px"><input type="date" class="du-in" data-d value="${date}" style="width:auto"></div>
      <div class="du-list">${list.map((x) => `<div class="du-li"><span><b>${esc(x.guest)}</b> → ${esc(x.toFio || "—")}${x.purpose ? ` · ${esc(x.purpose)}` : ""}<br><small>пришёл ${hm(x.came)}${x.left ? ` · ушёл ${hm(x.left)}` : ""} · записал ${esc(x.by)}</small></span>
        ${x.left ? `<span class="du-pill ok">ушёл</span>` : `<button class="du-btn ghost sm" data-left="${x.id}">Ушёл</button>`}</div>`).join("") || `<div class="du-muted">За этот день гостей нет.</div>`}</div>`;
    el.querySelector("[data-d]").onchange = (e) => { el.dataset.date = e.target.value; renderGuests(el); };
    el.querySelector("[data-add]").onclick = async () => {
      try { await api("/api/dorm/guests", { method: "POST", body: { guest: el.querySelector("[data-g]").value, student: el.querySelector("[data-s]").value || undefined, purpose: el.querySelector("[data-p]").value } }); toast("Записано"); renderGuests(el); } catch (e) { toast(e.message, true); }
    };
    el.querySelectorAll("[data-left]").forEach((b) => (b.onclick = async () => { await api(`/api/dorm/guests/${b.dataset.left}/left`, { method: "PUT" }); renderGuests(el); }));
  }

  /* ---------- порядок в комнатах ---------- */
  async function renderOrder(el, { duty } = {}) {
    const month = el.dataset.month || today().slice(0, 7);
    const d = await api(`/api/dorm/inspections?month=${month}`);
    let score = 0;
    el.innerHTML = `${duty && Object.keys(duty).length ? `<div class="du-stats">${Object.entries(duty).map(([f, n]) => `<span class="du-stat">🧹 ${f} этаж сегодня дежурит: <b>${esc(n)}</b></span>`).join("")}</div>` : ""}
      <div class="du-row" style="margin:10px 0"><select class="du-in" data-r style="width:auto">${d.rooms.map((r) => `<option value="${r.id}">${esc(r.number)}</option>`).join("")}</select>
        <span class="du-score">${[1, 2, 3, 4, 5].map((n) => `<button data-sc="${n}">${n}</button>`).join(" ")}</span>
        <input class="du-in" data-n placeholder="замечание" style="flex:1 1 160px"><button class="du-btn" data-add>Поставить оценку</button></div>
      ${d.top.length ? `<div style="margin:6px 0"><b>🏆 Лучшие комнаты месяца:</b> ${d.top.map((r, i) => `${["🥇", "🥈", "🥉", "4.", "5."][i]} ${esc(r.number)} (${r.avg})`).join(" · ")}</div>` : ""}
      <div class="du-row" style="margin-bottom:6px"><input type="month" class="du-in" data-m value="${month}" style="width:auto"></div>
      <div class="du-list">${d.rooms.map((r) => `<div class="du-li"><span><b>${esc(r.number)}</b> ${r.last ? `<small>посл. ${ddmm(r.last.date)}: ${r.last.score}${r.last.note ? " — " + esc(r.last.note) : ""}</small>` : `<small>проверок нет</small>`}</span>
        <span>${r.avg != null ? `<span class="du-pill ${r.avg >= 4 ? "ok" : r.avg < 3 ? "bad" : ""}">ср. ${r.avg}</span> <small>(${r.count})</small>` : ""}</span></div>`).join("") || `<div class="du-muted">Нет заселённых комнат.</div>`}</div>`;
    el.querySelectorAll("[data-sc]").forEach((b) => (b.onclick = () => { score = Number(b.dataset.sc); el.querySelectorAll("[data-sc]").forEach((x) => x.classList.toggle("on", x === b)); }));
    el.querySelector("[data-m]").onchange = (e) => { el.dataset.month = e.target.value; renderOrder(el, { duty }); };
    el.querySelector("[data-add]").onclick = async () => {
      try { await api("/api/dorm/inspections", { method: "POST", body: { room: el.querySelector("[data-r]").value, score, note: el.querySelector("[data-n]").value } }); toast("Оценка сохранена"); renderOrder(el, { duty }); } catch (e) { toast(e.message, true); }
    };
  }

  window.DormUI = {
    esc, ddmm, hm, api, toast, ICON, openCard, renderMonth, renderLeaves, renderRepairs, renderGuests, renderOrder,
    setData({ rooms: rs = [], onChange: oc }) {
      rooms = rs.map((r) => ({ id: r.id, number: r.number }));
      residents = rs.flatMap((r) => r.residents.map((s) => ({ id: s.id, fio: s.fio, group: s.group, room: r.number })))
        .sort((a, b) => String(a.room).localeCompare(String(b.room), "ru", { numeric: true }) || a.fio.localeCompare(b.fio, "ru"));
      if (oc) onChange = oc;
    },
  };
})();
