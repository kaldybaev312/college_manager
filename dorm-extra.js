// Общежитие — дополнительные возможности:
//   • карточка проживающего (телефоны, откуда приехал, дата заселения) и ссылка для родителей по ИНН;
//   • отпуска домой заранее (на эти дни отметка 🏠 ставится сама);
//   • повторные отсутствия → предупреждение админу и мастеру; ❌ → уведомление родителям в Telegram;
//   • месяц: таблица «студент × вечер» и Excel;
//   • порядок в комнатах (оценки 1–5, рейтинг), дежурная комната на этаже (по очереди);
//   • заявки на ремонт, журнал гостей, очередь на заселение, «кто не в здании» (по последней отметке).
const path = require("path");
const ExcelJS = require("exceljs");

const pad2 = (n) => String(n).padStart(2, "0");
const md1 = (s) => String(s ?? "").replace(/([_*`[])/g, "\\$1"); // Telegram Markdown
const md2 = (s) => String(s ?? "").replace(/[_*[\]()~`>#+=|{}.!\-\\]/g, "\\$&"); // Telegram MarkdownV2
const ddmm = (dk) => `${dk.slice(8, 10)}.${dk.slice(5, 7)}`;
const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ""));
const isMonth = (s) => /^\d{4}-(0[1-9]|1[0-2])$/.test(String(s || ""));
const shiftDay = (dk, n) => { const d = new Date(dk + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
const monthDays = (m) => { const [y, mo] = m.split("-").map(Number); const n = new Date(Date.UTC(y, mo, 0)).getUTCDate(); return Array.from({ length: n }, (_, i) => `${m}-${pad2(i + 1)}`); };
const todayKey = () => new Date(Date.now() + 6 * 3600e3).toISOString().slice(0, 10);

module.exports = function createExtra(ctx) {
  const { models, Student, Group, Curator, STATUSES, nightKey, notifyAdmins, notifyCurators, notifyParents, getSession, publicUrl, mastersMap } = ctx;
  const { DormRoom, DormResident, DormCheck, DormLeave, DormInspection, DormRepair, DormGuest, DormWait } = models;
  const parentLink = (inn) => (inn ? `${publicUrl || ""}/dorm/parent?inn=${inn}` : "");

  const scopeOf = (req) => {
    const s = getSession(req);
    if (s?.role === "admin") return null;
    if (s?.role === "curator") return (s.groupIds || (s.groupId ? [s.groupId] : [])).map(String);
    return undefined;
  };
  const whoOf = async (req) => {
    const s = getSession(req);
    if (s?.role === "admin") return "Администратор";
    if (s?.curatorId) { const c = await Curator.findById(s.curatorId).select("fullName").lean(); if (c?.fullName) return c.fullName; }
    return s?.username || "Мастер";
  };
  const err = (status, message) => Object.assign(new Error(message), { status });
  // Студент-проживающий в зоне видимости (админ — любой, мастер — своих групп)
  async function residentInScope(req, studentId) {
    const scope = scopeOf(req);
    if (scope === undefined) throw err(401, "Войдите в кабинет");
    const st = await Student.findById(studentId).select("fio inn group").lean().catch(() => null);
    if (!st) throw err(404, "Студент не найден");
    if (scope && !scope.includes(String(st.group))) throw err(403, "Это не ваш студент");
    return st;
  }

  /* ================= отпуска ================= */
  async function activeLeaves(date) {
    const list = await DormLeave.find({ from: { $lte: date }, to: { $gte: date } }).lean();
    return new Map(list.map((l) => [String(l.student), { id: String(l._id), from: l.from, to: l.to, reason: l.reason || "" }]));
  }

  /* ================= дежурная комната ================= */
  // На каждом этаже по очереди дежурит одна из заселённых комнат (каждый день следующая)
  function dutyRooms(rooms, date) {
    const day = Math.floor(Date.parse(date + "T00:00:00Z") / 86400e3);
    const out = {};
    for (const f of [...new Set(rooms.map((r) => r.floor))]) {
      const list = rooms.filter((r) => r.floor === f && r.residents.length).map((r) => r.number);
      if (list.length) out[f] = list[day % list.length];
    }
    return out;
  }

  /* ================= статистика отсутствий ================= */
  async function marksBetween(from, to) {
    const checks = await DormCheck.find({ date: { $gte: from, $lte: to } }).lean();
    const m = new Map(); // studentId -> Map(date -> mark)
    for (const c of checks) for (const k of c.marks) {
      const id = String(k.student);
      if (!m.has(id)) m.set(id, new Map());
      m.get(id).set(c.date, k);
    }
    return m;
  }

  // Данные для карты: отпуска, дежурные, «тепловая карта» (отсутствия за месяц), очередь, заявки
  async function enrich(snap, date) {
    const leaves = await activeLeaves(date);
    const month = date.slice(0, 7);
    const mm = await marksBetween(`${month}-01`, `${month}-31`);
    for (const r of snap.rooms) {
      r.monthAbs = 0;
      for (const s of r.residents) {
        s.leave = leaves.get(s.id) || null;
        s.monthAbs = [...(mm.get(s.id)?.values() || [])].filter((k) => k.status === "absent").length;
        r.monthAbs += s.monthAbs;
      }
    }
    snap.duty = dutyRooms(snap.rooms, date);
    snap.waitCount = await DormWait.countDocuments({});
    snap.openRepairs = await DormRepair.countDocuments({ status: "open" });
    return snap;
  }

  /* ================= после сохранения проверки ================= */
  async function afterCheck({ date, group, rows }) {
    const check = await DormCheck.findOne({ date, group: group._id }).lean();
    const absent = rows.filter((r) => r.status === "absent");
    if (!check || !absent.length) return { alerts: [], parents: [] };
    const alerted = new Set((check.alerted || []).map(String));
    const parentsDone = new Set((check.parentsNotified || []).map(String));
    const mm = await marksBetween(shiftDay(date, -29), date);
    const studs = await Student.find({ _id: { $in: absent.map((r) => r.id) } }).select("inn").lean();
    const inn = new Map(studs.map((s) => [String(s._id), s.inn]));
    const alerts = [], parents = [];
    for (const r of absent) {
      const hist = mm.get(r.id) || new Map();
      let streak = 0;
      for (let d = date; hist.get(d)?.status === "absent"; d = shiftDay(d, -1)) streak++;
      const month = [...hist.values()].filter((k) => k.status === "absent").length;
      if (!alerted.has(r.id) && (streak >= 2 || month >= 3)) {
        const why = streak >= 2 ? `${streak}-й вечер подряд` : `${month}-й раз за 30 дней`;
        const text = `⚠️ Общежитие: повторное отсутствие\n${md1(r.fio)} (${md1(r.group)}), комн. ${md1(r.room)} — ${why}${r.note ? `\nКомментарий: ${md1(r.note)}` : ""}`;
        await notifyAdmins(text).catch(() => {});
        await notifyCurators(r.groupId, text).catch(() => {});
        alerts.push({ id: r.id, streak, month });
        alerted.add(r.id);
      }
      if (!parentsDone.has(r.id) && inn.get(r.id) && notifyParents) {
        const t = `🛏 *Общежитие ПЛ №3*\n${md2(r.fio)} не было на месте при проверке после отбоя ${md2(ddmm(date))}\\.${r.note ? `\nКомментарий мастера: ${md2(r.note)}` : ""}\n${md2(parentLink(inn.get(r.id)))}`;
        await notifyParents(inn.get(r.id), t).catch(() => {});
        parents.push(r.id);
        parentsDone.add(r.id);
      }
    }
    await DormCheck.updateOne({ _id: check._id }, { $set: { alerted: [...alerted], parentsNotified: [...parentsDone] } });
    return { alerts, parents };
  }

  /* ================= месяц ================= */
  async function monthGrid(month, scope, groupFilter) {
    const days = monthDays(month);
    const last = nightKey();
    const res = await DormResident.find({}).lean();
    const mm = await marksBetween(days[0], days.at(-1));
    const ids = [...new Set([...res.map((r) => String(r.student)), ...mm.keys()])];
    let studs = await Student.find({ _id: { $in: ids } }).select("fio group").lean();
    if (scope) studs = studs.filter((s) => scope.includes(String(s.group)));
    if (groupFilter) studs = studs.filter((s) => String(s.group) === String(groupFilter));
    const groups = await Group.find({ _id: { $in: [...new Set(studs.map((s) => String(s.group)))] } }).select("name").lean();
    const gName = new Map(groups.map((g) => [String(g._id), g.name]));
    const rooms = await DormRoom.find({}).select("number").lean();
    const rNum = new Map(rooms.map((r) => [String(r._id), r.number]));
    const roomOf = new Map(res.map((r) => [String(r.student), rNum.get(String(r.room)) || ""]));
    const leaves = await DormLeave.find({ from: { $lte: days.at(-1) }, to: { $gte: days[0] } }).lean();
    const rows = studs.map((s) => {
      const id = String(s._id);
      const tot = { here: 0, absent: 0, leave: 0, sick: 0, none: 0 };
      const cells = days.map((d) => {
        if (d > last) return null;
        const k = mm.get(id)?.get(d);
        if (k) { tot[k.status]++; return { s: k.status, n: k.note || "" }; }
        const lv = leaves.find((l) => String(l.student) === id && l.from <= d && l.to >= d);
        if (lv) { tot.leave++; return { s: "leave", n: `отпуск: ${lv.reason || ""}`.trim(), plan: true }; }
        if (roomOf.has(id)) tot.none++;
        return roomOf.has(id) ? { s: null } : null;
      });
      return { id, fio: s.fio, group: gName.get(String(s.group)) || "", room: roomOf.get(id) || "выселен", cells, tot };
    });
    rows.sort((a, b) => a.group.localeCompare(b.group, "ru", { numeric: true }) || String(a.room).localeCompare(String(b.room), "ru", { numeric: true }) || a.fio.localeCompare(b.fio, "ru"));
    return { month, days, rows };
  }

  async function monthXlsx(grid) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Общежитие", { views: [{ state: "frozen", xSplit: 4, ySplit: 3 }], pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
    const n = grid.days.length;
    const total = 4 + n + 5;
    ws.mergeCells(1, 1, 1, total);
    ws.getCell(1, 1).value = `Общежитие — проверка после отбоя, ${grid.month.slice(5)}.${grid.month.slice(0, 4)}`;
    ws.getCell(1, 1).font = { bold: true, size: 14 };
    const head = ["№", "ФИО", "Группа", "Комн.", ...grid.days.map((d) => Number(d.slice(8))), "На месте", "Нет", "Отпущен", "Болеет", "Не отмечен"];
    const thin = { style: "thin", color: { argb: "FF9CA3AF" } };
    const box = { top: thin, bottom: thin, left: thin, right: thin };
    head.forEach((v, i) => { const c = ws.getCell(3, i + 1); c.value = v; c.font = { bold: true }; c.alignment = { horizontal: "center", vertical: "middle", wrapText: true }; c.border = box; c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE5E7EB" } }; });
    ws.getRow(3).height = 30;
    ws.getColumn(1).width = 5; ws.getColumn(2).width = 32; ws.getColumn(3).width = 12; ws.getColumn(4).width = 7;
    for (let i = 5; i < 5 + n; i++) ws.getColumn(i).width = 3.6;
    for (let i = 5 + n; i <= total; i++) ws.getColumn(i).width = 9;
    const SYM = { here: ["+", "FF166534", "FFE3F5E9"], absent: ["Н", "FFC62F2F", "FFFBE5E5"], leave: ["О", "FFA86A00", "FFFDF3DC"], sick: ["Б", "FF4338CA", "FFE0E7FF"] };
    grid.rows.forEach((r, i) => {
      const row = 4 + i;
      [i + 1, r.fio, r.group, r.room].forEach((v, j) => { const c = ws.getCell(row, j + 1); c.value = v; c.border = box; c.alignment = { horizontal: j === 1 ? "left" : "center" }; });
      r.cells.forEach((x, j) => {
        const c = ws.getCell(row, 5 + j);
        c.border = box; c.alignment = { horizontal: "center" };
        if (!x) return;
        if (!x.s) { c.value = "·"; c.font = { color: { argb: "FF9CA3AF" } }; return; }
        const [t, fg, bg] = SYM[x.s];
        c.value = t; c.font = { bold: true, color: { argb: fg } }; c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: bg } };
        if (x.n) c.note = x.n;
      });
      [r.tot.here, r.tot.absent, r.tot.leave, r.tot.sick, r.tot.none].forEach((v, j) => { const c = ws.getCell(row, 5 + n + j); c.value = v; c.border = box; c.alignment = { horizontal: "center" }; if (j === 1 && v) c.font = { bold: true, color: { argb: "FFC62F2F" } }; });
    });
    const lr = 5 + grid.rows.length;
    ws.getCell(lr, 2).value = "+ на месте · Н нет · О отпущен · Б болеет · · не отмечен (комментарии — в примечаниях ячеек)";
    ws.getCell(lr, 2).font = { italic: true, size: 10 };
    return wb.xlsx.writeBuffer();
  }

  /* ================= маршруты ================= */
  function registerRoutes(app, { requireAdmin, requireAuth }) {
    const wrap = (fn) => (req, res) => Promise.resolve(fn(req, res)).catch((e) => res.status(e.status || 400).json({ error: e.message }));
    const needScope = (req) => { const s = scopeOf(req); if (s === undefined) throw err(401, "Войдите в кабинет"); return s; };

    app.get("/dorm/parent", (_req, res) => res.sendFile(path.join(__dirname, "views", "dorm-parent.html")));
    app.get("/dorm/evac", requireAdmin, (_req, res) => res.sendFile(path.join(__dirname, "views", "dorm-evac.html")));

    // Месяц (админ — все или группа, мастер — свои)
    app.get("/api/dorm/month", wrap(async (req, res) => {
      const scope = needScope(req);
      const month = isMonth(req.query.month) ? req.query.month : nightKey().slice(0, 7);
      res.json({ ...(await monthGrid(month, scope, req.query.group || null)), statuses: STATUSES });
    }));
    app.get("/api/dorm/month.xlsx", wrap(async (req, res) => {
      const scope = needScope(req);
      const month = isMonth(req.query.month) ? req.query.month : nightKey().slice(0, 7);
      const buf = await monthXlsx(await monthGrid(month, scope, req.query.group || null));
      res.setHeader("Content-Disposition", `attachment; filename="Obshezhitie_${month}.xlsx"`);
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.send(Buffer.from(buf));
    }));

    // Карточка проживающего
    app.get("/api/dorm/resident/:sid", wrap(async (req, res) => {
      const st = await residentInScope(req, req.params.sid);
      const r = await DormResident.findOne({ student: st._id }).lean();
      const room = r ? await DormRoom.findById(r.room).select("number floor").lean() : null;
      const g = await Group.findById(st.group).select("name").lean();
      const month = nightKey().slice(0, 7);
      const grid = await monthGrid(month, null, null);
      const row = grid.rows.find((x) => x.id === String(st._id));
      const leaves = await DormLeave.find({ student: st._id, to: { $gte: shiftDay(todayKey(), -60) } }).sort({ from: -1 }).lean();
      res.json({
        id: String(st._id), fio: st.fio, group: g?.name || "", room: room?.number || null, floor: room?.floor || null,
        phone: r?.phone || "", parentPhone: r?.parentPhone || "", hometown: r?.hometown || "", since: r?.since || "", note: r?.note || "",
        parentLink: parentLink(st.inn), month: row?.tot || null,
        leaves: leaves.map((l) => ({ id: String(l._id), from: l.from, to: l.to, reason: l.reason || "", by: l.by })),
      });
    }));
    app.put("/api/dorm/resident/:sid", wrap(async (req, res) => {
      const st = await residentInScope(req, req.params.sid);
      const set = {};
      for (const k of ["phone", "parentPhone", "hometown", "note"]) if (req.body[k] !== undefined) set[k] = String(req.body[k]).trim().slice(0, k === "note" ? 300 : 80);
      if (req.body.since !== undefined) { if (req.body.since && !isDate(req.body.since)) throw new Error("Неверная дата заселения"); set.since = req.body.since || ""; }
      const r = await DormResident.updateOne({ student: st._id }, { $set: set });
      if (!r.matchedCount) throw new Error("Студент не проживает в общежитии");
      res.json({ ok: true });
    }));

    // Отпуска домой заранее
    app.get("/api/dorm/leaves", wrap(async (req, res) => {
      const scope = needScope(req);
      const from = shiftDay(todayKey(), -7);
      const list = await DormLeave.find({ to: { $gte: from } }).sort({ from: 1 }).lean();
      const studs = await Student.find({ _id: { $in: list.map((l) => l.student) } }).select("fio group").lean();
      const sm = new Map(studs.map((s) => [String(s._id), s]));
      const groups = await Group.find({ _id: { $in: studs.map((s) => s.group) } }).select("name").lean();
      const gm = new Map(groups.map((g) => [String(g._id), g.name]));
      res.json(list.filter((l) => sm.has(String(l.student)) && (!scope || scope.includes(String(sm.get(String(l.student)).group))))
        .map((l) => { const s = sm.get(String(l.student)); return { id: String(l._id), student: String(l.student), fio: s.fio, group: gm.get(String(s.group)) || "", from: l.from, to: l.to, reason: l.reason || "", by: l.by }; }));
    }));
    app.post("/api/dorm/leaves", wrap(async (req, res) => {
      const st = await residentInScope(req, req.body.student);
      const { from, to } = req.body;
      if (!isDate(from) || !isDate(to)) throw new Error("Укажите даты");
      if (to < from) throw new Error("Дата «по» раньше «с»");
      if ((Date.parse(to) - Date.parse(from)) / 86400e3 > 60) throw new Error("Не больше 60 дней");
      await DormLeave.create({ student: st._id, from, to, reason: String(req.body.reason || "").slice(0, 120), by: await whoOf(req) });
      res.json({ ok: true });
    }));
    app.delete("/api/dorm/leaves/:id", wrap(async (req, res) => {
      const l = await DormLeave.findById(req.params.id).lean();
      if (!l) throw err(404, "Не найдено");
      await residentInScope(req, l.student);
      await DormLeave.deleteOne({ _id: l._id });
      res.json({ ok: true });
    }));

    // Порядок в комнатах
    app.post("/api/dorm/inspections", wrap(async (req, res) => {
      needScope(req);
      const room = await DormRoom.findById(req.body.room).lean().catch(() => null);
      if (!room) throw new Error("Комната не найдена");
      const score = Number(req.body.score);
      if (!(score >= 1 && score <= 5)) throw new Error("Оценка от 1 до 5");
      const date = todayKey();
      await DormInspection.findOneAndUpdate({ room: room._id, date }, { $set: { score, note: String(req.body.note || "").slice(0, 200), by: await whoOf(req) } }, { upsert: true });
      res.json({ ok: true });
    }));
    app.get("/api/dorm/inspections", wrap(async (req, res) => {
      needScope(req);
      const month = isMonth(req.query.month) ? req.query.month : todayKey().slice(0, 7);
      const list = await DormInspection.find({ date: { $gte: `${month}-01`, $lte: `${month}-31` } }).sort({ date: -1 }).lean();
      const rooms = await DormRoom.find({}).lean();
      rooms.sort((a, b) => String(a.number).localeCompare(String(b.number), "ru", { numeric: true }));
      const res2 = await DormResident.find({}).lean();
      const occupied = new Set(res2.map((r) => String(r.room)));
      const out = rooms.filter((r) => occupied.has(String(r._id))).map((r) => {
        const xs = list.filter((x) => String(x.room) === String(r._id));
        const avg = xs.length ? Math.round((xs.reduce((a, x) => a + x.score, 0) / xs.length) * 10) / 10 : null;
        return { id: String(r._id), number: r.number, floor: r.floor, avg, count: xs.length, last: xs[0] ? { date: xs[0].date, score: xs[0].score, note: xs[0].note || "", by: xs[0].by } : null };
      });
      res.json({ month, rooms: out, top: out.filter((r) => r.avg != null).sort((a, b) => b.avg - a.avg || b.count - a.count).slice(0, 5) });
    }));

    // Заявки на ремонт
    app.get("/api/dorm/repairs", wrap(async (req, res) => {
      needScope(req);
      const q = req.query.status === "all" ? {} : { status: "open" };
      const list = await DormRepair.find(q).sort({ createdAt: -1 }).limit(200).lean();
      const rooms = await DormRoom.find({ _id: { $in: list.map((x) => x.room) } }).select("number").lean();
      const rm = new Map(rooms.map((r) => [String(r._id), r.number]));
      res.json(list.map((x) => ({ id: String(x._id), room: rm.get(String(x.room)) || "?", text: x.text, status: x.status, by: x.by, at: x.createdAt, doneAt: x.doneAt, doneBy: x.doneBy })));
    }));
    app.post("/api/dorm/repairs", wrap(async (req, res) => {
      needScope(req);
      const room = await DormRoom.findById(req.body.room).lean().catch(() => null);
      if (!room) throw new Error("Выберите комнату");
      const text = String(req.body.text || "").trim().slice(0, 300);
      if (text.length < 3) throw new Error("Опишите, что сломано");
      const by = await whoOf(req);
      await DormRepair.create({ room: room._id, text, status: "open", by });
      await notifyAdmins(`🔧 Общежитие: заявка на ремонт\nКомн. ${md1(room.number)}: ${md1(text)}\nОт: ${md1(by)}`).catch(() => {});
      res.json({ ok: true });
    }));
    app.put("/api/dorm/repairs/:id", requireAdmin, wrap(async (req, res) => {
      const done = req.body.status === "done";
      await DormRepair.updateOne({ _id: req.params.id }, { $set: done ? { status: "done", doneAt: new Date(), doneBy: await whoOf(req) } : { status: "open", doneAt: null } });
      res.json({ ok: true });
    }));

    // Журнал гостей
    app.get("/api/dorm/guests", wrap(async (req, res) => {
      needScope(req);
      const date = isDate(req.query.date) ? req.query.date : todayKey();
      const list = await DormGuest.find({ date }).sort({ createdAt: -1 }).lean();
      const studs = await Student.find({ _id: { $in: list.map((x) => x.student).filter(Boolean) } }).select("fio").lean();
      const sm = new Map(studs.map((s) => [String(s._id), s.fio]));
      res.json(list.map((x) => ({ id: String(x._id), guest: x.guest, toFio: sm.get(String(x.student)) || x.toText || "", purpose: x.purpose || "", came: x.createdAt, left: x.leftAt || null, by: x.by })));
    }));
    app.post("/api/dorm/guests", wrap(async (req, res) => {
      needScope(req);
      const guest = String(req.body.guest || "").trim().slice(0, 100);
      if (guest.length < 3) throw new Error("Укажите, кто пришёл");
      let student = null;
      if (req.body.student) student = (await residentInScope(req, req.body.student))._id;
      await DormGuest.create({ date: todayKey(), guest, student, toText: String(req.body.toText || "").slice(0, 100), purpose: String(req.body.purpose || "").slice(0, 150), by: await whoOf(req) });
      res.json({ ok: true });
    }));
    app.put("/api/dorm/guests/:id/left", wrap(async (req, res) => {
      needScope(req);
      await DormGuest.updateOne({ _id: req.params.id }, { $set: { leftAt: new Date() } });
      res.json({ ok: true });
    }));

    // Очередь на заселение (админ)
    app.get("/api/admin/dorm/wait", requireAdmin, wrap(async (_req, res) => {
      const list = await DormWait.find({}).sort({ createdAt: 1 }).lean();
      const studs = await Student.find({ _id: { $in: list.map((x) => x.student) } }).select("fio group").lean();
      const sm = new Map(studs.map((s) => [String(s._id), s]));
      const groups = await Group.find({ _id: { $in: studs.map((s) => s.group) } }).select("name").lean();
      const gm = new Map(groups.map((g) => [String(g._id), g.name]));
      res.json(list.filter((x) => sm.has(String(x.student))).map((x) => { const s = sm.get(String(x.student)); return { id: String(x._id), student: String(x.student), fio: s.fio, group: gm.get(String(s.group)) || "", note: x.note || "", at: x.createdAt, room: null }; }));
    }));
    app.post("/api/admin/dorm/wait", requireAdmin, wrap(async (req, res) => {
      const st = await Student.findById(req.body.student).select("_id").lean().catch(() => null);
      if (!st) throw new Error("Студент не найден");
      if (await DormResident.findOne({ student: st._id }).lean()) throw new Error("Уже живёт в общежитии");
      if (await DormWait.findOne({ student: st._id }).lean()) throw new Error("Уже в очереди");
      await DormWait.create({ student: st._id, note: String(req.body.note || "").slice(0, 150) });
      res.json({ ok: true });
    }));
    app.delete("/api/admin/dorm/wait/:id", requireAdmin, wrap(async (req, res) => {
      await DormWait.deleteOne({ _id: req.params.id });
      res.json({ ok: true });
    }));

    /* ---- страница для родителей: открывается по ИНН ребёнка ---- */
    const hits = new Map(); // ip -> {n, miss, reset}
    app.get("/api/dorm/parent", wrap(async (req, res) => {
      // req.ip учитывает trust proxy; сырой X-Forwarded-For клиент может подделать и обойти лимит
      const ip = String(req.ip || req.socket.remoteAddress || "");
      const now = Date.now();
      let h = hits.get(ip);
      if (!h || h.reset < now) { h = { n: 0, miss: 0, reset: now + 15 * 60e3 }; hits.set(ip, h); }
      if (hits.size > 5000) for (const [k, v] of hits) if (v.reset < now) hits.delete(k);
      if (++h.n > 60 || h.miss >= 10) throw err(429, "Слишком много запросов. Попробуйте через 15 минут.");
      const inn = String(req.query.inn || "").replace(/\D/g, "");
      if (!/^\d{14}$/.test(inn)) { h.miss++; throw err(400, "ИНН — 14 цифр"); }
      const st = await Student.findOne({ inn }).select("fio group").lean();
      const r = st && (await DormResident.findOne({ student: st._id }).lean());
      if (!st || !r) { h.miss++; throw err(404, "Студент с таким ИНН не проживает в общежитии"); }
      const room = await DormRoom.findById(r.room).select("number floor").lean();
      const g = await Group.findById(st.group).select("name").lean();
      const masters = await mastersMap();
      const month = isMonth(req.query.month) ? req.query.month : nightKey().slice(0, 7);
      const grid = await monthGrid(month, [String(st.group)], null);
      const row = grid.rows.find((x) => x.id === String(st._id));
      const leaves = await DormLeave.find({ student: st._id, to: { $gte: todayKey() } }).sort({ from: 1 }).lean();
      const cfgDoc = await models.DormConfig.findById("cfg").lean();
      res.json({
        fio: st.fio, group: g?.name || "", master: masters.get(String(st.group)) || "", room: room?.number || "", floor: room?.floor || null,
        lightsOut: cfgDoc?.lightsOut || "22:00", today: nightKey(), month, days: grid.days, cells: row?.cells || [], tot: row?.tot || null,
        leaves: leaves.map((l) => ({ from: l.from, to: l.to, reason: l.reason || "" })), statuses: STATUSES,
      });
    }));
  }

  return { registerRoutes, enrich, afterCheck, activeLeaves, monthGrid, dutyRooms, md1, parentLink };
};
