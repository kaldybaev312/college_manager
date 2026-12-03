// Общежитие: карта этажей и комнат, кто где живёт, вечерняя проверка после отбоя.
//   Комнаты: номер 2xx → 2 этаж, 3xx → 3 этаж, 4xx → 4 этаж (этаж = первая цифра номера).
//   Ответственный за проживающего — мастер (куратор) его группы: в своём кабинете он видит, где живут
//   его студенты, и после отбоя отмечает их: ✅ на месте, ❌ отсутствует, 🏠 отпущен, 🤒 болеет.
//   В отбой мастеру приходит напоминание в Telegram, после сохранения админам — итог по группе;
//   через 30 мин после отбоя админам — список групп, которые не отмечены.
//   Карточки, отпуска, месяц, родители по ИНН, порядок, ремонт, гости, очередь — в dorm-extra.js.
const path = require("path");
const cron = require("node-cron");
const mongoose = require("mongoose");

const { Schema } = mongoose;
const model = (name, schema) => mongoose.models[name] || mongoose.model(name, schema);
const opts = { timestamps: true, versionKey: false };

const DormRoom = model("DormRoom", new Schema({ number: { type: String, unique: true }, floor: { type: Number, index: true }, capacity: { type: Number, default: 4 }, note: String }, opts));
const DormResident = model(
  "DormResident",
  new Schema({ student: { type: Schema.Types.ObjectId, unique: true }, room: { type: Schema.Types.ObjectId, index: true }, bed: Number, phone: String, parentPhone: String, hometown: String, since: String, note: String }, opts),
);
const DormCheck = model(
  "DormCheck",
  new Schema(
    {
      date: { type: String, index: true }, // дата вечера проверки (ночь после 00:00 относится к предыдущему дню)
      group: { type: Schema.Types.ObjectId, index: true },
      by: String,
      at: Date,
      marks: [{ student: Schema.Types.ObjectId, status: String, note: String, _id: false }],
      alerted: [Schema.Types.ObjectId], // кому уже ушло предупреждение о повторном отсутствии
      parentsNotified: [Schema.Types.ObjectId], // чьим родителям уже ушло уведомление
    },
    opts,
  ),
);
const DormLeave = model("DormLeave", new Schema({ student: { type: Schema.Types.ObjectId, index: true }, from: String, to: String, reason: String, by: String }, opts));
const DormInspection = model("DormInspection", new Schema({ room: { type: Schema.Types.ObjectId, index: true }, date: { type: String, index: true }, score: Number, note: String, by: String }, opts));
const DormRepair = model("DormRepair", new Schema({ room: Schema.Types.ObjectId, text: String, status: { type: String, default: "open", index: true }, by: String, doneAt: Date, doneBy: String }, opts));
const DormGuest = model("DormGuest", new Schema({ date: { type: String, index: true }, guest: String, student: Schema.Types.ObjectId, toText: String, purpose: String, leftAt: Date, by: String }, opts));
const DormWait = model("DormWait", new Schema({ student: { type: Schema.Types.ObjectId, unique: true }, note: String }, opts));
const DormConfig = model("DormConfig", new Schema({ _id: String, lightsOut: { type: String, default: "22:00" }, floors: { type: [Number], default: [2, 3, 4] } }, { versionKey: false }));

const STATUSES = {
  here: { icon: "✅", label: "на месте" },
  absent: { icon: "❌", label: "отсутствует" },
  leave: { icon: "🏠", label: "отпущен" },
  sick: { icon: "🤒", label: "болеет" },
};
const pad2 = (n) => String(n).padStart(2, "0");
const floorOf = (num) => Number(String(num).trim()[0]) || 0;

// Дата «вечера» по Бишкеку: до 08:00 утра — ещё вчерашняя ночь
function nightKey(now = Date.now()) {
  const d = new Date(now + 6 * 3600e3);
  if (d.getUTCHours() < 8) d.setUTCDate(d.getUTCDate() - 1);
  return d.toISOString().slice(0, 10);
}

const MODELS = { DormRoom, DormResident, DormCheck, DormConfig, DormLeave, DormInspection, DormRepair, DormGuest, DormWait };

function create({ Student, Group, Curator, notifyAdmins, notifyCurators, notifyParents, getSession, publicUrl }) {
  const cfg = async () => (await DormConfig.findById("cfg").lean()) || { lightsOut: "22:00", floors: [2, 3, 4] };
  const isStudentGroup = (g) => g && (!g.kind || g.kind === "students");

  // Мастер (куратор) каждой группы: groupId → ФИО
  async function mastersMap() {
    const list = await Curator.find({}).select("fullName username groups").lean();
    const m = new Map();
    for (const c of list) for (const g of c.groups || []) if (!m.has(String(g))) m.set(String(g), c.fullName || c.username || "");
    return m;
  }
  const extra = require("./dorm-extra")({ models: MODELS, Student, Group, Curator, STATUSES, nightKey, notifyAdmins, notifyCurators, notifyParents, getSession, publicUrl, mastersMap });
  const { md1 } = extra;

  // Комнаты с жильцами (+ отметки за вечер). groupIds — только эти группы (кабинет мастера).
  async function snapshot(groupIds, date) {
    const rooms = await DormRoom.find({}).lean();
    rooms.sort((a, b) => String(a.number).localeCompare(String(b.number), "ru", { numeric: true }));
    const res = await DormResident.find({}).lean();
    let studs = await Student.find({ _id: { $in: res.map((r) => r.student) } }).select("fio group").lean();
    if (groupIds) studs = studs.filter((s) => groupIds.includes(String(s.group)));
    const groups = await Group.find({ _id: { $in: [...new Set(studs.map((s) => String(s.group)))] } }).select("name").lean();
    const gName = new Map(groups.map((g) => [String(g._id), g.name]));
    const sMap = new Map(studs.map((s) => [String(s._id), s]));
    const checks = date ? await DormCheck.find({ date }).lean() : [];
    const mark = new Map();
    for (const c of checks) for (const m of c.marks) mark.set(String(m.student), m);
    const out = rooms
      .map((r) => ({
        id: String(r._id),
        number: r.number,
        floor: r.floor,
        capacity: r.capacity,
        note: r.note || "",
        residents: res
          .filter((x) => String(x.room) === String(r._id) && sMap.has(String(x.student)))
          .map((x) => {
            const s = sMap.get(String(x.student));
            const m = mark.get(String(s._id));
            return { id: String(s._id), fio: s.fio, groupId: String(s.group), group: gName.get(String(s.group)) || "", status: m?.status || null, note: m?.note || "" };
          })
          .sort((a, b) => a.fio.localeCompare(b.fio, "ru")),
      }))
      .filter((r) => !groupIds || r.residents.length);
    // Сводка по группам: мастер, сколько живёт, отмечена ли сегодня
    const masters = await mastersMap();
    const byGroup = new Map();
    for (const r of out) for (const s of r.residents) {
      if (!byGroup.has(s.groupId)) byGroup.set(s.groupId, { id: s.groupId, name: s.group, master: masters.get(s.groupId) || "", count: 0 });
      byGroup.get(s.groupId).count++;
    }
    for (const c of checks) { const g = byGroup.get(String(c.group)); if (g) Object.assign(g, { checkedBy: c.by, checkedAt: c.at }); }
    const groupList = [...byGroup.values()].sort((a, b) => a.name.localeCompare(b.name, "ru", { numeric: true }));
    return { rooms: out, groups: groupList };
  }

  function checkText(group, by, rows, date) {
    const cnt = { here: 0, absent: 0, leave: 0, sick: 0, none: 0 };
    for (const r of rows) cnt[r.status || "none"]++;
    const list = (st) => rows.filter((r) => r.status === st).map((r) => `  • ${md1(r.fio)} — комн. ${md1(r.room)}${r.note ? ` — ${md1(r.note)}` : ""}`);
    const t = [`🛏 Общежитие, группа ${md1(group)} — проверка ${date.slice(8)}.${date.slice(5, 7)}`, `Отметил: ${md1(by)}`, `✅ на месте: ${cnt.here} из ${rows.length}`];
    if (cnt.absent) t.push(`❌ отсутствуют: ${cnt.absent}`, ...list("absent"));
    if (cnt.leave) t.push(`🏠 отпущены: ${cnt.leave}`, ...list("leave"));
    if (cnt.sick) t.push(`🤒 болеют: ${cnt.sick}`, ...list("sick"));
    if (cnt.none) t.push(`⚪ не отмечены: ${cnt.none}`);
    return t.join("\n");
  }

  async function saveCheck({ groupId, marks, by }) {
    const date = nightKey();
    const g = await Group.findById(groupId).select("name").lean();
    if (!g) throw new Error("Группа не найдена");
    const snap = await snapshot([String(g._id)], null);
    const allowed = new Map();
    for (const r of snap.rooms) for (const s of r.residents) allowed.set(s.id, { ...s, room: r.number });
    const clean = [];
    for (const m of Array.isArray(marks) ? marks : []) {
      const s = allowed.get(String(m.student));
      if (!s || !STATUSES[m.status]) continue;
      clean.push({ student: s.id, status: m.status, note: String(m.note || "").slice(0, 120) });
    }
    if (!clean.length) throw new Error("Нет отметок");
    await DormCheck.findOneAndUpdate({ date, group: g._id }, { $set: { by, at: new Date(), marks: clean } }, { upsert: true });
    const byId = new Map(clean.map((m) => [String(m.student), m]));
    const rows = [...allowed.values()].map((s) => ({ ...s, status: byId.get(s.id)?.status || null, note: byId.get(s.id)?.note || "" }));
    await notifyAdmins(checkText(g.name, by, rows, date)).catch(() => {});
    const after = await extra.afterCheck({ date, group: g, rows }).catch((e) => (console.error("dorm afterCheck:", e.message), {}));
    return { date, saved: clean.length, total: allowed.size, ...after };
  }

  // В отбой — напоминание мастерам; через 30 минут — админам список неотмеченных групп
  async function remindTick(now = Date.now()) {
    const c = await cfg();
    const [h, m] = c.lightsOut.split(":").map(Number);
    const local = new Date(now + 6 * 3600e3);
    const cur = local.getUTCHours() * 60 + local.getUTCMinutes();
    const lo = h * 60 + m;
    if (cur !== lo && cur !== (lo + 30) % 1440) return null;
    const date = nightKey(now);
    const snap = await snapshot(null, date);
    const miss = snap.groups.filter((g) => !g.checkedAt);
    if (cur === lo) {
      for (const g of miss) await notifyCurators(g.id, `🛏 Отбой. Отметьте своих студентов в общежитии — группа ${md1(g.name)}, проживает ${g.count}.\n${publicUrl || ""}/dorm/check`).catch(() => {});
      return { stage: "masters", groups: miss.map((g) => g.name) };
    }
    if (miss.length) await notifyAdmins(`⚠️ Общежитие: после отбоя (${c.lightsOut}) не отмечены группы:\n${miss.map((g) => `  • ${md1(g.name)} — ${md1(g.master || "мастер не назначен")} (${g.count} чел.)`).join("\n")}`).catch(() => {});
    return { stage: "admins", groups: miss.map((g) => g.name) };
  }

  function schedule() {
    cron.schedule("* 18-23,0-2 * * *", () => remindTick().catch((e) => console.error("dorm remind:", e.message)), { timezone: "Asia/Bishkek" });
  }

  function registerRoutes(app, { requireAdmin, requireAuth }) {
    const wrap = (fn) => (req, res) => Promise.resolve(fn(req, res)).catch((e) => res.status(e.status || 400).json({ error: e.message }));
    // null — админ (все группы), массив — группы мастера
    const scopeOf = (req) => {
      const s = getSession(req);
      if (s?.role === "admin") return null;
      if (s?.role === "curator") return (s.groupIds || (s.groupId ? [s.groupId] : [])).map(String);
      return undefined;
    };

    /* ---- страницы ---- */
    app.get("/dorm", requireAdmin, (_req, res) => res.sendFile(path.join(__dirname, "views", "dorm.html")));
    app.get("/dorm/check", requireAuth, (_req, res) => res.sendFile(path.join(__dirname, "views", "dorm-check.html")));
    extra.registerRoutes(app, { requireAdmin, requireAuth });

    /* ---- админ: карта ---- */
    app.get("/api/admin/dorm", requireAdmin, wrap(async (req, res) => {
      const date = /^\d{4}-\d{2}-\d{2}$/.test(String(req.query.date || "")) ? req.query.date : nightKey();
      res.json({ cfg: await cfg(), date, today: nightKey(), statuses: STATUSES, ...(await extra.enrich(await snapshot(null, date), date)) });
    }));

    app.put("/api/admin/dorm/config", requireAdmin, wrap(async (req, res) => {
      const lo = String(req.body.lightsOut || "");
      if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(lo)) throw new Error("Время отбоя в формате ЧЧ:ММ");
      await DormConfig.findOneAndUpdate({ _id: "cfg" }, { $set: { lightsOut: lo } }, { upsert: true });
      res.json({ ok: true });
    }));

    // Комнаты: одна (number) или диапазон (from–to), этаж — по первой цифре
    app.post("/api/admin/dorm/rooms", requireAdmin, wrap(async (req, res) => {
      const cap = Math.min(20, Math.max(1, Number(req.body.capacity) || 4));
      let nums = [];
      if (req.body.from && req.body.to) {
        const a = Number(req.body.from), b = Number(req.body.to);
        if (!(a > 0 && b >= a && b - a <= 60 && floorOf(a) === floorOf(b))) throw new Error("Диапазон в пределах одного этажа, не больше 60 комнат");
        for (let n = a; n <= b; n++) nums.push(String(n));
      } else nums = [String(req.body.number || "").trim()];
      if (nums.some((n) => !/^[2-9]\d{2}[а-яa-z]?$/i.test(n))) throw new Error("Номер комнаты: три цифры, первая — этаж (например 205)");
      let added = 0;
      for (const n of nums) {
        if (await DormRoom.findOne({ number: n }).lean()) continue;
        await DormRoom.create({ number: n, floor: floorOf(n), capacity: cap });
        added++;
      }
      res.json({ ok: true, added, skipped: nums.length - added });
    }));

    app.put("/api/admin/dorm/rooms/:id", requireAdmin, wrap(async (req, res) => {
      const set = {};
      if (req.body.capacity !== undefined) set.capacity = Math.min(20, Math.max(1, Number(req.body.capacity) || 1));
      if (req.body.note !== undefined) set.note = String(req.body.note).slice(0, 100);
      await DormRoom.updateOne({ _id: req.params.id }, { $set: set });
      res.json({ ok: true });
    }));

    app.delete("/api/admin/dorm/rooms/:id", requireAdmin, wrap(async (req, res) => {
      if (await DormResident.findOne({ room: req.params.id }).lean()) throw new Error("Сначала выселите жильцов");
      await DormRoom.deleteOne({ _id: req.params.id });
      res.json({ ok: true });
    }));

    // Группы студентов (для выбора из списка) с мастером
    app.get("/api/admin/dorm/groups", requireAdmin, wrap(async (_req, res) => {
      const masters = await mastersMap();
      const groups = (await Group.find({}).select("name kind").lean()).filter(isStudentGroup);
      groups.sort((a, b) => String(a.name).localeCompare(String(b.name), "ru", { numeric: true }));
      res.json(groups.map((g) => ({ id: String(g._id), name: g.name, master: masters.get(String(g._id)) || "" })));
    }));

    // Студенты: всей группы (group=) или поиск по ФИО (q=), с текущей комнатой
    app.get("/api/admin/dorm/students", requireAdmin, wrap(async (req, res) => {
      const q = String(req.query.q || "").trim();
      let studs;
      if (req.query.group) studs = await Student.find({ group: req.query.group }).select("fio group").sort({ fio: 1 }).lean();
      else {
        if (q.length < 2) return res.json([]);
        const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
        studs = await Student.find({ fio: re }).select("fio group").limit(30).lean();
      }
      const groups = await Group.find({ _id: { $in: studs.map((s) => s.group) } }).select("name kind").lean();
      const gm = new Map(groups.map((g) => [String(g._id), g]));
      const res2 = await DormResident.find({ student: { $in: studs.map((s) => s._id) } }).lean();
      const rooms = await DormRoom.find({ _id: { $in: res2.map((r) => r.room) } }).select("number").lean();
      const rm = new Map(rooms.map((r) => [String(r._id), r.number]));
      const where = new Map(res2.map((r) => [String(r.student), rm.get(String(r.room))]));
      res.json(
        studs
          .filter((s) => isStudentGroup(gm.get(String(s.group))))
          .map((s) => ({ id: String(s._id), fio: s.fio, group: gm.get(String(s.group))?.name || "", room: where.get(String(s._id)) || null })),
      );
    }));

    // Заселить / переселить: одного (studentId) или нескольких (studentIds)
    app.post("/api/admin/dorm/residents", requireAdmin, wrap(async (req, res) => {
      const room = await DormRoom.findById(req.body.roomId).lean();
      if (!room) throw new Error("Комната не найдена");
      const ids = (Array.isArray(req.body.studentIds) ? req.body.studentIds : [req.body.studentId]).filter(Boolean).map(String);
      if (!ids.length) throw new Error("Выберите студентов");
      const cur = await DormResident.find({ student: { $in: ids } }).lean();
      const here = new Set(cur.filter((c) => String(c.room) === String(room._id)).map((c) => String(c.student)));
      const todo = ids.filter((id) => !here.has(id));
      if (!todo.length) throw new Error("Уже живут в этой комнате");
      const n = await DormResident.countDocuments({ room: room._id });
      if (n + todo.length > room.capacity) throw new Error(`В комнате ${room.number} свободно мест: ${Math.max(0, room.capacity - n)}, выбрано: ${todo.length}`);
      let moved = 0, added = 0;
      for (const id of todo) {
        const st = await Student.findById(id).select("_id").lean();
        if (!st) continue;
        const c = cur.find((x) => String(x.student) === id);
        if (c) { await DormResident.updateOne({ _id: c._id }, { $set: { room: room._id } }); moved++; }
        else { await DormResident.create({ student: st._id, room: room._id }); added++; }
      }
      await DormWait.deleteMany({ student: { $in: todo } }); // заселён — убираем из очереди
      res.json({ ok: true, added, moved });
    }));

    app.delete("/api/admin/dorm/residents/:studentId", requireAdmin, wrap(async (req, res) => {
      await DormResident.deleteOne({ student: req.params.studentId });
      res.json({ ok: true });
    }));

    // История проверок за период
    app.get("/api/admin/dorm/history", requireAdmin, wrap(async (req, res) => {
      const from = String(req.query.from || ""), to = String(req.query.to || "");
      const checks = await DormCheck.find({ date: { $gte: from, $lte: to } }).sort({ date: -1 }).lean();
      const ids = [...new Set(checks.flatMap((c) => c.marks.filter((m) => m.status !== "here").map((m) => String(m.student))))];
      const studs = await Student.find({ _id: { $in: ids } }).select("fio").lean();
      const fm = new Map(studs.map((s) => [String(s._id), s.fio]));
      const groups = await Group.find({ _id: { $in: checks.map((c) => c.group).filter(Boolean) } }).select("name").lean();
      const gm = new Map(groups.map((g) => [String(g._id), g.name]));
      res.json(
        checks
          .filter((c) => c.group)
          .map((c) => ({
            date: c.date, group: gm.get(String(c.group)) || "?", by: c.by, at: c.at,
            total: c.marks.length,
            here: c.marks.filter((m) => m.status === "here").length,
            away: c.marks.filter((m) => m.status !== "here").map((m) => ({ fio: fm.get(String(m.student)) || "?", status: m.status, note: m.note || "" })),
          }))
          .sort((a, b) => (a.date === b.date ? a.group.localeCompare(b.group, "ru", { numeric: true }) : a.date < b.date ? 1 : -1)),
      );
    }));

    /* ---- кабинет мастера: свои студенты в общежитии + отметка после отбоя ---- */
    app.get("/api/dorm/check", wrap(async (req, res) => {
      const scope = scopeOf(req);
      if (scope === undefined) return res.status(401).json({ error: "Войдите в кабинет" });
      const c = await cfg();
      const date = nightKey();
      const s = getSession(req);
      res.json({ who: s.role === "admin" ? "Администратор" : s.username || "Мастер", isAdmin: scope === null, date, lightsOut: c.lightsOut, statuses: STATUSES, ...(await extra.enrich(await snapshot(scope, date), date)) });
    }));

    app.post("/api/dorm/check", wrap(async (req, res) => {
      const scope = scopeOf(req);
      if (scope === undefined) return res.status(401).json({ error: "Войдите в кабинет" });
      const groupId = String(req.body.group || "");
      if (scope && !scope.includes(groupId)) return res.status(403).json({ error: "Это не ваша группа" });
      const s = getSession(req);
      let by = s.role === "admin" ? "Администратор" : s.username || "Мастер";
      if (s.curatorId) { const cur = await Curator.findById(s.curatorId).select("fullName").lean(); if (cur?.fullName) by = cur.fullName; }
      res.json({ ok: true, ...(await saveCheck({ groupId, marks: req.body.marks, by })) });
    }));
  }

  return { registerRoutes, schedule, remindTick, saveCheck, nightKey };
}

module.exports = { create, nightKey, floorOf, models: MODELS };
