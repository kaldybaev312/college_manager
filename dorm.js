// Общежитие: карта этажей и комнат, кто где живёт, вечерняя проверка после отбоя.
//   Комнаты: номер 2xx → 2 этаж, 3xx → 3 этаж, 4xx → 4 этаж (этаж = первая цифра номера).
//   Ответственные (мастера/воспитатели) получают личную ссылку на проверку своих этажей — без логина.
//   Отметка: ✅ на месте, ❌ отсутствует, 🏠 отпущен (домой/по заявлению), 🤒 болеет / в медпункте.
//   После сохранения админам уходит итог в Telegram; если этаж не отмечен через 30 мин после отбоя — напоминание.
const path = require("path");
const crypto = require("crypto");
const cron = require("node-cron");
const mongoose = require("mongoose");

const { Schema } = mongoose;
const model = (name, schema) => mongoose.models[name] || mongoose.model(name, schema);
const opts = { timestamps: true, versionKey: false };

const DormRoom = model("DormRoom", new Schema({ number: { type: String, unique: true }, floor: { type: Number, index: true }, capacity: { type: Number, default: 4 }, note: String }, opts));
const DormResident = model("DormResident", new Schema({ student: { type: Schema.Types.ObjectId, unique: true }, room: { type: Schema.Types.ObjectId, index: true }, bed: Number }, opts));
const DormKeeper = model("DormKeeper", new Schema({ name: String, phone: String, floors: [Number], token: { type: String, index: true } }, opts));
const DormCheck = model(
  "DormCheck",
  new Schema(
    {
      date: { type: String, index: true }, // дата вечера проверки (ночь после 00:00 относится к предыдущему дню)
      floor: Number,
      by: String,
      at: Date,
      marks: [{ student: Schema.Types.ObjectId, status: String, note: String, _id: false }],
    },
    opts,
  ),
);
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

function create({ Student, Group, notifyAdmins, getSession, publicUrl }) {
  const cfg = async () => (await DormConfig.findById("cfg").lean()) || { lightsOut: "22:00", floors: [2, 3, 4] };

  // Полная картина: комнаты с жильцами (+ отметка за ночь, если есть)
  async function snapshot(floors, date) {
    const q = floors ? { floor: { $in: floors } } : {};
    const rooms = await DormRoom.find(q).lean();
    rooms.sort((a, b) => String(a.number).localeCompare(String(b.number), "ru", { numeric: true }));
    const res = await DormResident.find({ room: { $in: rooms.map((r) => r._id) } }).lean();
    const studs = await Student.find({ _id: { $in: res.map((r) => r.student) } }).select("fio group").lean();
    const groups = await Group.find({ _id: { $in: [...new Set(studs.map((s) => String(s.group)))] } }).select("name").lean();
    const gName = new Map(groups.map((g) => [String(g._id), g.name]));
    const sMap = new Map(studs.map((s) => [String(s._id), s]));
    const checks = date ? await DormCheck.find({ date, ...(floors ? { floor: { $in: floors } } : {}) }).lean() : [];
    const mark = new Map();
    for (const c of checks) for (const m of c.marks) mark.set(String(m.student), m);
    return {
      rooms: rooms.map((r) => ({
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
            return { id: String(s._id), fio: s.fio, group: gName.get(String(s.group)) || "", status: m?.status || null, note: m?.note || "" };
          })
          .sort((a, b) => a.fio.localeCompare(b.fio, "ru")),
      })),
      checks: checks.map((c) => ({ floor: c.floor, by: c.by, at: c.at })),
    };
  }

  // Сводка проверки этажа для Telegram
  function checkText(floor, by, rows, date) {
    const cnt = { here: 0, absent: 0, leave: 0, sick: 0, none: 0 };
    for (const r of rows) cnt[r.status || "none"]++;
    const list = (st) => rows.filter((r) => r.status === st).map((r) => `  • ${r.room} — ${r.fio}${r.group ? ` (${r.group})` : ""}${r.note ? ` — ${r.note}` : ""}`);
    const t = [`🛏 Общежитие, ${floor} этаж — проверка ${date.slice(8)}.${date.slice(5, 7)}`, `Отметил: ${by}`, `✅ на месте: ${cnt.here} из ${rows.length}`];
    if (cnt.absent) t.push(`❌ отсутствуют: ${cnt.absent}`, ...list("absent"));
    if (cnt.leave) t.push(`🏠 отпущены: ${cnt.leave}`, ...list("leave"));
    if (cnt.sick) t.push(`🤒 болеют: ${cnt.sick}`, ...list("sick"));
    if (cnt.none) t.push(`⚪ не отмечены: ${cnt.none}`);
    return t.join("\n");
  }

  async function saveCheck({ floor, marks, by }) {
    const date = nightKey();
    const snap = await snapshot([floor], null);
    const allowed = new Map();
    for (const r of snap.rooms) for (const s of r.residents) allowed.set(s.id, { ...s, room: r.number });
    const clean = [];
    for (const m of Array.isArray(marks) ? marks : []) {
      const s = allowed.get(String(m.student));
      if (!s || !STATUSES[m.status]) continue;
      clean.push({ student: s.id, status: m.status, note: String(m.note || "").slice(0, 120) });
    }
    if (!clean.length) throw new Error("Нет отметок");
    await DormCheck.findOneAndUpdate({ date, floor }, { $set: { by, at: new Date(), marks: clean } }, { upsert: true });
    const byId = new Map(clean.map((m) => [String(m.student), m]));
    const rows = [...allowed.values()].map((s) => ({ ...s, status: byId.get(s.id)?.status || null, note: byId.get(s.id)?.note || "" }));
    await notifyAdmins(checkText(floor, by, rows, date)).catch(() => {});
    return { date, saved: clean.length, total: allowed.size };
  }

  // Напоминание: этаж с жильцами не отмечен через 30 минут после отбоя
  async function remindTick(now = Date.now()) {
    const c = await cfg();
    const [h, m] = c.lightsOut.split(":").map(Number);
    const local = new Date(now + 6 * 3600e3);
    const cur = local.getUTCHours() * 60 + local.getUTCMinutes();
    if (cur !== h * 60 + m + 30) return null;
    const date = nightKey(now);
    const snap = await snapshot(null, date);
    const done = new Set(snap.checks.map((x) => x.floor));
    const miss = [...new Set(snap.rooms.filter((r) => r.residents.length).map((r) => r.floor))].filter((f) => !done.has(f)).sort();
    if (!miss.length) return [];
    const keepers = await DormKeeper.find({}).lean();
    const who = (f) => keepers.filter((k) => k.floors.includes(f)).map((k) => k.name).join(", ") || "ответственный не назначен";
    await notifyAdmins(`⚠️ Общежитие: после отбоя (${c.lightsOut}) не отмечены этажи:\n${miss.map((f) => `  • ${f} этаж — ${who(f)}`).join("\n")}`).catch(() => {});
    return miss;
  }

  function schedule() {
    cron.schedule("* 19-23,0-2 * * *", () => remindTick().catch((e) => console.error("dorm remind:", e.message)), { timezone: "Asia/Bishkek" });
  }

  function registerRoutes(app, { requireAdmin }) {
    const wrap = (fn) => (req, res) => Promise.resolve(fn(req, res)).catch((e) => res.status(e.status || 400).json({ error: e.message }));
    const isAdmin = (req) => getSession(req)?.role === "admin";
    const keeperOf = async (req) => {
      const t = String(req.query.t || req.headers["x-dorm-token"] || "");
      if (!/^[a-f0-9]{32}$/.test(t)) return null;
      return DormKeeper.findOne({ token: t }).lean();
    };
    const link = (k) => `${publicUrl || ""}/dorm/check?t=${k.token}`;

    /* ---- страницы ---- */
    app.get("/dorm", requireAdmin, (_req, res) => res.sendFile(path.join(__dirname, "views", "dorm.html")));
    app.get("/dorm/check", (_req, res) => res.sendFile(path.join(__dirname, "views", "dorm-check.html")));

    /* ---- админ: карта ---- */
    app.get("/api/admin/dorm", requireAdmin, wrap(async (req, res) => {
      const date = /^\d{4}-\d{2}-\d{2}$/.test(String(req.query.date || "")) ? req.query.date : nightKey();
      const snap = await snapshot(null, date);
      const keepers = (await DormKeeper.find({}).lean()).map((k) => ({ id: String(k._id), name: k.name, phone: k.phone || "", floors: k.floors, link: link(k) }));
      res.json({ cfg: await cfg(), date, today: nightKey(), ...snap, keepers, statuses: STATUSES });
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

    // Поиск студентов для заселения
    app.get("/api/admin/dorm/students", requireAdmin, wrap(async (req, res) => {
      const q = String(req.query.q || "").trim();
      if (q.length < 2) return res.json([]);
      const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
      const studs = await Student.find({ fio: re }).select("fio group").limit(20).lean();
      const groups = await Group.find({ _id: { $in: studs.map((s) => s.group) } }).select("name kind").lean();
      const gm = new Map(groups.map((g) => [String(g._id), g]));
      const res2 = await DormResident.find({ student: { $in: studs.map((s) => s._id) } }).lean();
      const rooms = await DormRoom.find({ _id: { $in: res2.map((r) => r.room) } }).select("number").lean();
      const rm = new Map(rooms.map((r) => [String(r._id), r.number]));
      const where = new Map(res2.map((r) => [String(r.student), rm.get(String(r.room))]));
      res.json(
        studs
          .filter((s) => { const g = gm.get(String(s.group)); return !g || !g.kind || g.kind === "students"; })
          .map((s) => ({ id: String(s._id), fio: s.fio, group: gm.get(String(s.group))?.name || "", room: where.get(String(s._id)) || null })),
      );
    }));

    // Заселить / переселить
    app.post("/api/admin/dorm/residents", requireAdmin, wrap(async (req, res) => {
      const room = await DormRoom.findById(req.body.roomId).lean();
      if (!room) throw new Error("Комната не найдена");
      const st = await Student.findById(req.body.studentId).select("fio").lean();
      if (!st) throw new Error("Студент не найден");
      const cur = await DormResident.findOne({ student: st._id }).lean();
      if (cur && String(cur.room) === String(room._id)) throw new Error("Уже живёт в этой комнате");
      const n = await DormResident.countDocuments({ room: room._id });
      if (n >= room.capacity) throw new Error(`Комната ${room.number} заполнена (${n} из ${room.capacity})`);
      if (cur) await DormResident.updateOne({ _id: cur._id }, { $set: { room: room._id } });
      else await DormResident.create({ student: st._id, room: room._id });
      res.json({ ok: true, moved: !!cur });
    }));

    app.delete("/api/admin/dorm/residents/:studentId", requireAdmin, wrap(async (req, res) => {
      await DormResident.deleteOne({ student: req.params.studentId });
      res.json({ ok: true });
    }));

    // Ответственные
    app.post("/api/admin/dorm/keepers", requireAdmin, wrap(async (req, res) => {
      const name = String(req.body.name || "").trim().slice(0, 80);
      const floors = (Array.isArray(req.body.floors) ? req.body.floors : []).map(Number).filter((f) => f >= 1 && f <= 9);
      if (!name) throw new Error("Укажите ФИО");
      if (!floors.length) throw new Error("Выберите этаж");
      const k = await DormKeeper.create({ name, phone: String(req.body.phone || "").slice(0, 30), floors, token: crypto.randomBytes(16).toString("hex") });
      res.json({ ok: true, link: link(k) });
    }));
    app.put("/api/admin/dorm/keepers/:id", requireAdmin, wrap(async (req, res) => {
      const set = {};
      if (req.body.floors) set.floors = req.body.floors.map(Number).filter((f) => f >= 1 && f <= 9);
      if (req.body.newLink) set.token = crypto.randomBytes(16).toString("hex");
      await DormKeeper.updateOne({ _id: req.params.id }, { $set: set });
      res.json({ ok: true });
    }));
    app.delete("/api/admin/dorm/keepers/:id", requireAdmin, wrap(async (req, res) => {
      await DormKeeper.deleteOne({ _id: req.params.id });
      res.json({ ok: true });
    }));

    // История проверок за период (для отчёта)
    app.get("/api/admin/dorm/history", requireAdmin, wrap(async (req, res) => {
      const from = String(req.query.from || ""), to = String(req.query.to || "");
      const checks = await DormCheck.find({ date: { $gte: from, $lte: to } }).sort({ date: -1, floor: 1 }).lean();
      const ids = [...new Set(checks.flatMap((c) => c.marks.filter((m) => m.status !== "here").map((m) => String(m.student))))];
      const studs = await Student.find({ _id: { $in: ids } }).select("fio").lean();
      const fm = new Map(studs.map((s) => [String(s._id), s.fio]));
      res.json(
        checks.map((c) => ({
          date: c.date, floor: c.floor, by: c.by, at: c.at,
          total: c.marks.length,
          here: c.marks.filter((m) => m.status === "here").length,
          away: c.marks.filter((m) => m.status !== "here").map((m) => ({ fio: fm.get(String(m.student)) || "?", status: m.status, note: m.note || "" })),
        })),
      );
    }));

    /* ---- проверка после отбоя (ответственный по ссылке или админ) ---- */
    app.get("/api/dorm/check", wrap(async (req, res) => {
      const k = await keeperOf(req);
      if (!k && !isAdmin(req)) return res.status(403).json({ error: "Ссылка недействительна. Попросите новую у администратора." });
      const c = await cfg();
      const floors = k ? k.floors : c.floors;
      const date = nightKey();
      res.json({ who: k ? k.name : "Администратор", floors, date, lightsOut: c.lightsOut, statuses: STATUSES, ...(await snapshot(floors, date)) });
    }));

    app.post("/api/dorm/check", wrap(async (req, res) => {
      const k = await keeperOf(req);
      if (!k && !isAdmin(req)) return res.status(403).json({ error: "Ссылка недействительна" });
      const floor = Number(req.body.floor);
      if (k && !k.floors.includes(floor)) return res.status(403).json({ error: "Это не ваш этаж" });
      res.json({ ok: true, ...(await saveCheck({ floor, marks: req.body.marks, by: k ? k.name : getSession(req)?.username || "Администратор" })) });
    }));
  }

  return { registerRoutes, schedule, remindTick, saveCheck, nightKey };
}

module.exports = { create, nightKey, floorOf, models: { DormRoom, DormResident, DormKeeper, DormCheck, DormConfig } };
