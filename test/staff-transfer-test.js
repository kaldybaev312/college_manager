// Категории сотрудников и перевод между ними (staff-attendance.js). БД — в памяти.  Запуск: npm test
const Module = require("module");
const path = require("path");
const assert = require("assert/strict");

const fake = require("./fake-mongoose");
const origResolve = Module._resolveFilename;
Module._resolveFilename = function (req, ...rest) {
  return req === "mongoose" ? path.join(__dirname, "fake-mongoose.js") : origResolve.call(this, req, ...rest);
};
const { Schema } = fake;
const Group = fake.model("Group", new Schema({ name: String, shiftStart: { type: String, default: "08:00" }, kind: { type: String, default: "students" }, saturday: { type: Boolean, default: false } }));
const Student = fake.model("Student", new Schema({ fio: String, inn: String, lyceumId: String, position: String, group: Schema.Types.ObjectId, attendance: [], skudDaily: [] }));
const TgSub = fake.model("TgSub", new Schema({ chatId: String, role: String }));
const absence = require("../absence");
const { createStaffAttendance, StaffTransfer } = require("../staff-attendance");

// Декабрь 2026: 1-е — вторник
const D1 = "2026-12-01", D2 = "2026-12-02", D3 = "2026-12-03", D4 = "2026-12-04";
const iso = (d, t) => new Date(`${d}T${t}:00+06:00`).toISOString();
const day = (d, tin, tout) => ({ date: d, present: true, firstIn: iso(d, tin), lastIn: iso(d, tin), lastOut: iso(d, tout), inCount: 1, outCount: 1 });

// Маршруты без express: запоминаем обработчики и вызываем их напрямую
function fakeApp() {
  const routes = [];
  const add = (method) => (p, ...h) => routes.push({ method, re: new RegExp("^" + p.replace(/:(\w+)/g, "(?<$1>[^/]+)") + "$"), h });
  const app = { get: add("GET"), post: add("POST"), delete: add("DELETE") };
  app.call = async (method, url, body, role = "admin") => {
    const [p, qs] = url.split("?");
    const r = routes.find((x) => x.method === method && x.re.test(p));
    if (!r) return { status: 404 };
    const req = { params: { ...p.match(r.re).groups }, query: Object.fromEntries(new URLSearchParams(qs || "")), body, headers: {}, auth: { username: "admin", role } };
    const res = { code: 200, status(c) { this.code = c; return this; }, json(d) { this.body = d; return this; }, setHeader() {}, send() {}, sendFile() {} };
    for (const fn of r.h) {
      let next = false;
      await fn(req, res, () => (next = true));
      if (!next) break;
    }
    return { status: res.code, data: res.body };
  };
  return app;
}

let passed = 0, failed = 0;
async function t(name, fn) {
  try { await fn(); passed++; console.log("  ✓", name); } catch (e) { failed++; console.log("  ✗", name, "\n    ", e.message); }
}

(async () => {
  const gT = await Group.create({ name: "Преподаватели", kind: "teachers" });
  const gM = await Group.create({ name: "Мастера", kind: "masters" });
  const gS = await Group.create({ name: "ИТ-21" });
  const ma = await Student.create({ fio: "Асанов Мирлан Бакытович", lyceumId: "8000001", group: gM._id, skudDaily: [day(D1, "08:00", "17:00"), day(D2, "08:30", "16:00"), day(D3, "09:00", "18:00")] });
  const te = await Student.create({ fio: "Иванова Айгуль Асановна", lyceumId: "7000001", group: gT._id, skudDaily: [day(D1, "08:00", "14:00")] });
  const st = await Student.create({ fio: "Студент Студентов", group: gS._id });
  await absence.createReason({ student: ma, body: { type: "sick", dateFrom: D4, dateTo: D4 }, source: "admin" });

  const today = D4;
  const staff = createStaffAttendance({ Group, Student, TgSub, getTodayKey: () => today, getBishkekMinutes: () => 600 });
  const audit = [];
  const app = fakeApp();
  staff.registerRoutes(app, {
    requireAdmin: (req, res, next) => (req.auth.role === "admin" ? next() : res.status(403).json({ error: "Admin only" })),
    requireAuth: (_req, _res, next) => next(),
    safeEq: (a, b) => a === b,
    contentDisposition: (n) => n,
    audit: async (_req, ...a) => audit.push(a),
  });

  console.log("Перевод:");
  await t("только администратор", async () => {
    assert.equal((await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "admin" }, "curator")).status, 403);
  });
  await t("проверки: категория, та же категория, студент, дата в будущем", async () => {
    assert.equal((await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "guests" })).status, 400);
    assert.equal((await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "masters" })).status, 400);
    assert.equal((await app.call("POST", `/api/admin/staff/${st._id}/transfer`, { to: "admin" })).status, 400);
    assert.equal((await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "admin", date: "2026-12-10" })).status, 400);
    assert.equal((await app.call("POST", `/api/admin/staff/000000000000000000000000/transfer`, { to: "admin" })).status, 404);
  });
  await t("мастер → администрация со 2-го числа: группа создаётся, причины переезжают, пишется в журнал", async () => {
    const r = await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "admin", date: D2, note: "приказ №12" });
    assert.equal(r.status, 200, JSON.stringify(r.data));
    assert.deepEqual([r.data.from, r.data.to, r.data.date], ["Мастера", "Администрация", D2]);
    const gA = await Group.findOne({ kind: "admin" }).lean();
    assert.equal(gA.name, "Администрация");
    const p = await Student.findById(ma._id).lean();
    assert.equal(String(p.group), String(gA._id));
    assert.equal(p.skudDaily.length, 3, "история посещаемости на месте");
    assert.equal(p.lyceumId, "8000001", "номер на терминалах не меняется");
    const rs = await absence.AbsenceReason.find({ student: ma._id }).lean();
    assert.ok(rs.length && rs.every((x) => String(x.group) === String(gA._id)));
    assert.deepEqual(audit.at(-1), ["staff_transfer", "Асанов Мирлан Бакытович", "Мастера → Администрация с 2026-12-02"]);
  });
  await t("новый перевод не может быть раньше прошлого", async () => {
    const r = await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "teachers", date: D1 });
    assert.equal(r.status, 400);
  });

  console.log("День и табель с учётом даты перевода:");
  await t("день до перевода — среди мастеров, после — в администрации", async () => {
    const d1 = await staff.day(D1), d3 = await staff.day(D3);
    assert.ok(d1.masters.some((x) => x.id === String(ma._id)) && !d1.admins.some((x) => x.id === String(ma._id)));
    assert.ok(d3.admins.some((x) => x.id === String(ma._id)) && !d3.masters.some((x) => x.id === String(ma._id)));
  });
  await t("табель: 1-е число в «Мастерах», 2–4 — в «Администрации», с отметкой о переводе", async () => {
    const m = await staff.month("2026-12");
    const mr = m.masters.find((x) => x.id === String(ma._id)), ar = m.admins.find((x) => x.id === String(ma._id));
    assert.deepEqual(mr.days.map((d) => d.date), [D1]);
    assert.deepEqual(ar.days.map((d) => d.date), [D2, D3, D4]);
    assert.equal(mr.totals.present, 1);
    assert.deepEqual([ar.totals.present, ar.totals.excused], [2, 1]);
    assert.deepEqual(ar.moves, [{ date: D2, from: "Мастера", to: "Администрация" }]);
    assert.ok(m.teachers.some((x) => x.id === String(te._id)));
    assert.ok(Buffer.isBuffer(staff.monthWorkbook(m)));
  });

  console.log("Состав, должность, история, отмена:");
  await t("состав по категориям и должность", async () => {
    assert.equal((await app.call("POST", `/api/admin/staff/${ma._id}/position`, { position: "  Заместитель   директора по УПР " })).status, 200);
    const r = (await app.call("GET", "/api/admin/staff/roster")).data;
    assert.deepEqual(r.counts, { teachers: 1, masters: 0, admin: 1 });
    const p = r.people.find((x) => x.id === String(ma._id));
    assert.deepEqual([p.kind, p.label, p.position, p.since, p.prev], ["admin", "Администрация", "Заместитель директора по УПР", D2, "Мастера"]);
    assert.equal(p.today.status, "excused");
    assert.equal((await app.call("POST", `/api/admin/staff/${st._id}/position`, { position: "x" })).status, 400);
  });
  await t("история переводов и отмена только последнего", async () => {
    await app.call("POST", `/api/admin/staff/${ma._id}/transfer`, { to: "teachers", date: D3 });
    const h = (await app.call("GET", "/api/admin/staff/transfers")).data;
    assert.equal(h.length, 2);
    const [last, first] = h;
    assert.deepEqual([last.to, last.canUndo, first.canUndo], ["Преподаватели", true, false]);
    assert.equal((await app.call("DELETE", `/api/admin/staff/transfers/${first.id}`)).status, 400);
    const u = await app.call("DELETE", `/api/admin/staff/transfers/${last.id}`);
    assert.equal(u.status, 200, JSON.stringify(u.data));
    const g = await Group.findById((await Student.findById(ma._id).lean()).group).lean();
    assert.equal(g.kind, "admin");
    assert.equal(await StaffTransfer.countDocuments({ student: ma._id }), 1);
  });

  console.log(`\nИтог: ${passed} прошло, ${failed} упало`);
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
