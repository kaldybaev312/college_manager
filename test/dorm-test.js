// Общежитие: комнаты, заселение из списка группы, мастер отмечает своих студентов, напоминания. БД в памяти.
const Module = require("module");
const path = require("path");
const assert = require("assert/strict");
const fake = require("./fake-mongoose");
const origResolve = Module._resolveFilename;
Module._resolveFilename = function (req, ...rest) {
  return req === "mongoose" ? path.join(__dirname, "fake-mongoose.js") : origResolve.call(this, req, ...rest);
};
const express = require("express");
const { Schema } = fake;
const Group = fake.model("Group", new Schema({ name: String, kind: { type: String, default: "students" } }));
const Student = fake.model("Student", new Schema({ fio: String, group: Schema.Types.ObjectId }));
const Curator = fake.model("Curator", new Schema({ username: String, fullName: String, groups: [Schema.Types.ObjectId] }));
const sessionOf = (req) => { try { return JSON.parse(req.headers["x-test-session"]); } catch { return null; } };
const requireAdmin = (req, res, next) => (sessionOf(req)?.role === "admin" ? next() : res.status(403).json({ error: "Admin only" }));
const sent = [], toCur = [];
const dormMod = require("../dorm");
const dorm = dormMod.create({ Student, Group, Curator, notifyAdmins: async (m) => sent.push(m), notifyCurators: async (g, m) => toCur.push([String(g), m]), getSession: sessionOf, publicUrl: "https://x" });
const app = express();
app.use(express.json());
dorm.registerRoutes(app, { requireAdmin, requireAuth: (q, r, n) => n() });

let base, passed = 0, failed = 0;
const ADMIN = { role: "admin", username: "boss" };
async function api(who, method, url, body) {
  const h = { "content-type": "application/json" };
  if (who) h["x-test-session"] = JSON.stringify(who);
  const r = await fetch(base + url, { method, headers: h, body: method === "GET" ? undefined : JSON.stringify(body || {}) });
  return { status: r.status, data: await r.json().catch(() => ({})) };
}
const t = async (n, f) => { try { await f(); passed++; console.log("  ✓", n); } catch (e) { failed++; console.log("  ✗", n, "\n    ", e.stack.split("\n").slice(0, 3).join("\n     ")); } };

(async () => {
  const srv = app.listen(0); await new Promise((r) => srv.once("listening", r));
  base = `http://127.0.0.1:${srv.address().port}`;
  const g = await Group.create({ name: "WEB-6-25" }), g2 = await Group.create({ name: "АЭк-1-25" });
  await Group.create({ name: "Мастера", kind: "masters" });
  await Curator.create({ username: "ilim", fullName: "Илим", groups: [g._id] });
  await Curator.create({ username: "asan", fullName: "Асан", groups: [g2._id] });
  const ILIM = { role: "curator", username: "ilim", curatorId: String((await Curator.findOne({ username: "ilim" }).lean())._id), groupIds: [String(g._id)] };
  const [a, b, c] = await Promise.all(["Айбашев Адилет", "Бектуров Баяман", "Осмонов Нурбек"].map((fio) => Student.create({ fio, group: g._id })));
  const d2 = await Student.create({ fio: "Жумабаев Эмир", group: g2._id });
  let room201, room305;

  await t("ночь до 08:00 относится к предыдущему вечеру", async () => {
    assert.equal(dormMod.nightKey(Date.parse("2026-12-03T22:30:00+06:00")), "2026-12-03");
    assert.equal(dormMod.nightKey(Date.parse("2026-12-04T01:10:00+06:00")), "2026-12-03");
    assert.equal(dormMod.nightKey(Date.parse("2026-12-04T09:00:00+06:00")), "2026-12-04");
  });
  await t("комнаты: только админ, диапазон, этаж по первой цифре, без дублей", async () => {
    assert.equal((await api(ILIM, "POST", "/api/admin/dorm/rooms", { number: "201" })).status, 403);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { from: 201, to: 203, capacity: 2 })).data.added, 3);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "305" })).data.added, 1);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "201" })).data.skipped, 1);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { from: 298, to: 305 })).status, 400);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "12" })).status, 400);
    const d = (await api(ADMIN, "GET", "/api/admin/dorm")).data;
    room201 = d.rooms.find((r) => r.number === "201"); room305 = d.rooms.find((r) => r.number === "305");
    assert.equal(room201.floor, 2); assert.equal(room305.floor, 3); assert.equal(room201.capacity, 2);
  });
  await t("выбор из списка: группы с мастером, студенты группы с текущей комнатой", async () => {
    const gs = (await api(ADMIN, "GET", "/api/admin/dorm/groups")).data;
    assert.deepEqual(gs.map((x) => [x.name, x.master]), [["АЭк-1-25", "Асан"], ["WEB-6-25", "Илим"]]); // «Мастера» не студенты
    const st = (await api(ADMIN, "GET", `/api/admin/dorm/students?group=${g._id}`)).data;
    assert.deepEqual(st.map((x) => x.fio), ["Айбашев Адилет", "Бектуров Баяман", "Осмонов Нурбек"]);
  });
  await t("заселение нескольких сразу, лимит мест, переселение, выселение", async () => {
    const over = await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentIds: [a._id, b._id, c._id], roomId: room201.id });
    assert.equal(over.status, 400); assert.match(over.data.error, /свободно мест: 2, выбрано: 3/);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentIds: [a._id, b._id], roomId: room201.id })).data.added, 2);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentIds: [c._id, d2._id], roomId: room305.id })).data.added, 2);
    const mv = await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: b._id, roomId: room305.id });
    assert.equal(mv.data.moved, 1);
    const st = (await api(ADMIN, "GET", `/api/admin/dorm/students?group=${g._id}`)).data;
    assert.equal(st.find((x) => x.fio === "Бектуров Баяман").room, "305");
    assert.equal((await api(ADMIN, "DELETE", `/api/admin/dorm/rooms/${room305.id}`)).status, 400);
    await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: b._id, roomId: room201.id });
  });
  await t("кабинет мастера: видит только своих студентов и их комнаты", async () => {
    assert.equal((await api(null, "GET", "/api/dorm/check")).status, 401);
    const d = (await api(ILIM, "GET", "/api/dorm/check")).data;
    assert.deepEqual(d.groups.map((x) => [x.name, x.count, x.master]), [["WEB-6-25", 3, "Илим"]]);
    const all = d.rooms.flatMap((r) => r.residents.map((s) => `${r.number}:${s.fio}`)).sort();
    assert.deepEqual(all, ["201:Айбашев Адилет", "201:Бектуров Баяман", "305:Осмонов Нурбек"]);
  });
  await t("мастер отмечает свою группу, чужую нельзя, итог уходит админам", async () => {
    assert.equal((await api(ILIM, "POST", "/api/dorm/check", { group: String(g2._id), marks: [{ student: d2._id, status: "here" }] })).status, 403);
    const r = await api(ILIM, "POST", "/api/dorm/check", { group: String(g._id), marks: [
      { student: a._id, status: "here" }, { student: b._id, status: "absent", note: "ушёл к родственникам" }, { student: c._id, status: "here" }, { student: d2._id, status: "here" } ] });
    assert.equal(r.status, 200); assert.equal(r.data.saved, 3); assert.equal(r.data.total, 3); // чужой студент отброшен
    const msg = sent.at(-1);
    assert.match(msg, /группа WEB-6-25/); assert.match(msg, /Отметил: Илим/); assert.match(msg, /на месте: 2 из 3/);
    assert.match(msg, /Бектуров Баяман — комн\. 201 — ушёл к родственникам/);
    const d = (await api(ADMIN, "GET", "/api/admin/dorm")).data;
    const st = Object.fromEntries(d.rooms.flatMap((x) => x.residents).map((x) => [x.fio, x.status]));
    assert.deepEqual(st, { "Айбашев Адилет": "here", "Бектуров Баяман": "absent", "Осмонов Нурбек": "here", "Жумабаев Эмир": null });
    assert.equal(d.groups.find((x) => x.name === "WEB-6-25").checkedBy, "Илим");
    await api(ILIM, "POST", "/api/dorm/check", { group: String(g._id), marks: [{ student: a._id, status: "here" }, { student: b._id, status: "here" }, { student: c._id, status: "here" }] });
    const h = (await api(ADMIN, "GET", "/api/admin/dorm/history?from=2000-01-01&to=2100-01-01")).data;
    assert.equal(h.length, 1); assert.equal(h[0].here, 3); assert.equal(h[0].group, "WEB-6-25");
  });
  await t("админ может отметить любую группу", async () => {
    const r = await api(ADMIN, "POST", "/api/dorm/check", { group: String(g2._id), marks: [{ student: d2._id, status: "sick", note: "медпункт" }] });
    assert.equal(r.status, 200); assert.match(sent.at(-1), /болеют: 1/);
  });
  await t("отбой: напоминание мастерам; +30 мин: админам неотмеченные группы", async () => {
    await api(ADMIN, "PUT", "/api/admin/dorm/config", { lightsOut: "22:00" });
    assert.equal(await dorm.remindTick(Date.parse("2026-12-05T22:10:00+06:00")), null);
    const m1 = await dorm.remindTick(Date.parse("2026-12-05T22:00:00+06:00"));
    assert.deepEqual(m1.groups.sort(), ["WEB-6-25", "АЭк-1-25"]);
    const toIlim = toCur.find(([gid]) => gid === String(g._id));
    assert.match(toIlim[1], /группа WEB-6-25, проживает 3/); assert.match(toIlim[1], /https:\/\/x\/dorm\/check/);
    const m2 = await dorm.remindTick(Date.parse("2026-12-05T22:30:00+06:00"));
    assert.equal(m2.stage, "admins");
    assert.match(sent.at(-1), /не отмечены группы/); assert.match(sent.at(-1), /WEB-6-25 — Илим \(3 чел\.\)/);
  });
  console.log(`\nИтог: ${passed} прошло, ${failed} упало`);
  srv.close(); process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
