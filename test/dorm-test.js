// Общежитие: комнаты, заселение, ответственные по ссылке, проверка после отбоя, напоминание. БД в памяти.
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
const sessionOf = (req) => { try { return JSON.parse(req.headers["x-test-session"]); } catch { return null; } };
const requireAdmin = (req, res, next) => (sessionOf(req)?.role === "admin" ? next() : res.status(403).json({ error: "Admin only" }));
const sent = [];
const dormMod = require("../dorm");
const dorm = dormMod.create({ Student, Group, notifyAdmins: async (m) => sent.push(m), getSession: sessionOf, publicUrl: "https://x" });
const app = express();
app.use(express.json());
dorm.registerRoutes(app, { requireAdmin });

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
  const g = await Group.create({ name: "АЭк-1-25" });
  const [a, b, c] = await Promise.all(["Айбашев Адилет", "Бектуров Баяман", "Осмонов Нурбек"].map((fio) => Student.create({ fio, group: g._id })));
  let room201, room305, token;

  await t("ночь до 08:00 относится к предыдущему вечеру", async () => {
    assert.equal(dormMod.nightKey(Date.parse("2026-12-03T22:30:00+06:00")), "2026-12-03");
    assert.equal(dormMod.nightKey(Date.parse("2026-12-04T01:10:00+06:00")), "2026-12-03");
    assert.equal(dormMod.nightKey(Date.parse("2026-12-04T09:00:00+06:00")), "2026-12-04");
  });
  await t("комнаты: только админ, диапазон, этаж по первой цифре, без дублей", async () => {
    assert.equal((await api(null, "POST", "/api/admin/dorm/rooms", { number: "201" })).status, 403);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { from: 201, to: 203, capacity: 2 })).data.added, 3);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "305" })).data.added, 1);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "201" })).data.skipped, 1);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { from: 298, to: 305 })).status, 400);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "12" })).status, 400);
    const d = (await api(ADMIN, "GET", "/api/admin/dorm")).data;
    room201 = d.rooms.find((r) => r.number === "201"); room305 = d.rooms.find((r) => r.number === "305");
    assert.equal(room201.floor, 2); assert.equal(room305.floor, 3); assert.equal(room201.capacity, 2);
  });
  await t("заселение, лимит мест, переселение, выселение", async () => {
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: a._id, roomId: room201.id })).status, 200);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: b._id, roomId: room201.id })).status, 200);
    const full = await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: c._id, roomId: room201.id });
    assert.equal(full.status, 400); assert.match(full.data.error, /заполнена/);
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: c._id, roomId: room305.id })).status, 200);
    const mv = await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: b._id, roomId: room305.id });
    assert.equal(mv.data.moved, true);
    const s = (await api(ADMIN, "GET", "/api/admin/dorm/students?q=Бек")).data;
    assert.equal(s[0].room, "305");
    assert.equal((await api(ADMIN, "DELETE", `/api/admin/dorm/rooms/${room305.id}`)).status, 400); // есть жильцы
    await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentId: b._id, roomId: room201.id }); // обратно
  });
  await t("ответственный: ссылка, видит только свои этажи", async () => {
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/keepers", { name: "Мастер Асан", floors: [] })).status, 400);
    const k = await api(ADMIN, "POST", "/api/admin/dorm/keepers", { name: "Мастер Асан", floors: [2] });
    token = k.data.link.split("t=")[1];
    assert.match(k.data.link, /^https:\/\/x\/dorm\/check\?t=[a-f0-9]{32}$/);
    assert.equal((await api(null, "GET", "/api/dorm/check?t=bad")).status, 403);
    const d = (await api(null, "GET", `/api/dorm/check?t=${token}`)).data;
    assert.equal(d.who, "Мастер Асан"); assert.deepEqual([...new Set(d.rooms.map((r) => r.floor))], [2]);
  });
  await t("проверка: сохраняется, чужой этаж нельзя, итог уходит админам", async () => {
    assert.equal((await api(null, "POST", `/api/dorm/check?t=${token}`, { floor: 3, marks: [{ student: c._id, status: "here" }] })).status, 403);
    const r = await api(null, "POST", `/api/dorm/check?t=${token}`, { floor: 2, marks: [
      { student: a._id, status: "here" }, { student: b._id, status: "absent", note: "ушёл к родственникам" }, { student: c._id, status: "here" } ] });
    assert.equal(r.status, 200); assert.equal(r.data.saved, 2); assert.equal(r.data.total, 2); // c живёт на 3 этаже — отброшен
    const msg = sent.at(-1);
    assert.match(msg, /2 этаж/); assert.match(msg, /на месте: 1 из 2/); assert.match(msg, /201 — Бектуров Баяман \(АЭк-1-25\) — ушёл к родственникам/);
    const d = (await api(ADMIN, "GET", "/api/admin/dorm")).data;
    const st = Object.fromEntries(d.rooms.flatMap((x) => x.residents).map((x) => [x.fio, x.status]));
    assert.deepEqual(st, { "Айбашев Адилет": "here", "Бектуров Баяман": "absent", "Осмонов Нурбек": null });
    assert.equal(d.checks[0].by, "Мастер Асан");
    // повторная отметка заменяет, а не дублирует
    await api(null, "POST", `/api/dorm/check?t=${token}`, { floor: 2, marks: [{ student: a._id, status: "here" }, { student: b._id, status: "here" }] });
    const h = (await api(ADMIN, "GET", `/api/admin/dorm/history?from=2000-01-01&to=2100-01-01`)).data;
    assert.equal(h.length, 1); assert.equal(h[0].here, 2);
  });
  await t("админ отмечает любой этаж без ссылки", async () => {
    const r = await api(ADMIN, "POST", "/api/dorm/check", { floor: 3, marks: [{ student: c._id, status: "sick", note: "медпункт" }] });
    assert.equal(r.status, 200); assert.match(sent.at(-1), /болеют: 1/);
  });
  await t("новая ссылка отключает старую", async () => {
    const k = (await api(ADMIN, "GET", "/api/admin/dorm")).data.keepers[0];
    await api(ADMIN, "PUT", `/api/admin/dorm/keepers/${k.id}`, { newLink: true });
    assert.equal((await api(null, "GET", `/api/dorm/check?t=${token}`)).status, 403);
  });
  await t("напоминание через 30 мин после отбоя о неотмеченных этажах", async () => {
    await api(ADMIN, "PUT", "/api/admin/dorm/config", { lightsOut: "22:00" });
    assert.equal(await dorm.remindTick(Date.parse("2026-12-05T22:10:00+06:00")), null); // не время
    const miss = await dorm.remindTick(Date.parse("2026-12-05T22:30:00+06:00"));
    assert.deepEqual(miss, [2, 3]);
    assert.match(sent.at(-1), /не отмечены этажи/); assert.match(sent.at(-1), /2 этаж — Мастер Асан/);
  });
  console.log(`\nИтог: ${passed} прошло, ${failed} упало`);
  srv.close(); process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
