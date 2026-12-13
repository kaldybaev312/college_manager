// API посещаемости для «Кундолук+». БД в памяти.
const Module = require("module");
const path = require("path");
const assert = require("assert/strict");
const fake = require("./fake-mongoose");
const origResolve = Module._resolveFilename;
Module._resolveFilename = function (req, ...rest) {
  return req === "mongoose" ? path.join(__dirname, "fake-mongoose.js") : origResolve.call(this, req, ...rest);
};
const express = require("express");
const crypto = require("crypto");
const { Schema } = fake;
const att = require("../attendance-utils");
const Group = fake.model("Group", new Schema({ name: String, kind: String, saturday: Boolean }));
const Student = fake.model("Student", new Schema({ fio: String, inn: String, group: Schema.Types.ObjectId, attendance: [], skudDaily: [] }));
const reasons = new Map();
const absence = { reasonsIndex: async () => reasons };
const safeEq = (a, b) => { const x = Buffer.from(String(a)), y = Buffer.from(String(b)); return x.length === y.length && crypto.timingSafeEqual(x, y); };

const mk = (apiKey) => {
  const app = express();
  require("../kundoluk-api")(app, { Student, Group, absence, att, getTodayKey: () => "2026-12-10", safeEq, apiKey });
  return app;
};
let passed = 0, failed = 0;
const t = async (n, f) => { try { await f(); passed++; console.log("  ✓", n); } catch (e) { failed++; console.log("  ✗", n, "\n    ", e.stack.split("\n").slice(0, 3).join("\n     ")); } };
const listen = async (app) => { const s = app.listen(0); await new Promise((r) => s.once("listening", r)); return s; };

(async () => {
  console.log("kundoluk-api");
  const srv = await listen(mk("secret-key")), off = await listen(mk(""));
  const base = `http://127.0.0.1:${srv.address().port}`;
  const get = (p, key = "secret-key", b = base) => fetch(b + p, { headers: key ? { "x-api-key": key } : {} }).then(async (r) => ({ status: r.status, data: await r.json() }));
  const g = await Group.create({ name: "WEB-26", kind: "students", saturday: false });
  await Group.create({ name: "Учителя", kind: "teachers" });
  const a = await Student.create({ fio: "Акимов Нуртилек", inn: "12345678901234", group: g._id,
    skudDaily: [{ date: "2026-12-08", present: true, firstIn: "2026-12-08T02:10:00.000Z", lastOut: "2026-12-08T05:40:00.000Z", inCount: 1, outCount: 1 }] });
  const b = await Student.create({ fio: "Ашимов Ырыскелди", inn: "22345678901234", group: g._id, skudDaily: [] });
  reasons.set(`${b._id}|2026-12-09`, { label: "Болезнь", excused: true, confirmed: true });

  await t("без ключа в окружении — выключено (503)", async () => {
    assert.equal((await get("/api/integration/groups", "x", `http://127.0.0.1:${off.address().port}`)).status, 503);
  });
  await t("неверный или пустой ключ — 403", async () => {
    assert.equal((await get("/api/integration/groups", "wrong")).status, 403);
    assert.equal((await get("/api/integration/groups", "")).status, 403);
  });
  await t("группы: только студенческие", async () => {
    const r = await get("/api/integration/groups");
    assert.equal(r.status, 200);
    assert.deepEqual(r.data.map((x) => x.name), ["WEB-26"]);
  });
  await t("посещаемость: был/не был, время, причина; без ИНН; выходные и будущее не отдаются", async () => {
    const r = await get(`/api/integration/attendance?group=${g._id}&from=2026-12-07&to=2026-12-20`);
    assert.equal(r.status, 200);
    const A = r.data.students.find((s) => s.fio.startsWith("Акимов")), B = r.data.students.find((s) => s.fio.startsWith("Ашимов"));
    assert.deepEqual(A.days["2026-12-08"], { p: true, in: "08:10", out: "11:40" });
    assert.deepEqual(A.days["2026-12-09"], { p: false });
    assert.deepEqual(B.days["2026-12-09"], { p: false, reason: { label: "Болезнь", excused: true } });
    assert.equal(A.days["2026-12-12"], undefined); // суббота
    assert.equal(A.days["2026-12-11"], undefined); // будущее (сегодня 10.12)
    assert.ok(!JSON.stringify(r.data).includes("12345678901234"));
  });
  await t("проверки: период, группа", async () => {
    assert.equal((await get(`/api/integration/attendance?group=${g._id}&from=2026-12-10&to=2026-12-01`)).status, 400);
    assert.equal((await get(`/api/integration/attendance?group=${g._id}&from=2025-01-01&to=2026-12-01`)).status, 400);
    assert.equal((await get(`/api/integration/attendance?group=000000000000000000000000&from=2026-12-01&to=2026-12-02`)).status, 404);
    assert.equal((await get(`/api/integration/attendance?group=bad&from=2026-12-01&to=2026-12-02`)).status, 404);
  });
  srv.close(); off.close();
  console.log(`  ${passed} passed, ${failed} failed`);
  process.exit(failed ? 1 : 0);
})();
