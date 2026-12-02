// Отчёт «первый вход / последний выход» за выбранные даты. БД в памяти.
const Module = require("module");
const path = require("path");
const assert = require("assert/strict");
const fake = require("./fake-mongoose");
const origResolve = Module._resolveFilename;
Module._resolveFilename = function (req, ...rest) {
  return req === "mongoose" ? path.join(__dirname, "fake-mongoose.js") : origResolve.call(this, req, ...rest);
};
const express = require("express");
const ExcelJS = require("exceljs");
const { Schema } = fake;
const Group = fake.model("Group", new Schema({ name: String, duration: String, shiftStart: { type: String, default: "08:00" }, kind: { type: String, default: "students" }, saturday: { type: Boolean, default: false } }));
const Student = fake.model("Student", new Schema({ fio: String, inn: String, group: Schema.Types.ObjectId, attendance: [], skudDaily: [] }));
const absence = require("../absence");
const att = require("../attendance-utils");
const sessionOf = (req) => { try { return JSON.parse(req.headers["x-test-session"]); } catch { return null; } };
const requireAuth = (req, res, next) => (sessionOf(req)?.role ? next() : res.status(401).send("auth"));
const getAccessibleGroupIds = (req) => { const s = sessionOf(req); return s.role === "admin" ? null : s.groupIds; };
const app = express();
require("../range-report").create({ Group, Student, absence, att, getTodayKey: () => "2026-11-27", getAccessibleGroupIds })
  .registerRoutes(app, { requireAuth, contentDisposition: (n) => `attachment; filename="${n}"` });

let base, passed = 0, failed = 0;
const get = async (who, url) => {
  const r = await fetch(base + url, { headers: who ? { "x-test-session": JSON.stringify(who) } : {} });
  return { status: r.status, buf: Buffer.from(await r.arrayBuffer()) };
};
const t = async (n, f) => { try { await f(); passed++; console.log("  ✓", n); } catch (e) { failed++; console.log("  ✗", n, "\n    ", e.stack.split("\n").slice(0, 3).join("\n     ")); } };
const ADMIN = { role: "admin" };
const iso = (d, hm) => new Date(`${d}T${hm}:00+06:00`).toISOString();

(async () => {
  const srv = app.listen(0); await new Promise((r) => srv.once("listening", r));
  base = `http://127.0.0.1:${srv.address().port}`;
  const g1 = await Group.create({ name: "АЭк-1-25", duration: "2 года" });
  const g2 = await Group.create({ name: "П-7-26", duration: "2 года" });
  await Group.create({ name: "Преподаватели", kind: "teachers" });
  const a = await Student.create({ fio: "Айбашев Адилет", inn: "22210200900870", group: g1._id, skudDaily: [
    { date: "2026-11-23", present: true, firstIn: iso("2026-11-23", "07:55"), lastIn: iso("2026-11-23", "07:55"), lastOut: iso("2026-11-23", "14:10") },
    { date: "2026-11-24", present: true, firstIn: iso("2026-11-24", "08:20"), lastIn: iso("2026-11-24", "12:00") },
  ] });
  await Student.create({ fio: "Бекова Бека", group: g2._id });
  await absence.AbsenceReason.create({ student: a._id, group: g1._id, type: "sick", dateFrom: "2026-11-25", dateTo: "2026-11-25", excused: true, confirmed: true });

  await t("проверки дат и доступа", async () => {
    assert.equal((await get(null, "/api/admin/range-report?from=2026-11-23&to=2026-11-27")).status, 401);
    assert.equal((await get(ADMIN, "/api/admin/range-report?from=bad&to=2026-11-27")).status, 400);
    assert.equal((await get(ADMIN, "/api/admin/range-report?from=2026-11-27&to=2026-11-23")).status, 400);
    assert.equal((await get(ADMIN, "/api/admin/range-report?from=2026-01-01&to=2026-11-27")).status, 400);
    const cur = { role: "curator", groupIds: [String(g2._id)] };
    assert.equal((await get(cur, "/api/admin/range-report?from=2026-11-23&to=2026-11-27&scope=all")).status, 403);
    assert.equal((await get(cur, `/api/admin/range-report?from=2026-11-23&to=2026-11-27&scope=group:${g1._id}`)).status, 403);
    assert.equal((await get(cur, `/api/admin/range-report?from=2026-11-23&to=2026-11-27&scope=group:${g2._id}`)).status, 200);
  });
  await t("отчёт: строки по дням, вход/выход, опоздание, причины, итоги", async () => {
    const r = await get(ADMIN, `/api/admin/range-report?from=2026-11-22&to=2026-11-30&scope=group:${g1._id}`);
    assert.equal(r.status, 200);
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(r.buf);
    const ws = wb.getWorksheet("Отчёт");
    const rows = []; ws.eachRow((row, i) => { if (i >= 5 && typeof row.getCell(1).value === "number") rows.push(row.values.slice(1)); });
    assert.equal(rows.length, 5); // пн–пт, вс 22-го пропущено, 28–30 — будущее
    assert.deepEqual(rows[0].slice(1, 12), ["22210200900870", "Айбашев Адилет", "АЭк-1-25", "23.11.2026", "Пн", "08:00", "07:55", "14:10", "6:15", "-", "Был"]);
    assert.deepEqual(rows[1].slice(7, 12), ["08:20", "12:00", "3:40", 20, "Опоздал"]);
    assert.equal(rows[2][11], "Б — Болезнь");
    assert.equal(rows[3][11], "Н — без причины");
    const s = wb.getWorksheet("Итоги").getRow(5).values.slice(1);
    assert.deepEqual(s, [1, "Айбашев Адилет", "АЭк-1-25", 5, 2, 1, 2, 1, 20, "40%"]);
  });
  await t("все группы и курс", async () => {
    const all = await get(ADMIN, "/api/admin/range-report?from=2026-11-23&to=2026-11-23&scope=all");
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(all.buf);
    assert.equal(wb.getWorksheet("Итоги").getRow(6).getCell(2).value, "Бекова Бека");
    const c = await get(ADMIN, `/api/admin/range-report?from=2026-11-23&to=2026-11-23&scope=${encodeURIComponent("course:1 курс")}`);
    const wb2 = new ExcelJS.Workbook(); await wb2.xlsx.load(c.buf);
    assert.equal(wb2.getWorksheet("Итоги").getRow(5).getCell(2).value, "Бекова Бека");
    assert.notEqual(wb2.getWorksheet("Итоги").getRow(6).getCell(2).value, "Айбашев Адилет");
  });
  await t("варианты выбора: админ видит курсы, куратор — только свои группы", async () => {
    const a1 = JSON.parse((await get(ADMIN, "/api/admin/range-report/scopes")).buf);
    assert.equal(a1.all, true); assert.deepEqual(a1.courses.sort(), ["1 курс", "2 курс"]); assert.equal(a1.groups.length, 2);
    const c1 = JSON.parse((await get({ role: "curator", groupIds: [String(g2._id)] }, "/api/admin/range-report/scopes")).buf);
    assert.equal(c1.all, false); assert.deepEqual(c1.groups.map((g) => g.name), ["П-7-26"]);
  });
  console.log(`\nИтог: ${passed} прошло, ${failed} упало`);
  srv.close(); process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
