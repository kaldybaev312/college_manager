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
const Student = fake.model("Student", new Schema({ fio: String, inn: String, group: Schema.Types.ObjectId }));
const Curator = fake.model("Curator", new Schema({ username: String, fullName: String, groups: [Schema.Types.ObjectId] }));
const sessionOf = (req) => { try { return JSON.parse(req.headers["x-test-session"]); } catch { return null; } };
const requireAdmin = (req, res, next) => (sessionOf(req)?.role === "admin" ? next() : res.status(403).json({ error: "Admin only" }));
const sent = [], toCur = [], toPar = [];
const dormMod = require("../dorm");
const dorm = dormMod.create({ Student, Group, Curator, notifyAdmins: async (m) => sent.push(m), notifyCurators: async (g, m) => toCur.push([String(g), m]), notifyParents: async (inn, m) => toPar.push([inn, m]), getSession: sessionOf, publicUrl: "https://x" });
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
  const [a, b, c] = await Promise.all(["Айбашев Адилет", "Бектуров Баяман", "Осмонов Нурбек"].map((fio, i) => Student.create({ fio, inn: `2221020090087${i}`, group: g._id })));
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

  /* ---------- дополнительные возможности ---------- */
  const { DormCheck } = dormMod.models;
  const today = dormMod.nightKey();
  const shift = (dk, n) => { const d = new Date(dk + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
  const ASAN = { role: "curator", username: "asan", groupIds: [String(g2._id)] };

  await t("❌ → родителям уведомление (один раз), повторное отсутствие → админу и мастеру", async () => {
    await DormCheck.create({ date: shift(today, -1), group: g._id, by: "Илим", at: new Date(), marks: [{ student: b._id, status: "absent" }] });
    // родителям ушло ещё при первой сегодняшней отметке ❌ (тест выше) — ровно одно сообщение
    const par = toPar.filter(([inn]) => inn === "22210200900871");
    assert.equal(par.length, 1); assert.match(par[0][1], /Бектуров Баяман не было на месте/); assert.ok(par[0][1].includes("dorm/parent?inn\\=22210200900871")); // ссылка экранирована для MarkdownV2
    const before = toPar.length;
    const r = await api(ILIM, "POST", "/api/dorm/check", { group: String(g._id), marks: [{ student: a._id, status: "here" }, { student: b._id, status: "absent", note: "не отвечает" }, { student: c._id, status: "here" }] });
    assert.deepEqual(r.data.parents, []);
    assert.equal(r.data.alerts[0].streak, 2);
    assert.match(sent.at(-1), /повторное отсутствие/); assert.match(sent.at(-1), /2-й вечер подряд/);
    assert.match(toCur.at(-1)[1], /повторное отсутствие/); assert.equal(toCur.at(-1)[0], String(g._id));
    // повторное сохранение того же вечера не шлёт снова
    const r2 = await api(ILIM, "POST", "/api/dorm/check", { group: String(g._id), marks: [{ student: b._id, status: "absent" }] });
    assert.deepEqual(r2.data.parents, []); assert.deepEqual(r2.data.alerts, []); assert.equal(toPar.length, before);
  });
  await t("отпуск заранее: только свой студент, виден в проверке, считается в месяце", async () => {
    assert.equal((await api(ASAN, "POST", "/api/dorm/leaves", { student: a._id, from: today, to: shift(today, 2) })).status, 403);
    assert.equal((await api(ILIM, "POST", "/api/dorm/leaves", { student: a._id, from: shift(today, 2), to: today })).status, 400);
    assert.equal((await api(ILIM, "POST", "/api/dorm/leaves", { student: a._id, from: today, to: shift(today, 2), reason: "домой" })).status, 200);
    const d = (await api(ILIM, "GET", "/api/dorm/check")).data;
    const ai = d.rooms.flatMap((r) => r.residents).find((x) => x.fio === "Айбашев Адилет");
    assert.equal(ai.leave.reason, "домой");
    assert.equal((await api(ASAN, "GET", "/api/dorm/leaves")).data.length, 0);
    assert.equal((await api(ILIM, "GET", "/api/dorm/leaves")).data[0].fio, "Айбашев Адилет");
  });
  await t("месяц: свои студенты, статусы по дням, итоги, Excel", async () => {
    const m = (await api(ILIM, "GET", `/api/dorm/month?month=${today.slice(0, 7)}`)).data;
    assert.deepEqual(m.rows.map((r) => r.fio).sort(), ["Айбашев Адилет", "Бектуров Баяман", "Осмонов Нурбек"]);
    const bek = m.rows.find((r) => r.fio === "Бектуров Баяман");
    const di = m.days.indexOf(today);
    assert.equal(bek.cells[di].s, "absent");
    assert.ok(bek.tot.absent >= 1);
    const all = (await api(ADMIN, "GET", `/api/dorm/month?month=${today.slice(0, 7)}`)).data;
    assert.equal(all.rows.length, 4);
    const x = await fetch(`${base}/api/dorm/month.xlsx?month=${today.slice(0, 7)}`, { headers: { "x-test-session": JSON.stringify(ADMIN) } });
    assert.equal(x.status, 200); assert.ok((await x.arrayBuffer()).byteLength > 3000);
  });
  await t("карточка: телефоны и откуда, чужой мастер не видит", async () => {
    assert.equal((await api(ASAN, "GET", `/api/dorm/resident/${a._id}`)).status, 403);
    assert.equal((await api(ILIM, "PUT", `/api/dorm/resident/${a._id}`, { phone: "+996555000111", parentPhone: "+996700222333", hometown: "Кочкор", since: "2026-09-01" })).status, 200);
    const d = (await api(ILIM, "GET", `/api/dorm/resident/${a._id}`)).data;
    assert.equal(d.hometown, "Кочкор"); assert.equal(d.room, "201"); assert.match(d.parentLink, /inn=22210200900870$/);
  });
  await t("страница родителей по ИНН: данные ребёнка, без доступа к чужим, ограничение попыток", async () => {
    const r = await fetch(`${base}/api/dorm/parent?inn=22210200900871`);
    const d = await r.json();
    assert.equal(r.status, 200); assert.equal(d.fio, "Бектуров Баяман"); assert.equal(d.room, "201"); assert.equal(d.master, "Илим");
    assert.equal(d.cells[d.days.indexOf(today)].s, "absent");
    assert.equal(d.phone, undefined); // телефонов на странице нет
    assert.equal((await fetch(`${base}/api/dorm/parent?inn=123`)).status, 400);
    assert.equal((await fetch(`${base}/api/dorm/parent?inn=99999999999999`)).status, 404);
    let last;
    for (let i = 0; i < 10; i++) last = await fetch(`${base}/api/dorm/parent?inn=9999999999999${i}`);
    assert.equal(last.status, 429);
  });
  await t("ремонт: заявка мастера → админу, админ закрывает", async () => {
    assert.equal((await api(ILIM, "POST", "/api/dorm/repairs", { room: room201.id, text: "течёт кран" })).status, 200);
    assert.match(sent.at(-1), /заявка на ремонт/); assert.match(sent.at(-1), /Комн\. 201: течёт кран/);
    const list = (await api(ADMIN, "GET", "/api/dorm/repairs")).data;
    assert.equal(list[0].status, "open");
    assert.equal((await api(ILIM, "PUT", `/api/dorm/repairs/${list[0].id}`, { status: "done" })).status, 403);
    await api(ADMIN, "PUT", `/api/dorm/repairs/${list[0].id}`, { status: "done" });
    assert.equal((await api(ADMIN, "GET", "/api/dorm/repairs")).data.length, 0);
    assert.equal((await api(ADMIN, "GET", "/api/dorm/repairs?status=all")).data[0].status, "done");
  });
  await t("гости: запись и уход", async () => {
    await api(ILIM, "POST", "/api/dorm/guests", { guest: "Айбашева Гульнара (мама)", student: a._id, purpose: "привезла вещи" });
    const g1 = (await api(ADMIN, "GET", "/api/dorm/guests")).data;
    assert.equal(g1[0].toFio, "Айбашев Адилет"); assert.equal(g1[0].left, null);
    await api(ADMIN, "PUT", `/api/dorm/guests/${g1[0].id}/left`);
    assert.ok((await api(ADMIN, "GET", "/api/dorm/guests")).data[0].left);
  });
  await t("порядок: оценки комнат, рейтинг; дежурная комната на этаже", async () => {
    assert.equal((await api(ADMIN, "POST", "/api/dorm/inspections", { room: room201.id, score: 7 })).status, 400);
    await api(ADMIN, "POST", "/api/dorm/inspections", { room: room201.id, score: 5, note: "чисто" });
    await api(ADMIN, "POST", "/api/dorm/inspections", { room: room305.id, score: 3 });
    const o = (await api(ADMIN, "GET", "/api/dorm/inspections")).data;
    assert.deepEqual(o.top.map((r) => r.number), ["201", "305"]);
    const d = (await api(ADMIN, "GET", "/api/admin/dorm")).data;
    assert.equal(d.duty[2], "201"); assert.equal(d.duty[3], "305"); // по одной заселённой комнате на этаже
    assert.ok(d.rooms.find((r) => r.number === "201").monthAbs >= 1); // для тепловой карты
  });
  await t("очередь на заселение: после заселения студент уходит из очереди", async () => {
    const e = await Student.create({ fio: "Эсенов Тилек", group: g._id });
    assert.equal((await api(ADMIN, "POST", "/api/admin/dorm/wait", { student: a._id })).status, 400); // уже живёт
    await api(ADMIN, "POST", "/api/admin/dorm/wait", { student: e._id, note: "из Нарына" });
    assert.equal((await api(ADMIN, "GET", "/api/admin/dorm")).data.waitCount, 1);
    await api(ADMIN, "POST", "/api/admin/dorm/rooms", { number: "306" });
    const r306 = (await api(ADMIN, "GET", "/api/admin/dorm")).data.rooms.find((r) => r.number === "306");
    await api(ADMIN, "POST", "/api/admin/dorm/residents", { studentIds: [e._id], roomId: r306.id });
    assert.equal((await api(ADMIN, "GET", "/api/admin/dorm/wait")).data.length, 0);
  });
  await t("отбой: напоминание мастерам; +30 мин: админам неотмеченные группы", async () => {
    await api(ADMIN, "PUT", "/api/admin/dorm/config", { lightsOut: "22:00" });
    assert.equal(await dorm.remindTick(Date.parse("2026-12-05T22:10:00+06:00")), null);
    const m1 = await dorm.remindTick(Date.parse("2026-12-05T22:00:00+06:00"));
    assert.deepEqual(m1.groups.sort(), ["WEB-6-25", "АЭк-1-25"]);
    const toIlim = toCur.find(([gid, m]) => gid === String(g._id) && /Отбой/.test(m));
    assert.match(toIlim[1], /группа WEB-6-25, проживает 4/); assert.match(toIlim[1], /https:\/\/x\/dorm\/check/);
    const m2 = await dorm.remindTick(Date.parse("2026-12-05T22:30:00+06:00"));
    assert.equal(m2.stage, "admins");
    assert.match(sent.at(-1), /не отмечены группы/); assert.match(sent.at(-1), /WEB-6-25 — Илим \(4 чел\.\)/);
  });
  console.log(`\nИтог: ${passed} прошло, ${failed} упало`);
  srv.close(); process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
