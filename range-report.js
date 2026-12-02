// Отчёт «первый вход / последний выход» за выбранные даты (как «Punch Report» в iVMS).
// Строка = студент × учебный день: ID, ФИО, группа, дата, день недели, смена, первый вход, последний выход,
// время в лицее, опоздание, статус (Был / Опоздал / Н / причина отсутствия). Второй лист — итоги по студентам.
const ExcelJS = require("exceljs");
const { sheetKey } = require("./journal-all");

const MAX_DAYS = 93;
const WD = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];

function create({ Group, Student, absence, att, getTodayKey, getAccessibleGroupIds }) {
  // Какие группы попадают в отчёт. scope: all | course:<1 курс|2 курс|10 месяцев|...> | group:<id>
  async function pickGroups(scope, from, allowed) {
    let groups = (await Group.find({}).lean()).filter((g) => !g.kind || g.kind === "students");
    if (allowed) groups = groups.filter((g) => allowed.includes(String(g._id)));
    const month = from.slice(0, 7);
    if (scope.startsWith("group:")) groups = groups.filter((g) => String(g._id) === scope.slice(6));
    else if (scope.startsWith("course:")) groups = groups.filter((g) => sheetKey(g, month) === scope.slice(7));
    return groups.sort((a, b) => String(a.name).localeCompare(String(b.name), "ru", { numeric: true }));
  }

  // Первый вход и последний проход за день (как в iVMS: последний выход, иначе последний вход)
  function punches(row) {
    const first = att.localTime(row?.firstIn);
    let last = att.localTime(row?.lastOut);
    if (!last) {
      const li = att.localTime(row?.lastIn);
      if (li && (!first || li.min > first.min)) last = li;
    }
    if (last && first && last.min < first.min) last = null;
    return { first, last };
  }

  async function build({ from, to, scope = "all", allowed = null }) {
    const tdk = getTodayKey();
    const end = to < tdk ? to : tdk;
    const groups = await pickGroups(scope, from, allowed);
    const reasons = await absence.reasonsIndex({}, from, end);
    const days = from <= end ? att.datesBetween(from, end) : [];

    const wb = new ExcelJS.Workbook();
    wb.creator = "ПЛ №3";
    const ws = wb.addWorksheet("Отчёт", { views: [{ state: "frozen", ySplit: 4 }], pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
    const sum = wb.addWorksheet("Итоги", { views: [{ state: "frozen", ySplit: 4 }], pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
    const thin = { style: "thin", color: { argb: "FF9CA3AF" } };
    const box = { top: thin, bottom: thin, left: thin, right: thin };
    const fmtD = (dk) => `${dk.slice(8, 10)}.${dk.slice(5, 7)}.${dk.slice(0, 4)}`;
    const scopeName =
      scope === "all" ? "Все группы" : scope.startsWith("course:") ? scope.slice(7) : groups[0]?.name || "—";

    const head = (sheet, title, cols) => {
      sheet.columns = cols.map(([, w]) => ({ width: w }));
      const n = cols.length;
      sheet.mergeCells(1, 1, 1, n);
      sheet.getCell(1, 1).value = title;
      sheet.getCell(1, 1).font = { name: "Calibri", size: 14, bold: true };
      sheet.getCell(1, 1).alignment = { horizontal: "center" };
      sheet.mergeCells(2, 1, 2, n);
      sheet.getCell(2, 1).value = `${fmtD(from)} — ${fmtD(end < from ? from : end)} · ${scopeName}`;
      sheet.getCell(2, 1).alignment = { horizontal: "center" };
      sheet.getCell(2, 1).font = { name: "Calibri", size: 11 };
      const h = sheet.getRow(4);
      cols.forEach(([t], i) => {
        const c = h.getCell(i + 1);
        c.value = t;
        c.font = { name: "Calibri", size: 11, bold: true };
        c.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE5E7EB" } };
        c.border = box;
      });
      h.height = 32;
      sheet.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4, column: n } };
    };
    head(ws, "Отчёт о первом входе / последнем выходе", [
      ["№", 6], ["ID (ИНН)", 17], ["ФИО", 34], ["Группа", 14], ["Дата", 11], ["День", 6], ["Начало смены", 9],
      ["Первый вход", 9], ["Последний выход", 10], ["В лицее", 9], ["Опоздание, мин", 10], ["Статус", 24],
    ]);
    head(sum, "Итоги посещаемости за период", [
      ["№", 6], ["ФИО", 34], ["Группа", 14], ["Учебных дней", 9], ["Был", 7], ["Из них опоздал", 9],
      ["Без причины (Н)", 10], ["По причине", 9], ["Опоздание всего, мин", 11], ["% посещения", 10],
    ]);

    const colors = { ok: "FF166534", late: "FFB45309", abs: "FFDC2626", reason: "FF4338CA" };
    let r = 5, rs = 5, no = 0, sno = 0;
    const put = (sheet, row, vals, color) => {
      const x = sheet.getRow(row);
      vals.forEach((v, i) => {
        const c = x.getCell(i + 1);
        c.value = v;
        c.border = box;
        c.font = { name: "Calibri", size: 11 };
        c.alignment = { horizontal: i === 2 || (sheet === sum && i === 1) ? "left" : "center", vertical: "middle" };
      });
      if (color) x.getCell(vals.length).font = { name: "Calibri", size: 11, bold: true, color: { argb: color } };
    };

    for (const g of groups) {
      const shiftMin = att.shiftMinutes(g.shiftStart);
      const studs = await Student.find({ group: g._id }).sort({ fio: 1 }).select("fio inn lyceumId skudDaily attendance").lean();
      for (const s of studs) {
        let school = 0, pres = 0, late = 0, nAbs = 0, nRes = 0, lateMin = 0;
        for (const dk of days) {
          if (att.isWeekend(dk, g.saturday)) continue;
          school++;
          const st = att.dayStatus(s, dk, shiftMin);
          const row = s.skudDaily?.find((x) => x.date === dk);
          const { first, last } = punches(row);
          let status, color, lm = "";
          if (st.present) {
            pres++;
            if (st.late) {
              late++;
              lm = first ? first.min - shiftMin : "";
              if (lm) lateMin += lm;
              status = "Опоздал"; color = colors.late;
            } else { status = "Был"; color = colors.ok; }
          } else {
            const rr = reasons.get(`${s._id}|${dk}`);
            if (rr) { nRes++; status = `${rr.code} — ${rr.label}${rr.confirmed ? "" : " (?)"}`; color = colors.reason; }
            else { nAbs++; status = "Н — без причины"; color = colors.abs; }
          }
          const stay = first && last ? last.min - first.min : null;
          put(ws, r++, [
            ++no, s.inn || s.lyceumId || "-", s.fio, g.name, fmtD(dk), WD[new Date(dk + "T00:00:00Z").getUTCDay()],
            att.pad2(Math.floor(shiftMin / 60)) + ":" + att.pad2(shiftMin % 60),
            first ? first.str : "-", last ? last.str : "-",
            stay != null ? `${Math.floor(stay / 60)}:${att.pad2(stay % 60)}` : "-",
            lm === "" ? "-" : lm, status,
          ], color);
        }
        put(sum, rs++, [++sno, s.fio, g.name, school, pres, late, nAbs, nRes, lateMin, school ? Math.round((pres / school) * 100) + "%" : "-"]);
      }
    }
    if (!no) { ws.getCell(5, 1).value = "Нет данных за выбранный период"; }

    for (const [sheet, row, n] of [[ws, r + 1, 12], [sum, rs + 1, 10]]) {
      sheet.getCell(row, 2).value = "Проверил: ____________________";
      sheet.getCell(row, 5).value = "Утвердил: ____________________";
      const now = new Date(Date.now() + 6 * 3600e3).toISOString().slice(0, 16).replace("T", " ");
      sheet.getCell(row, n - 1).value = `Дата/время: ${now}`;
    }
    return { buf: await wb.xlsx.writeBuffer(), rows: no };
  }

  function registerRoutes(app, { requireAuth, contentDisposition }) {
    // Список вариантов «кого включить» для выпадающего списка
    app.get("/api/admin/range-report/scopes", requireAuth, async (req, res) => {
      try {
        const allowed = getAccessibleGroupIds(req);
        const month = getTodayKey().slice(0, 7);
        const groups = await pickGroups("all", `${month}-01`, allowed);
        const courses = [...new Set(groups.map((g) => sheetKey(g, month)))];
        res.json({
          all: allowed === null,
          courses: allowed === null ? courses : [],
          groups: groups.map((g) => ({ id: String(g._id), name: g.name })),
        });
      } catch (e) {
        res.status(500).json({ error: e.message });
      }
    });

    app.get("/api/admin/range-report", requireAuth, async (req, res) => {
      try {
        const from = String(req.query.from || ""), to = String(req.query.to || "");
        const scope = String(req.query.scope || "all");
        if (!att.isValidKey(from) || !att.isValidKey(to)) return res.status(400).send("Неверная дата");
        if (to < from) return res.status(400).send("Конец периода раньше начала");
        if (att.datesBetween(from, to).length > MAX_DAYS) return res.status(400).send(`Период не больше ${MAX_DAYS} дней`);
        const allowed = getAccessibleGroupIds(req);
        if (allowed !== null && !scope.startsWith("group:")) return res.status(403).send("Выберите свою группу");
        if (allowed !== null && !allowed.includes(scope.slice(6))) return res.status(403).send("Нет доступа к этой группе");
        const { buf } = await build({ from, to, scope, allowed });
        res.setHeader("Content-Disposition", contentDisposition(`Otchet_vhod_vyhod_${from}_${to}.xlsx`));
        res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        res.send(Buffer.from(buf));
      } catch (e) {
        res.status(500).send(e.message);
      }
    });
  }
  return { build, registerRoutes };
}

module.exports = { create, MAX_DAYS };
