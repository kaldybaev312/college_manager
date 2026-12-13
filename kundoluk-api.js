// API для сервиса «Кундолук+» (kundoluk-plus): посещаемость по СКУД для подсказок «Н» в журнале оценок.
//
// Сервер-сервер, по ключу: заголовок X-Api-Key = переменная окружения KUNDOLUK_API_KEY.
// Без ключа в окружении эндпоинты выключены (503). Отдаётся только нужное для журнала:
// ФИО, был/не был, время первого входа и последнего выхода, причина пропуска — без ИНН и прочих данных.
//
//   GET /api/integration/groups                              → [{id, name}]
//   GET /api/integration/attendance?group=ID&from=&to=       → {group, from, to, students: [{id, fio, days: {date: {...}}}]}

const MAX_DAYS = 200;

module.exports = function registerKundolukApi(app, { Student, Group, absence, att, getTodayKey, safeEq, apiKey = process.env.KUNDOLUK_API_KEY }) {
  function auth(req, res, next) {
    if (!apiKey) return res.status(503).json({ error: "Интеграция не настроена: задайте KUNDOLUK_API_KEY" });
    const key = String(req.get("x-api-key") || "");
    if (!key || !safeEq(key, apiKey)) return res.status(403).json({ error: "Неверный ключ" });
    res.set("Cache-Control", "no-store");
    next();
  }

  app.get("/api/integration/groups", auth, async (req, res) => {
    try {
      const groups = (await Group.find({}).sort({ name: 1 }).lean()).filter((g) => !g.kind || g.kind === "students");
      res.json(groups.map((g) => ({ id: String(g._id), name: g.name, saturday: !!g.saturday })));
    } catch (e) {
      res.status(500).json({ error: e.message });
    }
  });

  app.get("/api/integration/attendance", auth, async (req, res) => {
    try {
      const { group, from, to } = req.query;
      if (!att.isValidKey(from) || !att.isValidKey(to) || to < from) return res.status(400).json({ error: "Неверный период" });
      if (att.datesBetween(from, to).length > MAX_DAYS) return res.status(400).json({ error: `Период не больше ${MAX_DAYS} дней` });
      const g = /^[0-9a-f]{24}$/i.test(String(group || "")) ? await Group.findById(group).lean() : null;
      if (!g) return res.status(404).json({ error: "Группа не найдена" });
      const today = getTodayKey();
      const students = await Student.find({ group: g._id }).sort({ fio: 1 }).select("fio skudDaily attendance").lean();
      const reasons = await absence.reasonsIndex({ group: g._id }, from, to);
      const dates = att.datesBetween(from, to < today ? to : today);
      res.json({
        group: { id: String(g._id), name: g.name, saturday: !!g.saturday },
        from, to, today,
        students: students.map((s) => {
          const days = {};
          for (const dk of dates) {
            if (att.isWeekend(dk, !!g.saturday)) continue;
            const st = att.dayStatus(s, dk, 0);
            const row = (s.skudDaily || []).find((r) => r.date === dk);
            const tin = att.localTime(row?.firstIn), tout = att.localTime(row?.lastOut || row?.firstOut);
            const day = { p: st.present };
            if (tin) day.in = tin.str;
            if (tout && row?.outCount) day.out = tout.str;
            if (!st.present) {
              const r = reasons.get(`${s._id}|${dk}`);
              if (r) day.reason = { label: r.label, excused: !!(r.excused && r.confirmed) };
            }
            days[dk] = day;
          }
          return { id: String(s._id), fio: s.fio, days };
        }),
      });
    } catch (e) {
      res.status(500).json({ error: e.message });
    }
  });
};
