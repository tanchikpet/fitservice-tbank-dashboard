'use strict';

const AnalyticsExport = (() => {
  const plans = {
    events: [1270, 1680, 2046, 2160, 2387, 2430, 2666, 2821, 2850, 3131, 3210, 3503],
    orders: [304, 420, 552, 648, 716, 778, 853, 959, 1026, 1190, 1284, 1401],
  };
  const planPeriods = plans.events.map((_, i) => '2026-' + String(i + 1).padStart(2, '0'));
  const percent = '0.0%';
  const decimal = '#,##0.00';
  const metrics = ['events', 'nv', 'ov', 'zn', 'znNew', 'znOld', 'rev'];
  const metricTitles = ['Записи', 'Записи новых', 'Записи действующих', 'Оплаченные ЗН',
    'ЗН новых', 'ЗН действующих', 'Выручка, ₽', 'Конверсия', 'Средний чек, ₽'];
  const number = v => (typeof v === 'number' || (typeof v === 'string' && v.trim()))
    && Number.isFinite(Number(v)) ? Number(v) : null;
  const sum = values => values.length && values.every(v => v != null) ? values.reduce((a, b) => a + b, 0) : null;
  const ratio = (a, b) => a != null && b > 0 ? a / b : null;
  const difference = (a, b) => a != null && b != null ? a - b : null;
  const rounded = v => v == null ? null : Math.round(v);
  const values = row => [...metrics.map(k => row[k]), ratio(row.zn, row.events), rounded(ratio(row.rev, row.zn))];
  const totals = rows => Object.fromEntries(metrics.map(k => [k, sum(rows.map(row => row[k]))]));
  const stationKey = row => JSON.stringify([row.city, row.station]);
  const locations = rows => new Set(rows.map(stationKey)).size;

  function writeTable(ws, headers, rows, formats, column = 0) {
    XLSX.utils.sheet_add_aoa(ws, [headers, ...rows], { origin: { r: 0, c: column } });
    ws['!cols'] ||= [];
    headers.forEach((label, i) => {
      ws['!cols'][column + i] = {
        wch: Math.min(95, Math.max(14, label.length + 3, ...rows.slice(0, 100).map(row =>
          typeof row[i] === 'string' ? row[i].length + 2 : 0))),
      };
    });
    rows.forEach((row, r) => row.forEach((value, c) => {
      if (typeof value === 'number') {
        ws[XLSX.utils.encode_cell({ r: r + 1, c: c + column })].z = formats[c] || '#,##0';
      }
    }));
  }

  function table(book, name, headers, rows, formats = {}) {
    const ws = XLSX.utils.aoa_to_sheet([]);
    writeTable(ws, headers, rows, formats);
    ws['!autofilter'] = { ref: ws['!ref'] };
    XLSX.utils.book_append_sheet(book, ws, name);
    return ws;
  }

  function readMonth(raw, month) {
    const znNew = number(raw.zn_nv ?? raw.zn_new), znOld = number(raw.zn_ov ?? raw.zn_old);
    const rev = number(raw.rev ?? raw.revenue);
    const claimedNewRev = number(raw.rev_new), claimedOldRev = number(raw.rev_old);
    const hasSource = !!Object.keys(month.src).length;
    // The dashboard falls back to older HTML or a proportional estimate in some cases.
    // Export the current split only when the actual source fields support it.
    const split = hasSource && claimedNewRev != null && claimedOldRev != null
      && !(claimedNewRev === 0 && rev > 0 && znNew > 0);
    return {
      period: month.period, label: month.label, open: month.open, events: number(raw.events),
      nv: number(raw.nv ?? raw.new_visits), ov: number(raw.ov ?? raw.old_visits),
      znNew, znOld, zn: sum([znNew, znOld]), rev,
      revNew: split ? month.rev_new : null, revOld: split ? month.rev_old : null,
      parts: number(raw.parts) > 0 ? number(raw.parts) : null,
      comm: month.comm > 0 ? month.comm : null,
      landing: hasSource ? landingFromSources(month.src) : null,
    };
  }

  function landingFromSources(sources) {
    const counts = Object.entries(sources).filter(([key]) => /sh-fix/i.test(key)).map(([, row]) => number(row?.[0]));
    return counts.length ? sum(counts) : 0;
  }

  function readStations(detail) {
    if (!Array.isArray(detail?.st)) return null;
    const events = Array.isArray(detail.ev) ? detail.ev : [];
    const aggregates = Array.isArray(detail.agg) ? detail.agg : [];
    if (!events.length && !aggregates.length) return null;
    const byStation = new Map();
    events.forEach(([day, idx, , isNew, paid, rev]) => {
      const flags = byStation.get(idx) || { segment: true, orders: true, revenue: true };
      flags.segment &&= [0, 1].includes(number(isNew));
      flags.orders &&= [0, 1].includes(number(paid));
      flags.revenue &&= number(rev) != null;
      byStation.set(idx, flags);
    });
    const byAggregate = new Map(aggregates.map(([idx, ...fields]) => [idx, fields.map(number)]));
    const normalized = P1C.stationsOf({ st: detail.st, ev: events, agg: aggregates });
    const indexes = new Map(detail.st.map(([city, station], i) => [stationKey({ city, station }), i]));
    return normalized.filter(r => r.station && !/^tbank/i.test(r.station) && !/^tbank/i.test(r.city))
      .map(r => {
        const idx = indexes.get(stationKey(r));
        const flags = byStation.get(idx);
        const [count, nv, ov, znNew, znOld, rev] = byAggregate.get(idx) || [];
        return {
          city: r.city, station: r.station, events: flags ? r.events : count ?? null,
          nv: flags ? (flags.segment ? r.nv : null) : nv ?? null,
          ov: flags ? (flags.segment ? r.ov : null) : ov ?? null,
          zn: flags ? (flags.orders ? r.zn : null) : sum([znNew, znOld]),
          znNew: flags ? (flags.orders && flags.segment ? r.zn_nv : null) : znNew ?? null,
          znOld: flags ? (flags.orders && flags.segment ? r.zn_ov : null) : znOld ?? null,
          rev: flags ? (flags.revenue ? r.rev : null) : rev ?? null,
          activeDays: flags ? Object.keys(r.days).length : null,
        };
      });
  }

  function geoRows(months, coverage, cityOnly) {
    const rows = [];
    const scopes = months.map(m => ({ label: m.period, stations: coverage.get(m.period),
      calendarDays: daysIn(m.period), comm: m.comm }));
    // The overall rows require geographic coverage for every month in the selection.
    if (months.length > 1 && scopes.every(s => s.stations)) {
      const stationMonths = scopes.flatMap(s => {
        const revenue = sum(s.stations.map(r => r.rev));
        const factor = ratio(s.comm, revenue);
        return s.stations.map(r => ({ ...r, allocated: factor == null || r.rev == null ? null : factor * r.rev }));
      });
      scopes.unshift({ label: 'Итого', stations: stationMonths,
        calendarDays: sum(scopes.map(s => s.calendarDays)), overall: true });
    }
    for (const scope of scopes) {
      if (!scope.stations) continue;
      const totalRevenue = sum(scope.stations.map(r => r.rev));
      const groups = new Map();
      for (const r of scope.stations) {
        if (cityOnly && !r.city) continue;
        const key = cityOnly ? r.city : stationKey(r);
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(r);
      }
      const grouped = [...groups.values()].map(group => ({ group, ...totals(group) }));
      const rankEvents = new Map([...grouped].sort((a, b) => b.events - a.events).map((r, i) => [r, i + 1]));
      const rankConv = new Map(grouped.filter(r => r.events >= 10 && r.zn != null)
        .sort((a, b) => b.zn / b.events - a.zn / a.events).map((r, i) => [r, i + 1]));
      for (const row of grouped) {
        const { group } = row, { city, station } = group[0];
        if (cityOnly) {
          rows.push([scope.label, city, ...values(row), locations(group)]);
        } else {
          const share = ratio(row.rev, totalRevenue);
          const allocated = scope.overall ? sum(group.map(r => r.allocated))
            : scope.comm != null && share != null ? scope.comm * share : null;
          rows.push([scope.label, city, station, ...values(row), sum(group.map(r => r.activeDays)),
            ratio(row.events, scope.calendarDays), rankEvents.get(row), rankConv.get(row) ?? null,
            allocated, ratio(allocated, row.zn), ratio(allocated, row.rev)]);
        }
      }
    }
    return rows;
  }

  function clientActivity(periods) {
    const usable = periods.filter(p => {
      const det = DETAIL[p];
      return Array.isArray(det?.ev) && det.ev.length && Array.isArray(det.st) && Array.isArray(det.cl)
        && det.ev.every(([day, idx]) => number(day) != null && det.st[idx]);
    });
    if (!usable.length) return Array(12).fill(null);
    const cl = buildCL(usable);
    const events = sum(cl.st.map(s => s.events));
    const hasClientKeys = usable.every(p => DETAIL[p].ev.every(([, , i]) => {
      const [code, name] = DETAIL[p].cl[i] || [];
      return !!(code || name);
    }));
    const hasOrders = usable.every(p => DETAIL[p].ev.every(([, , , , z]) => z === 0 || z === 1));
    const hasRevenue = usable.every(p => DETAIL[p].ev.every(([, , , , , r]) => typeof r === 'number' && Number.isFinite(r)));
    const zn = hasOrders ? sum(cl.st.map(s => s.zn)) : null;
    const rev = hasRevenue ? sum(cl.st.map(s => s.rev)) : null;
    const unique = hasClientKeys ? cl.cl.length : null;
    const repeat = hasClientKeys ? cl.cl.filter(c => c.visits >= 2).length : null;
    return [usable.join(', '), cl.nDays, events, cl.st.length, ratio(events, cl.nDays),
      ratio(events, cl.nDays * cl.st.length), unique, repeat, ratio(repeat, unique),
      ratio(events, unique), zn, rev];
  }

  function makeWorkbook(data, period, now) {
    const book = XLSX.utils.book_new();
    const raw = new Map(data.monthly.map(m => [m.period, m]));
    const all = MONTHLY.map(m => readMonth(raw.get(m.period), m));
    const months = period === 'all' ? all : all.filter(m => m.period === period);
    const sourceRows = months.flatMap(m => Object.entries(raw.get(m.period).src || {})
      .filter(([, fields]) => Array.isArray(fields))
      .map(([source, fields]) => {
        const [events, nv, ov, znNew, znOld, rev] = fields.map(number);
        return [m.period, source, ...values({ events, nv, ov, znNew, znOld, zn: sum([znNew, znOld]), rev })];
      }));
    const coverage = new Map(months.map(m => [m.period, readStations(DETAIL[m.period])]));
    const geographyCovered = months.length > 0 && months.every(m => coverage.get(m.period));
    const total = { period: 'Итого', open: months.some(m => m.open), ...totals(months),
      landing: sum(months.map(m => m.landing)) };
    const monthRows = months.length > 1 ? [total, ...months] : months;
    const status = m => m.open ? 'Неполный факт' : 'Закрытый факт';
    const stationsFor = p => p === 'Итого'
      ? (geographyCovered ? months.flatMap(m => coverage.get(m.period)) : null) : coverage.get(p);
    const monthlySheet = table(book, 'Помесячная статистика', ['Месяц', 'Статус', ...metricTitles, 'Активные станции',
      'Записи с лендинга шиномонтажа'],
    monthRows.map(m => [m.period, status(m), ...values(m),
      stationsFor(m.period) ? locations(stationsFor(m.period)) : null, m.landing]), { 9: percent });
    writeTable(monthlySheet, ['Месяц', 'Источник записи', ...metricTitles], sourceRows, { 9: percent }, 14);
    table(book, 'Статистика по городам', ['Месяц', 'Город', ...metricTitles, 'Активные станции'],
      geoRows(months, coverage, true), { 9: percent });
    const stationSheet = table(book, 'Статистика по станциям', ['Месяц', 'Город', 'Станция', ...metricTitles,
      'Дней с записями', 'Записей на календарный день', 'Место по записям', 'Место по конверсии',
      'Распределённая комиссия, ₽', 'Комиссия на ЗН, ₽', 'Комиссия / выручка'],
    geoRows(months, coverage, false), { 10: percent, 13: decimal, 16: decimal, 17: decimal, 18: percent });

    const daily = [];
    for (const m of months) {
      const det = DETAIL[m.period];
      const counts = new Map();
      for (const [day, idx, , , paid] of det?.ev || []) {
        const location = det.st?.[idx];
        if (!location || !Number.isInteger(day) || day < 1 || day > daysIn(m.period)) continue;
        const date = m.period + '-' + String(day).padStart(2, '0');
        for (const [city, station] of [[null, null], location]) {
          if (station !== null && (!station || /^tbank/i.test(station) || /^tbank/i.test(city))) continue;
          const key = JSON.stringify([date, city, station]);
          if (!counts.has(key)) counts.set(key, [date, city, station, 0, 0]);
          const row = counts.get(key);
          row[3]++;
          row[4] = sum([row[4], [0, 1].includes(number(paid)) ? number(paid) : null]);
        }
      }
      daily.push(...counts.values());
    }
    writeTable(stationSheet, ['Дата', 'Город', 'Станция (пусто — канал)', 'Записи за день', 'ЗН за день'], daily, {}, 20);

    const stages = [
      ['Записались', 'events', 'Всего записей', 'events'],
      ['Записи новых', 'nv', 'Всего записей', 'events'],
      ['Записи действующих', 'ov', 'Всего записей', 'events'],
      ['Оплаченные ЗН', 'zn', 'Всего записей', 'events'],
      ['ЗН новых', 'znNew', 'Записи новых', 'nv'],
      ['ЗН действующих', 'znOld', 'Записи действующих', 'ov'],
    ];
    table(book, 'Воронка и конверсии', ['Месяц', 'Статус', 'Этап', 'Количество', 'База', 'Количество в базе', 'Конверсия'],
      monthRows.flatMap(m => stages.map(([stage, key, base, den]) =>
        [m.period, status(m), stage, m[key], base, m[den], ratio(m[key], m[den])])), { 6: percent });

    table(book, 'Новые и действующие клиенты', ['Месяц', 'Записи новых', 'Записи действующих', 'Доля новых',
      'Доля действующих (динамика)', 'Коэффициент возврата', 'ЗН новых', 'ЗН действующих',
      'Конверсия новых', 'Конверсия действующих', 'Месяцы с событийной детализацией', 'Дней с данными',
      'Записей в детализации', 'Станций с записями', 'Записей на день с данными', 'Записей на станцию в день',
      'Уникальные клиенты', 'Клиенты с записями в 2+ дня', 'Доля клиентов с записями в 2+ дня',
      'Записей на клиента', 'ЗН в детализации', 'Выручка в детализации, ₽', 'Конверсия в детализации',
      'Средний чек в детализации, ₽'],
    monthRows.map(m => {
      const at = all.indexOf(m);
      const activity = clientActivity(m === total ? months.map(x => x.period) : [m.period]);
      return [m.period, m.nv, m.ov, ratio(m.nv, m.events), ratio(m.ov, sum([m.nv, m.ov])),
        at > 0 && !m.open ? ratio(m.ov, all[at - 1].nv) : null, m.znNew, m.znOld,
        ratio(m.znNew, m.nv), ratio(m.znOld, m.ov), ...activity,
        ratio(activity[10], activity[2]), rounded(ratio(activity[11], activity[10]))];
    }), { 3: percent, 4: percent, 5: percent, 8: percent, 9: percent, 14: decimal,
      15: decimal, 18: percent, 19: decimal, 22: percent });

    const withComm = months.filter(m => m.comm != null);
    table(book, 'Финансовые показатели', ['Месяц', 'Выручка, ₽', 'Выручка новых, ₽',
      'Выручка действующих, ₽', 'Средний чек, ₽', 'Средний чек новых, ₽', 'Средний чек действующих, ₽',
      'Закуп ЗЧ, ₽', 'Комиссия, ₽', 'Месяцы с комиссией', 'CPL, ₽', 'CAC, ₽', 'Статус комиссии', 'Месяцы с разбивкой выручки'],
    monthRows.map(m => {
      const group = m === total ? withComm : m.comm != null ? [m] : [];
      const split = m === total ? months.filter(x => x.revNew != null) : m.revNew != null ? [m] : [];
      const revNew = sum(split.map(x => x.revNew)), revOld = sum(split.map(x => x.revOld));
      const leads = sum(group.map(x => x.events)), paidNew = sum(group.map(x => x.znNew));
      const comm = sum(group.map(x => x.comm));
      return [m.period, m.rev, revNew, revOld, rounded(ratio(m.rev, m.zn)),
        rounded(ratio(revNew, sum(split.map(x => x.znNew)))), rounded(ratio(revOld, sum(split.map(x => x.znOld)))),
        m === total ? sum(months.map(x => x.parts)) : m.parts, comm, group.map(x => x.period).join(', '),
        leads == null ? null : ratio(comm, Math.max(leads, 1)),
        paidNew == null ? null : ratio(comm, Math.max(paidNew, 1)),
        commStatus(m === total ? months : [m]).join('; '), split.map(x => x.period).join(', ')];
    }), { 10: decimal, 11: decimal });

    const planMonths = period === 'all' ? [...new Set([...months.map(m => m.period), ...planPeriods])].sort() : [period];
    const planned = planMonths.map(p => {
      const m = months.find(x => x.period === p), i = planPeriods.indexOf(p);
      return [p, m ? status(m) : 'Только план', m?.events, plans.events[i], m?.zn, plans.orders[i]];
    });
    const comparable = (actual, expected) => planned.filter(r => r[actual] != null && r[expected] != null);
    if (period === 'all') {
      const ev = comparable(2, 3), zn = comparable(4, 5);
      planned.push(['Сопоставимые месяцы', 'Включая неполный факт при наличии',
        sum(ev.map(r => r[2])), sum(ev.map(r => r[3])), sum(zn.map(r => r[4])), sum(zn.map(r => r[5]))]);
      planned.push(['Годовой план 2026', '12 месяцев', null, sum(plans.events), null, sum(plans.orders)]);
    }
    table(book, 'План-факт', ['Месяц', 'Статус', 'Записи факт', 'Записи план', 'ЗН факт (оплаченные)',
      'ЗН план', 'Выполнение записей', 'Отклонение записей', 'Выполнение ЗН', 'Отклонение ЗН'],
    planned.map(r => [...r, ratio(r[2], r[3]), difference(r[2], r[3]), ratio(r[4], r[5]), difference(r[4], r[5])]),
    { 6: percent, 8: percent });

    const audit = [
      ['Сформировано', now.toISOString()],
      ['Данные обновлены', /^\d{4}-\d{2}-\d{2}$/.test(data.updated) ? data.updated : 'Дата не указана'],
      ['Режим', period === 'all' ? 'Весь доступный период без фильтров' : period],
      ['Факт и план', 'Факт — из расшифрованных месячных агрегатов 1С. План 2026 предоставлен для выгрузки. ЗН сравниваются с оплаченными ЗН. Прогноз исключён.'],
      ['Неполный месяц', 'Как в интерфейсе: текущий месяц или отметка partial. Для план-факта применяется полный месячный план.'],
      ['Записи / ЗН', 'Записи — события. ЗН оплаченные — сумма ЗН новых и действующих. УНК как отдельное поле, отмены, доезды и ЗН всех статусов отсутствуют.'],
      ['Воронка и чек', 'ЗН / записи, в разрезе групп — по той же группе. Средний чек — выручка / ЗН, округление до рубля.'],
      ['Клиенты', 'Сегменты — по признаку 1С. Возврат — записи действующих / записи новых предыдущего доступного месяца. Клиентские KPI рассчитаны только из событийной детализации.'],
      ['Города и станции', 'Только актуальная расшифрованная детализация, положительные записи. География исключает строки источников Tbank, город без названия и встроенный резерв. Станции без города видны в листе станций.'],
      ['Финансы', 'Разбивка выручки только по подтверждённым полям текущих данных. Итог сегментов и средние чеки сегментов охватывают месяцы с такой разбивкой.'],
      ['Дополнительные таблицы', 'Справа на помесячном листе — источники 1С. Справа на листе станций — дневные агрегаты канала и станций; пустой день не означает ноль записей.'],
      ['Комиссия', 'При сумме > 0. CPL и CAC учитывают только месяцы с внесённой комиссией, минимальный знаменатель 1. Комиссия станции распределяется по выручке месяца.'],
      ['Полнота', 'Пустая ячейка — нет данных, нет полной базы для итога или расчёт неприменим. Реестр сверки в дашборде не хранится.'],
      ['Сверка', 'Отклонения ниже = месячный факт минус сумма станций. Возможны разный охват станций и итога 1С и исключение строк источников.'],
      ...months.map(m => {
        const rows = coverage.get(m.period);
        const g = totals(rows || []);
        const missing = [
          ['Записи', m.events], ['Записи новых', m.nv], ['Записи действующих', m.ov],
          ['ЗН новых', m.znNew], ['ЗН действующих', m.znOld], ['Выручка', m.rev],
          ['Закуп ЗЧ', m.parts], ['Комиссия', m.comm], ['Источники записи', m.landing],
        ].filter(([, value]) => value == null).map(([name]) => name);
        return [m.period, rows ? (rows.length ? 'Актуальная детализация' : 'Нет активных станций в детализации') : 'Детализация отсутствует; встроенные данные исключены',
          status(m), m.revNew != null ? 'Доступна' : 'Нет подтверждённой разбивки',
          difference(m.events, g.events), difference(m.zn, g.zn), difference(m.rev, g.rev),
          missing.join(', '), DETAIL[m.period]?.ev?.length ? 'Есть' : 'Нет'];
      }),
    ];
    // Excel allows at most 31 characters in a worksheet name.
    table(book, 'Методика и полнота данных', ['Раздел / месяц', 'Описание / география', 'Статус периода',
      'Разбивка выручки', 'Δ записей', 'Δ ЗН', 'Δ выручки, ₽', 'Пропуски в месячных показателях',
      'Событийная детализация'], audit);
    return book;
  }

  function enable(data) {
    const panel = document.getElementById('analyticsExport');
    if (!Array.isArray(data.monthly) || !data.monthly.length) return;
    const selected = document.getElementById('exportSelected');
    const status = document.getElementById('exportStatus');
    const exportData = { monthly: data.monthly, updated: data.updated };
    function download(period) {
      status.textContent = '';
      try {
        const now = new Date();
        const book = makeWorkbook(exportData, period, now);
        XLSX.writeFile(book, 'FIT_TBank_Analytics_' + period + '_' + now.toISOString().slice(0, 10) + '.xlsx',
          { compression: true });
        panel.open = false;
        panel.querySelector('summary').focus();
      } catch (error) {
        status.textContent = 'Не удалось сформировать Excel. Обновите страницу и повторите.';
        console.error('Analytics export failed', error.name);
      }
    }
    panel.ontoggle = () => { selected.disabled = curPeriod === 'all'; };
    document.getElementById('exportAll').onclick = () => download('all');
    selected.onclick = () => { if (curPeriod !== 'all') download(curPeriod); };
    panel.hidden = false;
  }

  return { enable };
})();
