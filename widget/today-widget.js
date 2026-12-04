// =============================================================
//  今日ウィジェット（Scriptable 用）
//  日付・次の予定・リマインダー・バッテリーを 1 枚にまとめて表示する
//
//  使い方：
//   1. App Store で「Scriptable」（無料）を入れる
//   2. Scriptable で ＋ → このファイルの中身を全部貼り付け → 名前を「今日」にする
//   3. 一度 ▶ で実行し，カレンダーとリマインダーへのアクセスを「許可」する
//   4. ホーム画面を長押し → ＋ → Scriptable → 小/中/大 を追加
//      → ウィジェットを長押し「ウィジェットを編集」→ Script で「今日」を選ぶ
//   ※ ロック画面（長方形）にも置けます
// =============================================================

// ---------- 設定（ここだけ書き換えればOK） ----------
const CONFIG = {
  showEvents: true,          // 予定を出す
  showReminders: true,       // リマインダーを出す
  showBattery: true,         // バッテリーを出す
  includeUndatedReminders: false, // 期限なしのリマインダーも出すなら true
  showTomorrowWhenDone: true,     // 今日の予定が終わったら明日の予定を出す
  excludeCalendars: [],      // 出したくないカレンダー名．例: ["祝日", "誕生日"]
  lowBattery: 0.2,           // これ未満で赤く表示
};

// ---------- 色（白〜薄いラベンダー地 × 藍色アクセント，ダークモード対応） ----------
const C = {
  bg: Color.dynamic(new Color("#F5F5FC"), new Color("#17171F")),
  text: Color.dynamic(new Color("#1E1E2A"), new Color("#F2F2F7")),
  sub: Color.dynamic(new Color("#6E6E85"), new Color("#9B9BB0")),
  accent: Color.dynamic(new Color("#4A52C8"), new Color("#8C93FF")),
  card: Color.dynamic(new Color("#FFFFFF"), new Color("#24242E")),
  red: Color.dynamic(new Color("#D93A3A"), new Color("#FF6B6B")),
  green: Color.dynamic(new Color("#2E9E5B"), new Color("#5BD68A")),
};

// ---------- 日付まわり ----------
const now = new Date();
const startOfDay = (d) => { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; };
const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const todayStart = startOfDay(now);
const tomorrowStart = addDays(todayStart, 1);
const dayAfterStart = addDays(todayStart, 2);

function fmt(date, pattern) {
  const f = new DateFormatter();
  f.locale = "ja_JP";
  f.dateFormat = pattern;
  return f.string(date);
}
const hm = (d) => fmt(d, "H:mm");

// ---------- データ取得（権限がない・失敗しても止まらないようにする） ----------
async function loadEvents() {
  if (!CONFIG.showEvents) return { list: [], label: "" };
  try {
    const end = CONFIG.showTomorrowWhenDone ? dayAfterStart : tomorrowStart;
    const all = (await CalendarEvent.between(todayStart, end, []))
      .filter((e) => !CONFIG.excludeCalendars.includes(e.calendar.title))
      .filter((e) => e.endDate > now) // 終わった予定は消す
      .sort((a, b) => (a.isAllDay === b.isAllDay ? a.startDate - b.startDate : a.isAllDay ? -1 : 1));

    const today = all.filter((e) => e.startDate < tomorrowStart);
    const timedToday = today.filter((e) => !e.isAllDay);
    if (timedToday.length > 0 || !CONFIG.showTomorrowWhenDone) {
      return { list: today, label: "今日" };
    }
    // 今日の時間指定の予定が終わっていたら，明日の予定を見せる
    const tomorrow = all.filter((e) => e.startDate >= tomorrowStart);
    if (tomorrow.length > 0) return { list: tomorrow, label: "明日" };
    return { list: today, label: "今日" };
  } catch (e) {
    console.error(e);
    return { list: [], label: "今日", error: true };
  }
}

async function loadReminders() {
  if (!CONFIG.showReminders) return [];
  try {
    const all = await Reminder.allIncomplete();
    return all
      .filter((r) => (r.dueDate ? r.dueDate < tomorrowStart : CONFIG.includeUndatedReminders))
      .sort((a, b) => {
        // 期限切れ → 今日 → 期限なし，同じなら優先度（1が高い，0はなし）
        const da = a.dueDate ? a.dueDate.getTime() : Infinity;
        const db = b.dueDate ? b.dueDate.getTime() : Infinity;
        if (da !== db) return da - db;
        const pa = a.priority || 10, pb = b.priority || 10;
        return pa - pb;
      });
  } catch (e) {
    console.error(e);
    const empty = [];
    empty.error = true; // 権限がないとき（「全部済み」と誤表示しないため）
    return empty;
  }
}

function battery() {
  const level = Device.batteryLevel();
  const charging = Device.isCharging();
  const pct = Math.round(level * 100);
  let symbol = "battery.0";
  if (level >= 0.88) symbol = "battery.100";
  else if (level >= 0.63) symbol = "battery.75";
  else if (level >= 0.38) symbol = "battery.50";
  else if (level >= 0.13) symbol = "battery.25";
  if (charging) symbol = "battery.100.bolt";
  const color = charging ? C.green : level < CONFIG.lowBattery ? C.red : C.sub;
  return { pct, symbol, color, charging };
}

// ---------- 部品 ----------
function addText(stack, str, size, color, { bold = false, lines = 1, scale = 0.8 } = {}) {
  const t = stack.addText(str);
  t.font = bold ? Font.boldSystemFont(size) : Font.systemFont(size);
  t.textColor = color;
  t.lineLimit = lines;
  t.minimumScaleFactor = scale;
  return t;
}

function addSymbol(stack, name, size, color) {
  const sym = SFSymbol.named(name);
  if (!sym) return null;
  sym.applyFont(Font.systemFont(size));
  const img = stack.addImage(sym.image);
  img.imageSize = new Size(size * 1.6, size);
  img.tintColor = color;
  return img;
}

function addBattery(stack, size = 11) {
  const b = battery();
  const row = stack.addStack();
  row.centerAlignContent();
  addSymbol(row, b.symbol, size, b.color);
  row.addSpacer(3);
  addText(row, `${b.pct}%`, size, b.color, { bold: b.pct < CONFIG.lowBattery * 100 });
}

// 予定 1 行：色の縦線＋時刻＋タイトル
function addEventRow(stack, ev, size, { showLocation = false } = {}) {
  const row = stack.addStack();
  row.centerAlignContent();

  const bar = row.addStack();
  bar.size = new Size(3, size * 1.6);
  bar.cornerRadius = 1.5;
  bar.backgroundColor = new Color(ev.calendar.color.hex);
  row.addSpacer(5);

  const col = row.addStack();
  col.layoutVertically();

  const top = col.addStack();
  top.centerAlignContent();
  let timeStr;
  if (ev.isAllDay) timeStr = "終日";
  else if (ev.startDate <= now) timeStr = `〜${hm(ev.endDate)}`; // 進行中
  else timeStr = hm(ev.startDate);
  const ongoing = !ev.isAllDay && ev.startDate <= now;
  addText(top, timeStr, size - 2, ongoing ? C.accent : C.sub, { bold: ongoing });
  top.addSpacer(4);
  addText(top, ev.title || "（タイトルなし）", size, C.text, { bold: true });

  if (showLocation && ev.location) {
    addText(col, ev.location.split("\n")[0], size - 3, C.sub);
  }
}

function addReminderRow(stack, r, size) {
  const row = stack.addStack();
  row.centerAlignContent();
  const overdue = r.dueDate && r.dueDate < todayStart;
  addSymbol(row, "circle", size - 1, overdue ? C.red : C.accent);
  row.addSpacer(2);
  addText(row, r.title || "", size, C.text);
  if (r.dueDate && !overdue && (r.dueDate.getHours() || r.dueDate.getMinutes())) {
    row.addSpacer(4);
    addText(row, hm(r.dueDate), size - 2, C.sub);
  }
  if (overdue) {
    row.addSpacer(4);
    addText(row, "期限切れ", size - 3, C.red, { bold: true });
  }
}

function addSectionTitle(stack, symbol, title, count, size = 10) {
  const row = stack.addStack();
  row.centerAlignContent();
  addSymbol(row, symbol, size, C.accent);
  row.addSpacer(2);
  addText(row, title, size, C.accent, { bold: true });
  if (count != null) {
    row.addSpacer(4);
    addText(row, `${count}件`, size, C.sub);
  }
}

function addMore(stack, rest, size) {
  if (rest > 0) addText(stack, `ほか ${rest} 件`, size - 2, C.sub);
}

function addEmpty(stack, msg, size) {
  addText(stack, msg, size, C.sub);
}

// 次の予定までの「あと○分」
function nextTimed(events) {
  return events.find((e) => !e.isAllDay && e.startDate > now);
}

// ---------- サイズ別レイアウト ----------
function buildSmall(w, ev, rem) {
  w.setPadding(14, 14, 14, 14);

  const head = w.addStack();
  head.centerAlignContent();
  addText(head, fmt(now, "M/d"), 22, C.text, { bold: true });
  head.addSpacer(4);
  addText(head, fmt(now, "(E)"), 14, isWeekend() ? C.red : C.sub, { bold: true });
  head.addSpacer();
  if (CONFIG.showBattery) addBattery(head, 9);

  w.addSpacer(8);

  const next = ev.list.find((e) => !e.isAllDay) || ev.list[0];
  if (CONFIG.showEvents) {
    if (next) {
      addText(w, `${ev.label}${next.startDate <= now && !next.isAllDay ? "・進行中" : "の次の予定"}`, 9, C.accent, { bold: true });
      w.addSpacer(2);
      addText(w, next.title || "（タイトルなし）", 14, C.text, { bold: true, lines: 2 });
      w.addSpacer(2);
      if (next.isAllDay) {
        addText(w, "終日", 11, C.sub);
      } else if (next.startDate > now) {
        const r = w.addStack();
        addText(r, `${hm(next.startDate)}・`, 11, C.sub);
        const d = r.addDate(next.startDate);
        d.applyRelativeStyle();
        d.font = Font.systemFont(11);
        d.textColor = C.sub;
      } else {
        addText(w, `${hm(next.endDate)} まで`, 11, C.sub);
      }
    } else {
      addEmpty(w, ev.error ? "カレンダーを許可してください" : "予定なし 🎉", 12);
    }
  }

  w.addSpacer();

  if (CONFIG.showReminders) {
    const row = w.addStack();
    row.centerAlignContent();
    addSymbol(row, "checklist", 10, rem.length ? C.accent : C.sub);
    row.addSpacer(2);
    const overdue = rem.filter((r) => r.dueDate && r.dueDate < todayStart).length;
    addText(row, rem.error ? "リマインダー未許可" : rem.length ? `やること ${rem.length}件` : "やること なし", 11, rem.length ? C.text : C.sub, { bold: true });
    if (overdue) {
      row.addSpacer(3);
      addText(row, `(${overdue}件 期限切れ)`, 9, C.red);
    }
  }

  w.url = "calshow:";
}

function buildMedium(w, ev, rem) {
  w.setPadding(12, 14, 12, 14);
  const body = w.addStack();

  // 左：日付カード
  const left = body.addStack();
  left.layoutVertically();
  left.size = new Size(78, 0);
  addText(left, fmt(now, "M月"), 12, C.accent, { bold: true });
  addText(left, fmt(now, "d"), 38, C.text, { bold: true, scale: 0.6 });
  addText(left, fmt(now, "EEEE"), 11, isWeekend() ? C.red : C.sub, { bold: true });
  left.addSpacer();
  if (CONFIG.showBattery) addBattery(left, 10);

  body.addSpacer(10);

  // 右：予定とリマインダー
  const right = body.addStack();
  right.layoutVertically();

  const maxLines = 5;
  let used = 0;

  if (CONFIG.showEvents) {
    const evStack = right.addStack();
    evStack.layoutVertically();
    evStack.url = "calshow:";
    addSectionTitle(evStack, "calendar", `${ev.label}の予定`, null, 10);
    evStack.addSpacer(3);
    // 中サイズは狭いので，時間のある予定を先に，終日の予定は後ろに回す
    const list = [...ev.list.filter((e) => !e.isAllDay), ...ev.list.filter((e) => e.isAllDay)];
    const evMax = CONFIG.showReminders && (rem.length || rem.error) ? 2 : 4;
    if (list.length === 0) {
      addEmpty(evStack, ev.error ? "カレンダーへのアクセスを許可してください" : "予定はありません", 11);
      used += 1;
    }
    list.slice(0, evMax).forEach((e) => { addEventRow(evStack, e, 12); evStack.addSpacer(3); used++; });
    addMore(evStack, list.length - evMax, 12);
  }

  if (CONFIG.showReminders && rem.length) {
    right.addSpacer(4);
    const rs = right.addStack();
    rs.layoutVertically();
    rs.url = "x-apple-reminderkit://";
    addSectionTitle(rs, "checklist", "やること", rem.length, 10);
    rs.addSpacer(2);
    const rMax = Math.max(1, Math.min(2, maxLines - used));
    rem.slice(0, rMax).forEach((r) => { addReminderRow(rs, r, 11); rs.addSpacer(1); });
  } else if (CONFIG.showReminders && rem.error) {
    right.addSpacer(4);
    addText(right, "リマインダーへのアクセスを許可してください", 10, C.sub);
  } else if (CONFIG.showReminders) {
    right.addSpacer(4);
    addText(right, "✓ 今日のやることは全部済み", 10, C.green);
  }
  right.addSpacer();
}

function buildLarge(w, ev, rem) {
  w.setPadding(16, 16, 16, 16);

  const head = w.addStack();
  head.bottomAlignContent();
  addText(head, fmt(now, "d"), 34, C.text, { bold: true });
  head.addSpacer(6);
  const hcol = head.addStack();
  hcol.layoutVertically();
  addText(hcol, fmt(now, "M月 yyyy"), 11, C.accent, { bold: true });
  addText(hcol, fmt(now, "EEEE"), 13, isWeekend() ? C.red : C.sub, { bold: true });
  head.addSpacer();
  if (CONFIG.showBattery) addBattery(head, 12);

  const next = nextTimed(ev.list);
  if (next) {
    w.addSpacer(6);
    const pill = w.addStack();
    pill.backgroundColor = C.card;
    pill.cornerRadius = 10;
    pill.setPadding(6, 10, 6, 10);
    pill.centerAlignContent();
    addSymbol(pill, "clock", 11, C.accent);
    pill.addSpacer(4);
    addText(pill, `次：${next.title}`, 12, C.text, { bold: true });
    pill.addSpacer();
    const d = pill.addDate(next.startDate);
    d.applyRelativeStyle();
    d.font = Font.boldSystemFont(11);
    d.textColor = C.accent;
    d.rightAlignText();
  }

  w.addSpacer(10);

  if (CONFIG.showEvents) {
    const es = w.addStack();
    es.layoutVertically();
    es.url = "calshow:";
    addSectionTitle(es, "calendar", `${ev.label}の予定`, ev.list.length, 11);
    es.addSpacer(5);
    const max = CONFIG.showReminders ? 5 : 9;
    if (ev.list.length === 0) addEmpty(es, ev.error ? "カレンダーへのアクセスを許可してください" : "予定はありません", 12);
    ev.list.slice(0, max).forEach((e) => { addEventRow(es, e, 13, { showLocation: true }); es.addSpacer(5); });
    addMore(es, ev.list.length - max, 13);
  }

  if (CONFIG.showReminders) {
    w.addSpacer(8);
    const rs = w.addStack();
    rs.layoutVertically();
    rs.url = "x-apple-reminderkit://";
    addSectionTitle(rs, "checklist", "やること", rem.length, 11);
    rs.addSpacer(5);
    const max = CONFIG.showEvents ? 5 : 10;
    if (rem.error) addEmpty(rs, "リマインダーへのアクセスを許可してください", 12);
    else if (rem.length === 0) addText(rs, "✓ 今日のやることは全部済み", 12, C.green);
    rem.slice(0, max).forEach((r) => { addReminderRow(rs, r, 12); rs.addSpacer(3); });
    addMore(rs, rem.length - max, 12);
  }

  w.addSpacer();
}

// ロック画面（長方形）：次の予定＋やること件数
function buildLockScreen(w, ev, rem) {
  const next = ev.list.find((e) => !e.isAllDay) || ev.list[0];
  const top = w.addStack();
  top.centerAlignContent();
  addSymbol(top, "calendar", 11, Color.white());
  top.addSpacer(3);
  addText(top, next ? `${next.isAllDay ? "終日" : hm(next.startDate)} ${next.title}` : "予定なし", 12, Color.white(), { bold: true });
  addText(w, `やること ${rem.length}件`, 11, Color.white());
  if (CONFIG.showBattery) addText(w, `電池 ${battery().pct}%`, 11, Color.white());
}

function isWeekend() {
  const d = now.getDay();
  return d === 0 || d === 6;
}

// ---------- 実行 ----------
const [ev, rem] = await Promise.all([loadEvents(), loadReminders()]);
const family = config.widgetFamily || "medium";
const w = new ListWidget();

if (family.startsWith("accessory")) {
  buildLockScreen(w, ev, rem);
} else {
  w.backgroundColor = C.bg;
  if (family === "small") buildSmall(w, ev, rem);
  else if (family === "large" || family === "extraLarge") buildLarge(w, ev, rem);
  else buildMedium(w, ev, rem);
}

// 次の予定が始まる頃か，15分後のどちらか早い方に更新をお願いする
// （実際の更新タイミングは iOS が決めるので目安）
const soon = new Date(now.getTime() + 15 * 60 * 1000);
const n = nextTimed(ev.list);
w.refreshAfterDate = n && n.startDate < soon ? n.startDate : soon;

if (config.runsInWidget) {
  Script.setWidget(w);
} else {
  // アプリ内で ▶ を押したときはプレビューを出す
  if (family === "small") await w.presentSmall();
  else if (family === "large") await w.presentLarge();
  else await w.presentMedium();
}
Script.complete();
