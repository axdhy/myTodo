export const recurrenceTypes = [
  "daily",
  "weekly",
  "absoluteMonthly",
  "relativeMonthly",
  "absoluteYearly",
  "relativeYearly",
] as const;
export interface RecurrenceDraft {
  type: string;
  interval: number;
  days: string[];
  day: number;
  month: number;
  index: string;
  firstDay: string;
  start: string;
  range: string;
  end: string;
  count: number;
  zone: string;
}
const weekdays = [
  "sunday",
  "monday",
  "tuesday",
  "wednesday",
  "thursday",
  "friday",
  "saturday",
];
const labels: Record<string, string> = {
  daily: "天",
  weekly: "周",
  absoluteMonthly: "月",
  relativeMonthly: "月",
  absoluteYearly: "年",
  relativeYearly: "年",
};
export function recurrenceDraft(value: any, start: string): RecurrenceDraft {
  const anchor = new Date((value?.range?.startDate || start) + "T12:00:00Z");
  const p = value?.pattern || {},
    r = value?.range || {};
  return {
    type: p.type || "daily",
    interval: p.interval || 1,
    days: [...(p.daysOfWeek || [weekdays[anchor.getUTCDay()] || "monday"])],
    day: p.dayOfMonth || anchor.getUTCDate() || 1,
    month: p.month || anchor.getUTCMonth() + 1 || 1,
    index: p.index || "first",
    firstDay: p.firstDayOfWeek || "sunday",
    start: r.startDate || start,
    range: r.type || "noEnd",
    end: r.endDate && r.endDate !== "0001-01-01" ? r.endDate : start,
    count: r.numberOfOccurrences || 10,
    zone: r.recurrenceTimeZone || "China Standard Time",
  };
}
function validDate(value: string) {
  return (
    /^\d{4}-\d{2}-\d{2}$/.test(value) &&
    !Number.isNaN(Date.parse(value + "T00:00:00Z")) &&
    new Date(value + "T00:00:00Z").toISOString().slice(0, 10) === value
  );
}
export function buildRecurrence(d: RecurrenceDraft, existing: any = null) {
  if (
    !recurrenceTypes.includes(d.type as any) ||
    !Number.isInteger(d.interval) ||
    d.interval < 1 ||
    d.interval > 999
  )
    throw new Error("请选择有效重复频率和间隔。");
  if (!validDate(d.start)) throw new Error("重复开始日期无效。");
  const p: any = { type: d.type, interval: d.interval };
  if (["weekly", "relativeMonthly", "relativeYearly"].includes(d.type)) {
    if (!d.days.length || d.days.some((x) => !weekdays.includes(x)))
      throw new Error("至少选择一个有效星期。");
    p.daysOfWeek = [...d.days];
  }
  if (d.type === "weekly") {
    if (!weekdays.includes(d.firstDay)) throw new Error("每周起始日无效。");
    p.firstDayOfWeek = d.firstDay;
  }
  if (d.type.startsWith("relative")) {
    if (!["first", "second", "third", "fourth", "last"].includes(d.index))
      throw new Error("相对日期序号无效。");
    p.index = d.index;
  }
  if (d.type.startsWith("absolute")) {
    if (!Number.isInteger(d.day) || d.day < 1 || d.day > 31)
      throw new Error("每月日期应在 1–31 之间。");
    p.dayOfMonth = d.day;
  }
  if (d.type.endsWith("Yearly")) {
    if (!Number.isInteger(d.month) || d.month < 1 || d.month > 12)
      throw new Error("月份应在 1–12 之间。");
    p.month = d.month;
  }
  const r: any = { type: d.range, startDate: d.start };
  if (d.zone) r.recurrenceTimeZone = d.zone;
  if (d.range === "endDate") {
    if (!validDate(d.end) || d.end < d.start)
      throw new Error("结束日期不能早于开始日期。");
    r.endDate = d.end;
  } else if (d.range === "numbered") {
    if (!Number.isInteger(d.count) || d.count < 1 || d.count > 999)
      throw new Error("重复次数应在 1–999 之间。");
    r.numberOfOccurrences = d.count;
  } else if (d.range !== "noEnd") throw new Error("重复范围无效。");
  // Preserve future/custom properties without retaining known fields that no longer apply.
  const knownP = new Set([
      "type",
      "interval",
      "daysOfWeek",
      "firstDayOfWeek",
      "index",
      "dayOfMonth",
      "month",
    ]),
    knownR = new Set([
      "type",
      "startDate",
      "recurrenceTimeZone",
      "endDate",
      "numberOfOccurrences",
    ]);
  return {
    pattern: {
      ...Object.fromEntries(
        Object.entries(existing?.pattern || {}).filter(([k]) => !knownP.has(k)),
      ),
      ...p,
    },
    range: {
      ...Object.fromEntries(
        Object.entries(existing?.range || {}).filter(([k]) => !knownR.has(k)),
      ),
      ...r,
    },
  };
}
export function recurrenceSummary(value: any): string {
  if (!value?.pattern) return "不重复";
  const p = value.pattern,
    r = value.range || {};
  const names: Record<string, string> = {
    sunday: "日",
    monday: "一",
    tuesday: "二",
    wednesday: "三",
    thursday: "四",
    friday: "五",
    saturday: "六",
  };
  let result = `每 ${p.interval || 1} ${labels[p.type] || p.type}`;
  if (String(p.type).endsWith("Yearly") && p.month) result += `，${p.month} 月`;
  if (String(p.type).startsWith("absolute") && p.dayOfMonth)
    result += `，${p.dayOfMonth} 日`;
  if (String(p.type).startsWith("relative") && p.index)
    result += `，${({ first: "第一个", second: "第二个", third: "第三个", fourth: "第四个", last: "最后一个" } as Record<string, string>)[p.index] || p.index}`;
  if (
    (p.type === "weekly" || String(p.type).startsWith("relative")) &&
    p.daysOfWeek?.length
  )
    result +=
      "，周" + p.daysOfWeek.map((d: string) => names[d] || d).join("、");
  if (r.startDate) result += `；${r.startDate} 起`;
  result +=
    r.type === "endDate"
      ? `，至 ${r.endDate}`
      : r.type === "numbered"
        ? `，共 ${r.numberOfOccurrences} 次`
        : "，无结束日期";
  if (r.recurrenceTimeZone) result += `（${r.recurrenceTimeZone}）`;
  return result;
}
export function safeResourceUrl(value: string) {
  try {
    const u = new URL(value);
    return ["http:", "https:"].includes(u.protocol) ? u.href : undefined;
  } catch {
    return undefined;
  }
}
export function displayTime(value?: string) {
  if (!value) return "未记录";
  const date = new Date(
    /(?:Z|[+-]\d\d:\d\d)$/.test(value) ? value : value + "+08:00",
  );
  return Number.isNaN(date.getTime())
    ? value
    : date.toLocaleString("zh-CN", {
        timeZone: "Asia/Shanghai",
        hour12: false,
      });
}

export function recurrenceForTask(t: {
  recurrence?: Record<string, unknown> | null;
  repeat: string;
  repeatEvery?: number;
  repeatUnit?: string;
  due: string;
  createdAt: string;
}) {
  if (t.recurrence !== undefined) return t.recurrence;
  if (!t.repeat) return null;
  const draft = recurrenceDraft(null, t.due || t.createdAt.slice(0, 10));
  const unit = t.repeat === "custom" ? t.repeatUnit || "day" : t.repeat;
  draft.type =
    (
      {
        day: "daily",
        week: "weekly",
        month: "absoluteMonthly",
        year: "absoluteYearly",
        monthly: "absoluteMonthly",
        yearly: "absoluteYearly",
        weekdays: "weekly",
      } as Record<string, string>
    )[unit] || unit;
  draft.interval = t.repeat === "custom" ? t.repeatEvery || 1 : 1;
  const date = new Date(draft.start + "T12:00:00Z");
  draft.day = date.getUTCDate();
  draft.month = date.getUTCMonth() + 1;
  draft.days =
    t.repeat === "weekdays"
      ? ["monday", "tuesday", "wednesday", "thursday", "friday"]
      : [weekdays[date.getUTCDay()]!];
  try {
    return buildRecurrence(draft);
  } catch {
    return null;
  }
}

export function fieldTimestamp(value?: string) {
  if (!value) return 0;
  const t = new Date(
    /(?:Z|[+-]\d\d:\d\d)$/.test(value) ? value : value + "+08:00",
  ).getTime();
  return Number.isNaN(t) ? 0 : t;
}
export function calendarDay(value?: string) {
  const t = fieldTimestamp(value);
  if (!t) return "未记录完成日期";
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Shanghai",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(t);
  const get = (k: string) => parts.find((p) => p.type === k)?.value;
  return `${get("year")}-${get("month")}-${get("day")}`;
}
