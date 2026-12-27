import type { Repeat } from "../types/todo.js";
export function nextDue(
  value: string,
  repeat: Repeat,
  every = 1,
  unit = "day",
): string {
  const date = new Date(`${value}T12:00:00`);
  if (Number.isNaN(date.getTime())) return value;
  const day = date.getDate();
  const interval = repeat === "custom" ? Math.min(999, Math.max(1, every)) : 1;
  const monthly =
      repeat === "monthly" || (repeat === "custom" && unit === "month"),
    yearly = repeat === "yearly" || (repeat === "custom" && unit === "year");
  if (monthly || yearly) {
    date.setDate(1);
    if (monthly) date.setMonth(date.getMonth() + interval);
    else date.setFullYear(date.getFullYear() + interval);
    const max = new Date(date.getFullYear(), date.getMonth() + 1, 0).getDate();
    date.setDate(Math.min(day, max));
  } else {
    date.setDate(
      day +
        (repeat === "weekly"
          ? 7
          : repeat === "custom"
            ? (unit === "week" ? 7 : 1) * interval
            : 1),
    );
    if (repeat === "weekdays")
      while ([0, 6].includes(date.getDay())) date.setDate(date.getDate() + 1);
  }
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}
