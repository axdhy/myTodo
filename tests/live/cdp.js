async (task, step, recheck, live) => {
  const $ = (selector) => document.querySelector(selector);
  const wait = async (check, timeout = 20000) => {
    const end = Date.now() + timeout;
    while (Date.now() < end) {
      if (check()) return true;
      await new Promise((resolve) => setTimeout(resolve, 200));
    }
    return false;
  };
  if (!live) {
    return (await wait(() => $(".search-field, main.entry button"))) ? 44 : 11;
  }
  if (
    !task.startsWith("myTodo ") ||
    !step ||
    (!window.liveCheck && $(".ms-controls"))
  )
    return 10;
  const edit = (el, value) => {
    el.value = value;
    el.dispatchEvent(new Event("input", { bubbles: true }));
  };
  if (!(await wait(() => $(".ms-controls") && $(".search-field")))) return 11;
  edit($(".search-field"), task);
  const rows = () =>
    [...document.querySelectorAll(".task-title")].filter(
      (el) => el.textContent.trim() === task,
    );
  if (!(await wait(() => rows().length === 1))) return 12;
  rows()[0].click();
  const input = () => $('input[aria-label="第 1 步名称"]');
  if (!(await wait(input))) return 13;
  if (input().value !== step || !input().closest(".step-completed")) return 14;
  if (recheck) return 43;
  const sync = () => $(".ms-controls > button");
  if (!(await wait(() => sync() && !sync().disabled, 150000))) return 15;
  $(".ms-controls summary").click();
  const pull = [
    ...document.querySelectorAll(".ms-controls details button"),
  ].find((el) => el.textContent.trim() === "仅拉取");
  if (!pull || pull.disabled) return 16;
  pull.click();
  if (!(await wait(() => sync()?.disabled))) return 17;
  const until = Date.now() + 210000;
  while (sync()?.disabled && Date.now() < until) {
    await new Promise((resolve) => setTimeout(resolve, 500));
  }
  if (sync()?.disabled) return 18;
  if (
    !$(".ms-controls small[role=status]")
      ?.textContent.trim()
      .startsWith("已读取微软任务")
  )
    return 19;
  if (!(await wait(() => rows().length === 1))) return 20;
  if (!input()) rows()[0].click();
  if (
    !(await wait(input)) ||
    input().value !== step ||
    !input().closest(".step-completed")
  )
    return 21;
  for (const label of ["开始日期", "截止日期"]) {
    const selector = '[aria-label="' + label + '"]';
    $("button" + selector)?.click();
    const popup = () => $(".popup" + selector);
    if (
      !(await wait(
        () => popup() && getComputedStyle(popup()).visibility === "visible",
      ))
    )
      return 60;
    const panel = popup(),
      r = panel.getBoundingClientRect();
    if (
      r.left < 0 ||
      r.top < 0 ||
      r.right > innerWidth + 1 ||
      r.bottom > innerHeight + 1 ||
      !panel.contains(
        document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2),
      ) ||
      getComputedStyle(panel).backgroundColor === "rgba(0, 0, 0, 0)"
    )
      return 61;
    panel.dispatchEvent(
      new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
    );
    if (!(await wait(() => !popup()))) return 62;
  }
  if (!window.liveCheck) return 63;
  $('button[aria-label="删除任务"]')?.click();
  if (!(await wait(() => $("dialog.delete-confirm[open]")))) return 64;
  const dialog = $("dialog.delete-confirm[open]"),
    box = dialog.getBoundingClientRect();
  const centered =
    Math.abs(box.x + box.width / 2 - innerWidth / 2) < 3 &&
    Math.abs(box.y + box.height / 2 - innerHeight / 2) < 3;
  dialog.querySelector('button[value="cancel"]').click();
  if (
    !centered ||
    !(await wait(
      () => !dialog.open && rows().length === 1 && input()?.value === step,
    ))
  )
    return 65;
  const temp = step + " · CDP " + crypto.randomUUID().slice(0, 6);
  let verify;
  try {
    verify = await window.liveCheck(task, step, temp);
  } catch {
    return 22;
  }
  const upload = async (from, to) => {
    if (!input() && rows().length === 1) rows()[0].click();
    if (
      !(await wait(input)) ||
      input().value !== from ||
      !input().closest(".step-completed") ||
      sync().disabled
    )
      return 1;
    edit(input(), to);
    await new Promise((resolve) => setTimeout(resolve, 800));
    if (
      !(await wait(
        () =>
          $(".sync-state")?.textContent.trim() === "已保存到本机" &&
          input()?.value === to,
      ))
    )
      return 2;
    sync().click();
    if (!(await wait(() => sync()?.disabled))) return 3;
    if (!(await wait(() => sync() && !sync().disabled, 180000))) return 4;
    if (
      !$(".ms-controls small[role=status]")
        ?.textContent.trim()
        .startsWith("已与微软核对，写入 1 项")
    )
      return 5;
    return 0;
  };
  let result = 30;
  try {
    const status = await upload(step, temp);
    result = status ? 30 + status : 36;
  } finally {
    let changed = false;
    try {
      changed = await verify(true);
    } catch {}
    if (changed && result === 36) result = 42;
    const restored = await upload(temp, step);
    if (restored) return 50 + restored;
    if (!(await verify(false))) return 56;
    if (input()?.value !== step || !input()?.closest(".step-completed"))
      return 57;
  }
  return result;
};
