import { GraphClient } from "../../src/sync/microsoft";
let allowed,
  expected,
  count = 0;
export async function guarded(send, input, init) {
  const url = new URL(input);
  if (
    (init.method || "GET") !== "GET" &&
    url.hostname !== "login.microsoftonline.com"
  ) {
    if (!allowed || url.href !== allowed || init.method !== "PATCH")
      throw Error("Non-target write blocked");
    const body = JSON.parse(init.body);
    if (
      Object.keys(body).length !== 2 ||
      body.isChecked !== true ||
      body.displayName !== expected
    )
      throw Error("Unexpected patch");
    expected = undefined;
    const response = await send(input, init);
    if (response.ok) count++;
    return response;
  }
  return send(input, init);
}
function only(rows) {
  if (rows.length !== 1) throw Error("Target not unique");
  return rows[0];
}
export function install(session) {
  window.liveCheck = async (title, name, temp) => {
    const client = new GraphClient((await session.tokens()).graph);
    const root = "/v1.0/me/todo/lists";
    const list = only(
      (await client.collection(root)).filter(
        (x) => x.wellknownListName === "defaultList",
      ),
    );
    const tasks = root + "/" + encodeURIComponent(list.id) + "/tasks";
    const task = only(
      (await client.collection(tasks)).filter((x) => x.title === title),
    );
    const steps = tasks + "/" + encodeURIComponent(task.id) + "/checklistItems";
    const step = only(await client.collection(steps));
    if (step.displayName !== name || step.isChecked !== true)
      throw Error("Precondition");
    const path = steps + "/" + encodeURIComponent(step.id);
    allowed = "https://graph.microsoft.com" + path;
    expected = temp;
    return async (restore) => {
      if (restore) expected = name;
      const item = await client.request(path);
      return (
        item.id === step.id &&
        item.displayName === (restore ? temp : name) &&
        item.isChecked === true &&
        count === (restore ? 1 : 2)
      );
    };
  };
}
