export function assertExtensionData(
  value: unknown,
): asserts value is Record<string, unknown> {
  if (
    !value ||
    typeof value !== "object" ||
    Array.isArray(value) ||
    Object.keys(value).length > 100
  )
    throw new Error("扩展属性必须是最多 100 项的 JSON 对象。");
  for (const [key, item] of Object.entries(value)) {
    if (
      !/^[A-Za-z_][A-Za-z0-9_]*$/.test(key) ||
      ["id", "extensionName", "constructor", "prototype", "__proto__"].includes(
        key,
      )
    )
      throw new Error("属性名仅支持字母、数字和下划线，不能使用保留字段。");
    const scalar = (x: unknown) =>
      x === null ||
      typeof x === "boolean" ||
      (typeof x === "string" && x.length <= 10000) ||
      (typeof x === "number" && Number.isFinite(x));
    if (Array.isArray(item)) {
      if (
        item.length > 100 ||
        item.some((x) => x === null || !scalar(x)) ||
        new Set(item.map((x) => typeof x)).size > 1
      )
        throw new Error(
          "属性数组最多 100 项，且应为相同类型的文本、数字或布尔值。",
        );
    } else if (!scalar(item))
      throw new Error(
        "属性值支持文本、数字、布尔、空值或基本值数组；不支持嵌套对象。",
      );
  }
}
export function extensionPayload(fields: Record<string, unknown>) {
  const result = { ...fields };
  for (const [key, value] of Object.entries(fields))
    if (Array.isArray(value))
      result[key + "@odata.type"] =
        "#Collection(" +
        (typeof value[0] === "number"
          ? "Double"
          : typeof value[0] === "boolean"
            ? "Boolean"
            : "String") +
        ")";
  return result;
}
