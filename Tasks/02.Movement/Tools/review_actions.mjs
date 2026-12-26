// Составной статус нужен только для отображения. Расчёты используют исходную операцию.
export function reviewActions(records, groups) {
  const sheets = ["Список", "Відсутні", "Прибули", "ТВО", "Продовольче", "Сухпрод"];
  const people = new Map();
  const names = new Map();
  const entries = [];
  for (const sheet of sheets) {
    for (const row of groups[sheet] ?? records.filter(r => r["Лист"] === sheet)) {
      const id = String(row["ІПН"] || row["Поля"]?.["ІН"] || row["ІН"] || "").trim();
      const name = String(row["ПІБ"] ?? "").trim().replace(/\s+/g, " ").toUpperCase();
      if (!name && !id) continue;
      if (!names.has(name)) names.set(name, new Set());
      if (id) names.get(name).add(id);
      entries.push({ sheet, row, name, id });
    }
  }
  for (const entry of entries) {
    const { id, name } = entry;
    const candidates = names.get(name);
    if (!id && candidates.size > 1) continue;
    const key = id || candidates.values().next().value || "ПІБ:" + name;
    if (!people.has(key)) people.set(key, []);
    people.get(key).push(entry);
  }
  const result = new Map();
  for (const person of people.values()) {
    if (new Set(person.map(e => e.sheet)).size < 2) continue;
    const actions = new Map();
    for (const { row, sheet } of person) {
      const fallback = sheet === "Сухпрод" ? "Видати сухпайок" : sheet === "Продовольче"
        ? (row["Виключення"] ? "Зняти з продовольчого забезпечення" : "Зарахувати на продовольче забезпечення") : "";
      for (const part of (row["Дія"] || fallback).split(" | ")) {
        const key = part.replace(/^\[Зміна статусу\]\s*/, "").trim();
        if (key && (!actions.has(key) || part.startsWith("[Зміна статусу]"))) actions.set(key, part);
      }
    }
    if (actions.size < 2) continue;
    if (actions.has("Зарахувати до списку") && actions.has("Закрити ТП")) actions.set("Закрити ТП", "Закрити ТП");
    const status = [...actions.values()].join(" | ");
    for (const { row } of person) result.set(row, status);
  }
  return result;
}