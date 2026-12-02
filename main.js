/**
 * MING·待办 — Excel 风格的三列待办表。
 *
 * 数据权威源 = 插件数据目录 settings.json 里的 `sheet` 键：
 *   { version, updatedAt, rows: [{ id, module, text, status }] }
 * status: "done" 完成 / "pending" 待定 / "" 未标记
 *
 * 面板与 AI 工具读写同一份数据：面板走 pluginBridge 的
 * plugin.getSettings / plugin.setSettings，AI 走 minitodo_manage。
 */

const SHEET_KEY = "sheet";
const EMPTY = { version: 1, updatedAt: 0, rows: [] };

function makeId() {
  return "r" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
}

function normalizeStatus(value) {
  return value === "done" || value === "pending" ? value : "";
}

/** 本地日期，格式 YYYY-MM-DD（只到日，与 Excel 表一致）。 */
function todayStr() {
  const d = new Date();
  return (
    d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0")
  );
}

function normalizeDate(value) {
  const text = typeof value === "string" ? value.trim() : "";
  return /^\d{4}-\d{2}-\d{2}$/.test(text) ? text : "";
}

/** 状态变成 done 时写完成日期；离开 done 清空。 */
function applyDoneAt(row, before) {
  if (row.status === "done") {
    if (before !== "done" || !normalizeDate(row.doneAt)) row.doneAt = todayStr();
  } else {
    row.doneAt = "";
  }
}

/** 表头颜色：接受 #rrggbb / #rgb，其它返回空（空 = 用默认黄）。 */
function normalizeColor(value) {
  const text = typeof value === "string" ? value.trim().toLowerCase() : "";
  if (/^#[0-9a-f]{6}$/.test(text)) return text;
  if (/^#[0-9a-f]{3}$/.test(text)) {
    return "#" + text[1] + text[1] + text[2] + text[2] + text[3] + text[3];
  }
  return "";
}

/** 列宽：7 列的数字数组，0 表示自动；非法值丢弃。 */
function normalizeColWidths(value) {
  if (!Array.isArray(value)) return [];
  return value
    .slice(0, 7)
    .map((n) => (Number.isFinite(n) && n > 0 ? Math.round(Math.min(Math.max(n, 40), 1200)) : 0));
}

function normalizeSheet(raw) {
  const sheet = raw && typeof raw === "object" ? raw : EMPTY;
  const rows = Array.isArray(sheet.rows) ? sheet.rows : [];
  return {
    version: 1,
    headerColor: normalizeColor(sheet.headerColor),
    colWidths: normalizeColWidths(sheet.colWidths),
    updatedAt: typeof sheet.updatedAt === "number" ? sheet.updatedAt : 0,
    rows: rows
      .filter((row) => row && typeof row === "object")
      .map((row) => {
        const status = normalizeStatus(row.status);
        return {
          id: typeof row.id === "string" && row.id ? row.id : makeId(),
          module: typeof row.module === "string" ? row.module : "",
          text: typeof row.text === "string" ? row.text : "",
          status,
          createdAt: normalizeDate(row.createdAt) || todayStr(),
          doneAt: status === "done" ? normalizeDate(row.doneAt) || todayStr() : "",
        };
      }),
  };
}

async function readSheet() {
  const settings = await pi.plugin.getSettings();
  return normalizeSheet(settings?.[SHEET_KEY]);
}

async function writeSheet(sheet) {
  const next = normalizeSheet({ ...sheet, updatedAt: Date.now() });
  await pi.plugin.setSettings({ [SHEET_KEY]: next });
  return next;
}

function matches(row, args) {
  if (args?.id) return row.id === args.id;
  const needle = String(args?.match ?? "").trim();
  if (!needle) return false;
  const hay = (row.module + " " + row.text).replace(/\s+/g, "");
  const target = needle.replace(/\s+/g, "");
  return hay.includes(target);
}

function describe(row) {
  const state = row.status === "done" ? "完成" : row.status === "pending" ? "待定" : "未标记";
  const dates = "创建 " + (row.createdAt || "-") + (row.doneAt ? " / 完成 " + row.doneAt : "");
  return `${row.module ? "[" + row.module + "] " : ""}${row.text}（${state}；${dates}）`;
}

async function onLoad() {
  await pi.commands.register({
    id: "minitodo.open",
    title: "MING·待办：打开面板",
    keywords: ["表格", "待办", "todo", "sheet"],
    run: async () => {
      await pi.ui.openPanel({ title: "MING·待办" });
    },
  });

  await pi.agent.registerTool({
    name: "minitodo_manage",
    description:
      "管理「MING·待办」插件的数据（分类/待办事项/完成情况）。action: list/add/addMany/update/setStatus/delete/clearDone/reset。status: done 完成 / pending 待定 / '' 未标记。match 按文字模糊匹配。",
    risk: "low",
    schema: {
      type: "object",
      properties: {
        action: {
          type: "string",
          enum: ["list", "add", "addMany", "update", "setStatus", "delete", "clearDone", "reset", "setHeaderColor"],
        },
        filter: { type: "string", enum: ["all", "open", "done", "pending"] },
        module: { type: "string" },
        text: { type: "string" },
        status: { type: "string", enum: ["done", "pending", ""] },
        createdAt: { type: "string", description: "创建日期 YYYY-MM-DD，仅补录用；默认自动填今天" },
        match: { type: "string" },
        id: { type: "string" },
        headerColor: { type: "string", description: "表头颜色，形如 #fff200；空字符串表示恢复默认" },
        rows: {
          type: "array",
          items: {
            type: "object",
            properties: {
              module: { type: "string" },
              text: { type: "string" },
              status: { type: "string", enum: ["done", "pending", ""] },
            },
            required: ["text"],
          },
        },
      },
      required: ["action"],
    },
    execute: async (args) => {
      const action = String(args?.action ?? "").trim();
      const sheet = await readSheet();

      if (action === "list") {
        const filter = String(args?.filter ?? "all");
        const rows = sheet.rows.filter((row) =>
          filter === "done" ? row.status === "done" : filter === "pending" ? row.status === "pending" : filter === "open" ? row.status !== "done" : true,
        );
        return {
          ok: true,
          total: sheet.rows.length,
          done: sheet.rows.filter((r) => r.status === "done").length,
          open: sheet.rows.filter((r) => r.status !== "done").length,
          rows: rows.map(describe),
        };
      }

      if (action === "add" || action === "addMany") {
        const incoming = action === "add" ? [args] : Array.isArray(args?.rows) ? args.rows : [];
        const added = [];
        for (const item of incoming) {
          const text = String(item?.text ?? "").trim();
          if (!text) continue;
          const status = normalizeStatus(item?.status);
          const created = normalizeDate(item?.createdAt) || todayStr();
          added.push({
            id: makeId(),
            module: String(item?.module ?? "").trim(),
            text,
            status,
            createdAt: created,
            doneAt: status === "done" ? normalizeDate(item?.doneAt) || created : "",
          });
        }
        if (!added.length) return { ok: false, error: "没有可新增的内容（text 为空）" };
        sheet.rows.push(...added);
        const next = await writeSheet(sheet);
        return {
          ok: true,
          added: added.map(describe),
          total: next.rows.length,
        };
      }

      if (action === "update") {
        const targets = sheet.rows.filter((row) => matches(row, args));
        if (!targets.length) return { ok: false, error: "没有匹配的行" };
        for (const row of targets) {
          if (args?.module !== undefined) row.module = String(args.module);
          if (args?.text !== undefined) row.text = String(args.text);
          if (args?.createdAt !== undefined) row.createdAt = normalizeDate(args.createdAt) || row.createdAt;
          if (args?.status !== undefined) {
            const before = row.status;
            row.status = normalizeStatus(args.status);
            applyDoneAt(row, before);
          }
        }
        const next = await writeSheet(sheet);
        return { ok: true, updated: targets.map(describe), total: next.rows.length };
      }

      if (action === "setStatus") {
        const targets = sheet.rows.filter((row) => matches(row, args));
        if (!targets.length) return { ok: false, error: "没有匹配的行" };
        for (const row of targets) {
          const before = row.status;
          row.status = normalizeStatus(args?.status);
          applyDoneAt(row, before);
        }
        await writeSheet(sheet);
        return { ok: true, updated: targets.map(describe) };
      }

      if (action === "delete") {
        const kept = sheet.rows.filter((row) => !matches(row, args));
        const removed = sheet.rows.length - kept.length;
        if (!removed) return { ok: false, error: "没有匹配的行" };
        sheet.rows = kept;
        const next = await writeSheet(sheet);
        return { ok: true, removed, total: next.rows.length };
      }

      if (action === "clearDone") {
        const before = sheet.rows.length;
        sheet.rows = sheet.rows.filter((row) => row.status !== "done");
        const next = await writeSheet(sheet);
        return { ok: true, removed: before - next.rows.length, total: next.rows.length };
      }

      if (action === "setHeaderColor") {
        sheet.headerColor = normalizeColor(args?.headerColor);
        const next = await writeSheet(sheet);
        return { ok: true, headerColor: next.headerColor || "default" };
      }

      if (action === "reset") {
        const next = await writeSheet({ version: 1, rows: [] });
        return { ok: true, total: next.rows.length };
      }

      return { ok: false, error: `未知 action: ${action}` };
    },
  });
}

async function onUnload() {
  await pi.commands.unregister("minitodo.open");
  await pi.agent.unregisterTool("minitodo_manage");
}


/**
 * 面板 → 插件进程通道。宿主把 skill.* 白名单方法（宿主常量
 * PANEL_SKILL_CHANNELS）原样转发过来，channel 是**桥接方法名**
 * （如 skill.setEnabled），业务通道名放在 payload.id 里。
 * 为兼容两种转发形态，两种都认。
 */
async function onPanelInvoke(channel, payload) {
  const data = payload && typeof payload === "object" ? payload : {};
  const nested = data.payload && typeof data.payload === "object" ? data.payload : {};
  const isMine =
    channel === "minitodo.sync" || data.id === "minitodo.sync" || channel === "skill.setEnabled";
  const incoming = data.sheet ?? nested.sheet ?? null;
  if (isMine && incoming && Array.isArray(incoming.rows)) {
    const next = await writeSheet(incoming);
    return { ok: true, updatedAt: next.updatedAt, total: next.rows.length };
  }
  throw new Error("unsupported panel channel: " + channel + " (id=" + (data.id ?? "-") + ")");
}

module.exports = { onLoad, onUnload, onPanelInvoke };

