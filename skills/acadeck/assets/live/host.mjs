import {canon, conflicts, Drift, equal, execute, FIELDS, replaceRange} from "./transaction.mjs";

const $ = id => document.getElementById(id);
let current = null, timer = null, busy = false;

function status(message) { $("status").textContent = message; }

function officeUrl() {
  const url = Office.context.document.url;
  if (url) return Promise.resolve(url);
  return new Promise((resolve, reject) => Office.context.document.getFilePropertiesAsync(result => {
    if (result.status === Office.AsyncResultStatus.Succeeded && result.value.url) resolve(result.value.url);
    else reject(new Error("请先保存并打开要连接的测试稿或共享演示文稿。"));
  }));
}
async function fingerprint() {
  const parsed = new URL(await officeUrl());
  // Signed query parameters and UI view tokens are never sent to the relay.
  const raw = parsed.origin + parsed.pathname;
  const result = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(raw));
  return Array.from(new Uint8Array(result), byte => byte.toString(16).padStart(2, "0")).join("");
}
async function post(route, data, session = current) {
  const response = await fetch(route, {
    method: "POST", headers: {"Content-Type": "application/json", Authorization: "Bearer " + session.secret},
    body: JSON.stringify({room: session.room, editor: session.editor, ...data}),
  });
  const body = await response.json();
  if (!response.ok) throw new Error(body.error);
  return body;
}

function canReadText(shape) {
  // Office.js cannot tell whether an ostensibly ordinary shape contains OMML.
  // Selection Pane opt-in makes text edits unambiguous without rewriting the slide.
  return shape.name.startsWith("aca-live:") && ["textbox", "geometricshape"].includes(shape.type.toLowerCase());
}

async function shapesOn(ctx, ids, selected = null) {
  const refs = ids.map(id => ctx.presentation.slides.getItemOrNullObject(id));
  refs.forEach(s => s.load("id"));
  await ctx.sync();
  const active = refs.filter(slide => !slide.isNullObject);
  active.forEach(slide => slide.shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height"));
  await ctx.sync();
  const rows = {};
  for (const slide of active) {
    rows[slide.id] = slide.shapes.items.filter(shape => !selected || selected.has(slide.id + "/" + shape.id))
      .map(shape => {
        const record = {id: shape.id, name: shape.name, fields: {}};
        const range = canReadText(shape) ? shape.textFrame.textRange : null;
        range?.load("text");
        return {record, range, shape};
      });
  }
  await ctx.sync();
  for (const page of Object.values(rows)) for (const {record, range, shape} of page) {
    for (const name of FIELDS) {
      if (name !== "text") record.fields[name] = shape[name];
    }
    if (range && range.text.length <= 6000) record.fields.text = canon(range.text);
  }
  return rows;
}

const snapshot = pages => Object.fromEntries(Object.entries(pages).map(([id, rows]) => [id, rows.map(x => x.record)]));

export const adapter = {
  read(ids) {
    return PowerPoint.run(async ctx => snapshot(await shapesOn(ctx, ids)));
  },
  write(changes, authorize) {
    return PowerPoint.run(async ctx => {
      const keys = new Set(changes.map(x => x.slide + "/" + x.shape));
      const refs = await shapesOn(ctx, [...new Set(changes.map(x => x.slide))], keys);
      const checked = snapshot(refs);
      const issues = conflicts(checked, changes);
      if (issues.length) throw new Drift(issues);
      await authorize();
      for (const entry of changes) {
        const {record, range, shape} = refs[entry.slide].find(item => item.record.id === entry.shape);
        if (equal(entry.field, record.fields[entry.field], entry.after)) continue;
        if (entry.field === "text") replaceRange(range, range.text, entry.after);
        else shape[entry.field] = entry.after;
      }
      await ctx.sync();
    });
  },
};

async function poll() {
  if (!current || busy) return;
  const session = current;
  busy = true;
  try {
    if (await fingerprint() !== session.document) throw new Error("当前打开的演示文稿已变化。");
    const {job} = await post("/editor/next", {}, session);
    if (!job) return;
    status("Agent 正在核对目标页。");
    const result = await execute(job, adapter, async () => {
      if (current !== session || await fingerprint() !== session.document) {
        throw new Error("PowerPoint 会话已变化。");
      }
      await post("/editor/authorize", {id: job.id, lease: job.lease}, session);
    });
    await post("/editor/finish", {id: job.id, lease: job.lease, ...result}, session);
    $("details").textContent = JSON.stringify({id: job.id, status: result.status, details: result.details}, null, 2);
    if (result.status === "needs-review") $("job-id").value = job.id;
    status("上一次操作 " + result.status);
  } catch (error) {
    disconnect();
    status(String(error.message || error));
  } finally {
    busy = false;
  }
}

function disconnect() {
  clearInterval(timer);
  timer = null;
  current = null;
  $("connect").disabled = false;
  $("disconnect").disabled = true;
}
async function connect() {
  try {
    $("connect").disabled = true;
    const secret = $("secret").value.trim(), room = $("room").value.trim();
    if (!secret || !room) throw new Error("请输入房间和编辑口令。");
    const session = {secret, room, document: await fingerprint()};
    const result = await post("/editor/connect", {document: session.document}, session);
    current = {...session, editor: result.editor};
    $("secret").value = "";
    $("disconnect").disabled = false;
    status("已连接。PowerPoint 负责同步其他共编者的编辑。");
    timer = setInterval(poll, 500);
  } catch (error) {
    disconnect();
    status(String(error.message || error));
  }
}

Office.onReady(info => {
  if (info.host !== Office.HostType.PowerPoint ||
      !Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) {
    status("需要支持 PowerPointApi 1.5 的 Microsoft PowerPoint。");
    return;
  }
  $("connect").disabled = false;
  $("connect").onclick = connect;
  $("disconnect").onclick = () => { disconnect(); status("已断开。"); };
  $("selected").onclick = async () => {
    try {
      const ids = await PowerPoint.run(async ctx => {
        const slides = ctx.presentation.getSelectedSlides();
        slides.load("items/id");
        await ctx.sync();
        return slides.items.map(s => s.id);
      });
      $("details").textContent = "选中页 ID " + ids.join(", ");
    } catch (error) { status(String(error.message || error)); }
  };
  $("ack").onclick = async () => {
    try {
      await post("/editor/ack", {id: $("job-id").value.trim()});
      $("job-id").value = "";
      status("已确认人工核对。后续任务可以继续。");
    } catch (error) { status(String(error.message || error)); }
  };
  status("先打开已保存的测试稿或共享演示文稿。");
});
