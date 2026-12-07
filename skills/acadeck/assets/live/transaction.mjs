// Shared with the local fake-host tests. Office's coauthoring engine owns remote writes.
export const FIELDS = ["text", "left", "top", "width", "height"];

export class Drift extends Error {
  constructor(details) {
    super("PowerPoint changes arrived before the write");
    this.details = details;
  }
}

export const canon = value => typeof value === "string" ? value.replace(/\r\n?/g, "\n") : value;
export function equal(field, left, right) {
  return field === "text" ? canon(left) === canon(right)
    : typeof left === "number" && typeof right === "number" && Math.abs(left - right) <= 0.025;
}

function currentValue(snapshot, entry) {
  return snapshot[entry.slide]?.find(shape => shape.id === entry.shape)?.fields[entry.field];
}

export function conflicts(snapshot, changes, field = "before") {
  return changes.flatMap(entry => {
    const actual = currentValue(snapshot, entry);
    if (equal(entry.field, actual, entry[field]) || field === "before" && equal(entry.field, actual, entry.after)) {
      return [];
    }
    return [{slide: entry.slide, shape: entry.shape, field: entry.field,
             expected: entry[field], actual: actual ?? null, requested: entry.after}];
  });
}

export function difference(previous, current) {
  const changes = [];
  for (const [slide, olds] of Object.entries(previous)) {
    if (!(slide in current)) {
      changes.push({slide, change: "slide-missing"});
      continue;
    }
    const before = new Map(olds.map(shape => [shape.id, shape]));
    const after = new Map(current[slide].map(shape => [shape.id, shape]));
    for (const [shape, prior] of before) {
      const newer = after.get(shape);
      if (!newer) {
        changes.push({slide, shape, change: "removed", name: prior.name});
        continue;
      }
      if (prior.name !== newer.name) {
        changes.push({slide, shape, field: "name", before: prior.name, after: newer.name});
      }
      for (const field of FIELDS) {
        const left = prior.fields[field], right = newer.fields[field];
        if (left === undefined && right === undefined || equal(field, left, right)) continue;
        changes.push({slide, shape, field, before: left ?? null, after: right ?? null, name: newer.name});
      }
    }
    for (const [shape, newer] of after) {
      if (!before.has(shape)) changes.push({slide, shape, change: "added", name: newer.name});
    }
  }
  return changes;
}

export async function execute(job, adapter, authorize) {
  let before = {}, phase = "read";
  try {
    before = await adapter.read(job.slides);
    const changes = difference(job.baseline, before);
    if (job.kind === "inspect") {
      return {status: "checked", snapshot: before, details: changes};
    }
    const issues = conflicts(before, job.changes);
    if (issues.length) return {status: "conflict", snapshot: before, details: [...changes, ...issues]};
    const pending = job.changes.filter(entry => !equal(entry.field, currentValue(before, entry), entry.after));
    if (pending.length) {
      phase = "write";
      // The adapter re-reads targeted values in the very same PowerPoint.run.
      await adapter.write(pending, authorize);
    }
    phase = "read-back";
    const snapshot = await adapter.read(job.slides);
    const requested = new Map(job.changes.map(entry => [entry.slide + "/" + entry.shape + "/" + entry.field, entry]));
    const targets = new Set(job.changes.map(entry => entry.slide + "/" + entry.shape));
    const intervening = difference(before, snapshot).filter(delta =>
      !requested.has(delta.slide + "/" + delta.shape + "/" + delta.field));
    const drift = conflicts(snapshot, job.changes, "after");
    const unexpected = intervening.some(delta => targets.has(delta.slide + "/" + delta.shape));
    return drift.length || unexpected
      ? {status: "needs-review", snapshot, details: [...changes, ...intervening, ...drift], unverified: true}
      : {status: "applied", snapshot, details: [...changes, ...intervening]};
  } catch (error) {
    if (error instanceof Drift) {
      return {status: "conflict", snapshot: before, details: [...difference(job.baseline, before), ...error.details]};
    }
    return {status: phase === "read" ? "rejected" : "needs-review", snapshot: before,
            details: [{message: String(error.message || error).slice(0, 600), phase}],
            unverified: phase !== "read"};
  }
}

export function replaceRange(range, before, after) {
  // Keep the text runs outside the changed region. Office.js uses UTF-16 offsets.
  let head = 0, tail = 0;
  const oldText = before.replace(/\r\n?/g, "\n"), next = after.replace(/\r\n?/g, "\n");
  while (head < Math.min(oldText.length, next.length) && oldText[head] === next[head]) head++;
  while (tail < Math.min(oldText.length, next.length) - head &&
         oldText[oldText.length - 1 - tail] === next[next.length - 1 - tail]) tail++;
  const len = oldText.length - head - tail;
  const inserted = next.slice(head, next.length - tail);
  if (!oldText.length) {
    range.text = next;
  } else if (len) {
    range.getSubstring(head, len).text = inserted;
  } else if (head) {
    range.getSubstring(head - 1, 1).text = oldText[head - 1] + inserted;
  } else {
    range.getSubstring(0, 1).text = inserted + oldText[0];
  }
}
