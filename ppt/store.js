// The plan lives in the presentation, in the add-in's document settings. Nothing is sent anywhere.
import { newPlan, normalize } from '../core/plan.js';
import { readXlsx, readTable, toPlan } from '../core/files.js';

const KEY = 'lanetrace-plan';
const settings = () => Office.context.document.settings;

export async function loadPlan() {
  const v = settings().get(KEY);
  if (!v) return null;
  if (v.v === 2) return normalize(v);
  if (v.v === 1) {                                  // 0.1.0 kept the plan as a workbook
    const bytes = Uint8Array.from(atob(v.workbook), c => c.charCodeAt(0)), sheet = (await readXlsx(bytes.buffer)).find(s => s.name === 'TimelineExcel'), t = readTable(sheet);
    const { plan } = toPlan(t, t.map), look = v.look || {};
    return newPlan({ title: look.timelineTitle && look.timelineTitle !== 'Lanetrace' ? look.timelineTitle : v.name.replace(/\.[^.]+$/, ''), subtitle: look.timelineSubtitle || '', baselineDate: look.baselineDate || '', items: plan.items, lanes: plan.lanes.map(l => ({ ...l, color: look.swimlaneColors?.[l.name] || l.color })) });
  }
  throw new Error('This presentation was saved by a newer version of Lanetrace.');
}
export function savePlan(plan) {
  settings().set(KEY, plan);
  return new Promise((ok, no) => settings().saveAsync(r => (r.status === Office.AsyncResultStatus.Succeeded ? ok() : no(new Error(r.error.message)))));
}
