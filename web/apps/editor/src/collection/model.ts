import { webLink } from "@open-office/schema/artifact";
import { request } from "../api.js";

export const kinds = { text: "单行文字", longText: "多行文字", single: "单选", multiple: "多选", number: "数字", date: "日期",
  email: "邮箱", phone: "电话", dropdown: "下拉选择", rating: "五星评分" };
export type Kind = keyof typeof kinds;
export interface Picture { src: string; alt: string }
export interface Resource { href: string; label: string }
export interface Ending { closing: string; closingImage?: Picture; closingLink?: Resource }
export interface Term { index: number; value: string }
interface Condition extends Term { additional?: Term[]; matchAny?: boolean }
export function terms(c: Condition): Term[] {
  return [{ index: c.index, value: c.value }, ...(c.additional ?? [])];
}
export function conditionOf(items: Term[], any = false): Condition | null {
  if (!items.length) return null;
  return items.length === 1 ? items[0] : { ...items[0], additional: items.slice(1), matchAny: any };
}
export interface Question {
  image?: Picture; link?: Resource; document?: Resource;
  title: string; kind: Kind; options: string[]; required: boolean; min: number; max: number;
  condition: Condition | null;
  pageStart?: boolean;
  jumps?: Term[];
}
export interface Form extends Ending { title: string; description: string; cover?: Picture; questions: Question[] }
export const periods = { once: "只提醒一次", daily: "每天", weekly: "每周" };
export interface Reminder { at: string; period: keyof typeof periods }
export interface Access { allowEdit?: boolean; notifyOwner?: boolean; reminder?: Reminder | null; published: boolean; allowed: string[]; once: boolean; deadline: string | null }
export interface Source { id: string; title: string; version: number; count: number }
export interface Bound {
  id: string; version: number; count: number; sheetId: string; sheetName: string; form: Form; access: Access;
  statistics: { answered: number; counts: number[] }[];
}
export interface Management { revision: number; current: Bound | null; sources: Source[] }
export interface Receipt { id: string; updatedAt: string }
type Open = { status: "open"; version: number; form: Form; deadline: string | null };
export type Link = { status: "closed" } | (({ status: "submitted" } & Ending | Open) & { mine?: Receipt[] });
export type Draft = Open & { revision: number; answers: string[][] };
export type Action = { type: "save"; version: number; form: Form; access: Access }
  | { type: "attach"; id: string; version: number; count: number };

const strings = (a: unknown): a is string[] => Array.isArray(a) && a.every(s => typeof s === "string");
const natural = (n: number) => Number.isSafeInteger(n) && n >= 0;
const validPicture = (pic?: Picture) => pic === undefined || (!!pic && typeof pic.src === "string"
  && pic.src.length <= 524311 && typeof pic.alt === "string" && [...pic.alt].length <= 200 && !pic.alt.includes("\0")
  && /^data:image\/jpeg;base64,\/9j\/[A-Za-z0-9+/]+={0,2}$/.test(pic.src));
export function validResource(link?: Resource, internal = false) {
  return link === undefined || (!!link && typeof link.label === "string" && !!link.label.trim() && !link.label.includes("\0")
    && [...link.label].length <= 120 && typeof link.href === "string"
    && (internal ? /^\?doc=[a-zA-Z0-9_-]{1,128}(?:&shared=1)?$/.test(link.href) : !!webLink(link.href)));
}
const validEnding = (v: Ending) => typeof v.closing === "string" && validPicture(v.closingImage) && validResource(v.closingLink);
export function mediaProblem(form: Form) {
  if (!validResource(form.closingLink)) return "请检查结束页的跳转地址和显示文字";
  const i = form.questions.findIndex(q => !validResource(q.link) || !validResource(q.document, true));
  if (i >= 0) return "请检查第 " + (i + 1) + " 题的链接和显示文字";
  const bytes = [form.cover, form.closingImage, ...form.questions.map(q => q.image)]
    .reduce((n, pic) => n + (pic ? Math.floor((pic.src.replace(/=+$/, "").length - 23) * .75) : 0), 0);
  return bytes > 1024 * 1024 ? "图片总量超过 1 MiB，请移除或缩小图片" : "";
}
const validForm = (form: Form) => !!form && typeof form.title === "string" && typeof form.description === "string"
  && validEnding(form) && validPicture(form.cover) && Array.isArray(form.questions) && form.questions.length > 0 && form.questions.length <= 60
  && form.questions.every((q, i) => q && typeof q.title === "string" && Object.hasOwn(kinds, q.kind)
    && (q.kind !== "rating" || JSON.stringify(q.options) === JSON.stringify(["1","2","3","4","5"]))
    && validPicture(q.image) && validResource(q.link) && validResource(q.document, true)
    && strings(q.options) && typeof q.required === "boolean" && natural(q.min) && natural(q.max)
    && (q.pageStart === undefined || (typeof q.pageStart === "boolean" && (!q.pageStart || i > 0)))
    && (q.jumps === undefined || (Array.isArray(q.jumps) && q.jumps.length <= q.options.length &&
      new Set(q.jumps.map(t => t?.value)).size === q.jumps.length &&
      q.jumps.every(t => t && natural(t.index) && t.index > i && form.questions[t.index]?.pageStart === true && q.options.includes(t.value))))
    && (q.condition === null || (q.condition &&
      (q.condition.matchAny === undefined || typeof q.condition.matchAny === "boolean") &&
      (q.condition.additional === undefined || (Array.isArray(q.condition.additional) && q.condition.additional.length < 16)) &&
      terms(q.condition).every(t => t && natural(t.index) && t.index < i &&
        form.questions[t.index].options.includes(t.value))))) && !mediaProblem(form);
const validDeadline = (value: string | null) => value === null || (typeof value === "string" && Number.isFinite(Date.parse(value)));
export function parseLink(data: Link) {
  if (data?.status === "closed") return data;
  if (data && (data.mine === undefined || (Array.isArray(data.mine) && data.mine.every(r => r && typeof r.id === "string"
    && /^[a-f0-9]{32}$/.test(r.id) && typeof r.updatedAt === "string" && validDeadline(r.updatedAt)))) &&
    ((data.status === "submitted" && validEnding(data))
    || (data.status === "open" && natural(data.version) && validForm(data.form) && validDeadline(data.deadline)))) return data;
  throw new Error("收集链接数据无效");
}
export function parseManagement(data: Management) {
  const c = data?.current;
  if (data && natural(data.revision) && Array.isArray(data.sources) && data.sources.every(s => s && natural(s.version)
    && natural(s.count) && typeof s.id === "string" && typeof s.title === "string")
    && (c === null || (c && natural(c.version) && natural(c.count) && typeof c.id === "string"
    && typeof c.sheetId === "string" && typeof c.sheetName === "string" && validForm(c.form)
    && c.access && strings(c.access.allowed) && typeof c.access.once === "boolean" && typeof c.access.published === "boolean"
    && [c.access.allowEdit,c.access.notifyOwner].every(v => v === undefined || typeof v === "boolean")
    && (c.access.reminder == null || (typeof c.access.reminder.at === "string" && validDeadline(c.access.reminder.at)
      && Object.hasOwn(periods,c.access.reminder.period)))
    && validDeadline(c.access.deadline) && Array.isArray(c.statistics) && c.statistics.length === c.form.questions.length
    && c.statistics.every((s, i) => s && natural(s.answered) && Array.isArray(s.counts) && s.counts.every(natural)
      && s.counts.length === c.form.questions[i].options.length)))) return data;
  throw new Error("收集结果数据无效");
}
export const manage = (id: string, change?: { revision: number; tx: string; action: Action }) =>
  request<Management>("/api/artifacts/" + encodeURIComponent(id) + "/collection", change ? {
    method: "PUT", body: JSON.stringify(change.action), headers: headers(change.revision, change.tx),
  } : { cache: "no-store" }).then(parseManagement);
const route = (key: string) => "/api/artifacts/collections/" + encodeURIComponent(key);
const headers = (v: number, tx: string) => ({ "content-type": "application/json", "If-Match": '"' + v + '"', "x-transaction-id": tx });
export const getForm = (key: string) => request<Link>(route(key), { cache: "no-store" }).then(parseLink);
export const sendForm = (key: string, version: number, tx: string, answers: string[][]) =>
  request<void>(route(key), { method: "POST", body: JSON.stringify({ answers }), headers: headers(version, tx) });

const responseRoute = (key: string, id: string) => route(key) + "/responses/" + encodeURIComponent(id);
export function parseDraft(data: Draft) {
  if (parseLink(data).status !== "open" || !natural(data.revision) || !data.revision ||
      !Array.isArray(data.answers) || data.answers.length !== data.form.questions.length || !data.answers.every(strings))
    throw new Error("答卷数据无效");
  return data;
}
export const getResponse = (key: string, id: string) => request<Draft>(responseRoute(key,id), { cache: "no-store" }).then(parseDraft);
export const revise = (key: string, id: string, draft: Draft, tx: string, answers: string[][]) =>
  request<void>(responseRoute(key,id), { method: "PATCH", body: JSON.stringify({ answers, revision: draft.revision }), headers: headers(draft.version, tx) });

export function blank(title = "", kind: Kind = "text", options = ["选项一", "选项二"]): Question {
  const choices = kind === "single" || kind === "multiple" || kind === "dropdown" || kind === "rating";
  if (kind === "rating") options = ["1","2","3","4","5"];
  return { title, kind, required: true, options: choices ? options : [], min: 1, max: kind === "multiple" ? options.length : 1, condition: null };
}
export const initial = (title: string, questions = [blank("姓名")]): Form => ({
  title, description: "", closing: "感谢填写，您的答卷已收到。", questions,
});
export const questionBank = () => [
  blank("姓名"), blank("联系电话", "phone"), blank("电子邮箱", "email"),
  blank("所在部门"), blank("参加日期", "date"), blank("到场时段", "dropdown", ["上午","下午","晚上"]),
  blank("满意度评分", "rating"), { ...blank("意见与建议", "longText"), required: false },
];
export const templates = () => [
  initial("活动报名", [blank("姓名"), blank("是否参加", "single", ["参加", "不参加"]),
    { ...blank("参加场次", "multiple", ["上午场", "下午场", "晚间场"]), max: 2, condition: { index: 1, value: "参加" } }]),
  initial("每日打卡", [blank("姓名"), blank("打卡日期", "date"), blank("今日进展", "longText")]),
  initial("意见反馈", [blank("满意度", "single", ["满意", "一般", "不满意"]), { ...blank("建议", "longText"), required: false }]),
];

/** Clear values transitively when an upstream answer hides a whole branch. */
export function visibleAnswers(form: Form, raw: string[][]) {
  const answers: string[][] = [], visible: boolean[] = [];
  let resumeAt = 0;
  form.questions.forEach((q, i) => {
    const c = q.condition;
    const matches = (term: Term) => !!answers[term.index]?.includes(term.value);
    visible.push(i >= resumeAt && (!c || (c.matchAny ? terms(c).some(matches) : terms(c).every(matches))));
    const value = raw[i] ?? [];
    answers.push(visible[i] ? value.map(s => s.trim()).filter(Boolean) : []);
    for (const option of q.options) {
      if (!answers[i].includes(option)) continue;
      const jump = q.jumps?.find(rule => rule.value === option);
      if (jump) { resumeAt = jump.index; break; }
    }
  });
  return { visible, answers };
}
function email(value: string) {
  const [local, domain, extra] = value.split("@");
  return value.length <= 254 && extra === undefined && !!domain?.includes(".")
    && /^[a-z0-9.!#$%&'*+/=?^_{}|~-]{1,64}$/i.test(local)
    && !local.startsWith(".") && !local.endsWith(".") && !local.includes("..")
    && domain.split(".").every(part => /^[a-z0-9-]{1,63}$/i.test(part) && !part.startsWith("-") && !part.endsWith("-"));
}
export function problem(form: Form, input: string[][], until = form.questions.length) {
  const { visible, answers } = visibleAnswers(form, input);
  for (let i = 0; i < until; i++) {
    const q = form.questions[i], n = answers[i].length;
    if (!visible[i]) continue;
    if (!n && q.required) return "请填写第 " + (i + 1) + " 题";
    const value = answers[i][0] ?? "";
    if (n && q.kind === "email" && !email(value)) return "请检查第 " + (i + 1) + " 题的邮箱地址";
    if (n && q.kind === "phone" && (value.length > 32 || !/^\+?[0-9 ()-]+$/.test(value)
      || !/^[0-9]{7,15}$/.test(value.replace(/\D/g,"")))) return "第 " + (i + 1) + " 题的电话需包含 7 至 15 位数字";
    if (n && q.options.length && answers[i].some(item => !q.options.includes(item))) return "请检查第 " + (i + 1) + " 题的选项";
    if (n && q.kind === "multiple" && (n < q.min || n > q.max)) return "第 " + (i + 1) + " 题需选择 " + q.min + " 至 " + q.max + " 项";
  }
  return "";
}
