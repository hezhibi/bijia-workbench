// webhook CORS 回归测试：验证触发请求保持 simple request，不触发浏览器 preflight。
// 运行：node test-webhook-cors.mjs
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";

const src = fs.readFileSync(new URL("./app.js", import.meta.url), "utf8");
const mainIdx = src.indexOf("// ---------------- 启动 ----------------");
const pureSrc = mainIdx > 0 ? src.slice(0, mainIdx) : src;

const calls = [];
const sandbox = {
  console,
  document: { querySelector: () => null, querySelectorAll: () => [], addEventListener: () => {}, createElement: () => ({ style: {}, classList: { add() {} } }) },
  window: {}, localStorage: { getItem: () => null, setItem: () => {} },
  crypto: { subtle: {} }, navigator: {}, location: {},
  fetch: (url, options) => {
    calls.push({ url, options });
    return { catch() {} };
  },
  URL, Blob: class {}, FileReader: class {}, alert: () => {}, setTimeout, setInterval: () => {},
  TextEncoder, btoa: s => Buffer.from(s, "binary").toString("base64"),
};
vm.createContext(sandbox);
vm.runInContext(pureSrc, sandbox, { filename: "app.js" });

const triggerKbWebhook = vm.runInContext("triggerKbWebhook", sandbox);
assert.equal(typeof triggerKbWebhook, "function", "triggerKbWebhook 应可从 app.js 提取");

triggerKbWebhook("https://hook.example.test/trigger", { signal: "bijia-upload" });
assert.equal(calls.length, 1, "webhook 应只发起一次 fetch");
const { options } = calls[0];
assert.equal(options.method, "POST", "webhook 仍应是 POST");
assert.equal(options.mode, "no-cors", "webhook 应显式使用 no-cors fire-and-forget");

const headers = options.headers || {};
assert.deepEqual(Object.keys(headers), ["Content-Type"], "webhook 不应携带非 safelisted 自定义头");
const contentType = headers["Content-Type"].toLowerCase();
const essence = contentType.split(";")[0].trim();
assert.equal(essence, "text/plain", "Content-Type 必须是 CORS safelisted 的 text/plain");
assert.notEqual(essence, "application/json", "application/json 会触发 preflight");
assert.equal(typeof options.body, "string", "body 应保持 JSON.stringify 后的字符串");

// 简单请求判定：POST + 仅有 safelisted Content-Type:text/plain，不会触发 OPTIONS preflight。
const simpleMethods = new Set(["GET", "HEAD", "POST"]);
const simpleContentTypes = new Set(["application/x-www-form-urlencoded", "multipart/form-data", "text/plain"]);
const isSimpleRequest = simpleMethods.has(options.method)
  && Object.entries(headers).every(([name, value]) => name.toLowerCase() === "content-type" && simpleContentTypes.has(String(value).toLowerCase().split(";")[0].trim()));
assert.equal(isSimpleRequest, true, "webhook 请求必须是 simple request（不产生 preflight）");

const syncStart = src.indexOf("async function syncAfterUpload");
const syncEnd = src.indexOf("function uploadZone");
assert.notEqual(syncStart, -1, "应能定位 syncAfterUpload");
assert.ok(syncEnd > syncStart, "应能截取 syncAfterUpload 函数体");
const syncBody = src.slice(syncStart, syncEnd);
assert.equal(/fetch\(\s*getKbWebhook\(/.test(syncBody), false, "syncAfterUpload 不应再直接 fetch webhook");
assert.equal(/["']Content-Type["']\s*:\s*["']application\/json/.test(syncBody), false, "syncAfterUpload 不应再用 application/json 触发 webhook");
assert.equal(syncBody.includes("triggerKbWebhook("), true, "syncAfterUpload 应走统一 webhook 触发 helper");
assert.equal(syncBody.includes("已同步到知识库"), false, "toast 不应再承诺已经完成知识库同步");

const helperStart = src.indexOf("function triggerKbWebhook");
const helperEnd = src.indexOf("async function kbSync");
assert.notEqual(helperStart, -1, "应能定位 triggerKbWebhook");
assert.ok(helperEnd > helperStart, "应能截取 triggerKbWebhook 函数体");
const helperBody = src.slice(helperStart, helperEnd);
assert.equal(helperBody.includes("await fetch"), false, "fire-and-forget 不应等待响应");
assert.equal(/\.(ok|status|json|text)\b/.test(helperBody), false, "no-cors 下不应读取 opaque response");

console.log("✓ webhook CORS 回归测试通过：请求为 simple request，不产生 preflight");
