// 密钥失效回落密码门回归测试：localStorage 旧密钥解不开当前内嵌密文时，
// 只清除 bijia.key 并渲染密码门；④ 知识库同步配置必须保留。
// 运行：node test-key-expiry-gate.mjs
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import { webcrypto } from "node:crypto";

const src = fs.readFileSync(new URL("./app.js", import.meta.url), "utf8");
const mainIdx = src.indexOf("// ---------------- 启动 ----------------");
const pureSrc = mainIdx > 0 ? src.slice(0, mainIdx) : src;

function createLocalStorage() {
  const data = new Map();
  return {
    getItem: k => (data.has(k) ? data.get(k) : null),
    setItem: (k, v) => data.set(k, String(v)),
    removeItem: k => data.delete(k),
  };
}

class FakeElement {
  constructor(tagName) {
    this.tagName = tagName.toUpperCase();
    this.style = {};
    this.children = [];
    this.listeners = {};
    this.value = "";
    this.removed = false;
    this.focused = false;
    this.parentNode = null;
    this.classList = { add() {}, remove() {}, toggle() {} };
  }
  set innerHTML(html) {
    this._innerHTML = html;
    if (html.includes('id="gateInput"')) {
      this._gateInput = new FakeElement("input");
      this._gateBtn = new FakeElement("button");
      this._gateErr = new FakeElement("div");
      this._gateErr.style.display = "none";
    }
  }
  get innerHTML() { return this._innerHTML || ""; }
  append(...nodes) {
    for (const node of nodes) {
      node.parentNode = this;
      this.children.push(node);
    }
  }
  remove() {
    this.removed = true;
    if (this.parentNode) {
      const i = this.parentNode.children.indexOf(this);
      if (i >= 0) this.parentNode.children.splice(i, 1);
    }
  }
  addEventListener(type, fn) {
    (this.listeners[type] ||= []).push(fn);
  }
  async click() {
    for (const fn of this.listeners.click || []) await fn({});
  }
  focus() { this.focused = true; }
  querySelector(selector) {
    if (selector === "#gateInput") return this._gateInput || null;
    if (selector === "#gateBtn") return this._gateBtn || null;
    if (selector === "#gateErr") return this._gateErr || null;
    return null;
  }
}

function createDocument() {
  return {
    body: new FakeElement("body"),
    createElement: tag => new FakeElement(tag),
    querySelector: () => null,
    querySelectorAll: () => [],
    addEventListener: () => {},
  };
}

const document = createDocument();
const localStorage = createLocalStorage();
let fetchImpl = async () => { throw new Error("fetch 未初始化"); };
const sandbox = {
  console,
  document,
  window: {},
  localStorage,
  crypto: webcrypto,
  navigator: {},
  location: {},
  fetch: (...args) => fetchImpl(...args),
  URL,
  Blob: class {},
  FileReader: class {},
  alert: () => {},
  setTimeout,
  setInterval: () => {},
  TextEncoder,
  TextDecoder,
  atob: s => Buffer.from(s, "base64").toString("binary"),
  btoa: s => Buffer.from(s, "binary").toString("base64"),
};
vm.createContext(sandbox);
vm.runInContext(pureSrc, sandbox, { filename: "app.js" });

const Crypto0 = vm.runInContext("Crypto0", sandbox);
const unlockFlow = vm.runInContext("unlockFlow", sandbox);
assert.equal(typeof unlockFlow, "function", "unlockFlow 应可从 app.js 提取");

const flush = async (turns = 12) => {
  for (let i = 0; i < turns; i++) await new Promise(resolve => setImmediate(resolve));
};

const oldPassword = "fake-old-password-for-test";
const newPassword = "fake-new-password-for-test";
const staleKey = await Crypto0.deriveKey(oldPassword);
const currentKey = await Crypto0.deriveKey(newPassword);
const payload = await Crypto0.encryptJson(currentKey, {
  ours: { skus: [], sourceDate: "2026-01-01", exportedAt: "2026-01-01", fileName: "fixture.xlsx" },
  competitors: {},
});
fetchImpl = async url => {
  assert.equal(url, "data-encrypted.json", "密钥验证只应读取内嵌加密基线");
  return { json: async () => JSON.parse(JSON.stringify(payload)) };
};

localStorage.setItem("bijia.key", await Crypto0.exportKey(staleKey));
localStorage.setItem("bijia.kbWebhook", "https://example.invalid/kb-hook");
localStorage.setItem("bijia.ghToken", "fake-gh-token-for-test");

let settled = false;
const unlockPromise = unlockFlow().then(key => { settled = true; return key; });
await flush();

assert(!localStorage.getItem("bijia.key"), "旧密钥解密内嵌基线失败后应移除 bijia.key");
assert.equal(localStorage.getItem("bijia.kbWebhook"), "https://example.invalid/kb-hook", "bijia.kbWebhook 必须保留");
assert.equal(localStorage.getItem("bijia.ghToken"), "fake-gh-token-for-test", "bijia.ghToken 必须保留");
assert.equal(document.body.children.length, 1, "旧密钥失效时应渲染密码门而不是白屏");
assert.equal(settled, false, "旧密钥不应直接解锁通过");

const gate = document.body.children[0];
const input = gate.querySelector("#gateInput");
const button = gate.querySelector("#gateBtn");
const err = gate.querySelector("#gateErr");
assert.ok(input && button && err, "密码门应包含输入框、按钮与错误提示");
assert.equal(input.focused, true, "密码门输入框应自动聚焦");

input.value = oldPassword;
await button.click();
await flush();
assert.equal(gate.removed, false, "输入错误密码后应留在密码门");
assert.equal(err.style.display, "", "输入错误密码后应显示错误提示");
assert.equal(settled, false, "错误密码不应解锁");
assert.equal(localStorage.getItem("bijia.key"), null, "错误密码不应写回 bijia.key");

input.value = newPassword;
await button.click();
const unlockedKey = await unlockPromise;
assert.equal(settled, true, "正确密码应完成解锁");
assert.equal(gate.removed, true, "正确密码后密码门应移除");
assert.ok(localStorage.getItem("bijia.key"), "正确密码后应缓存新派生密钥");
assert.notEqual(localStorage.getItem("bijia.key"), await Crypto0.exportKey(staleKey), "缓存的不应再是旧密钥");
await Crypto0.decryptJson(unlockedKey, payload);

console.log("✓ 密钥失效回落密码门测试通过：不白屏、仅清除 bijia.key、同步配置保留、错误密码有提示");
