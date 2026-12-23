/* KYX記帳：自動驗算
   打開真的 index.html，照每個情境記帳，比對畫面上的數字跟手算的答案。有一個不對就算失敗。
   - 用全新的空白瀏覽器和假的試算表（只在記憶體裡），對外連線全部擋掉，碰不到任何人的資料。
   - 這個專案是公開的：情境裡只能放假數字。
   - 計算規則在 HANDOFF.md。規則是故意改的，這裡的答案就要一起改（答案要手算，不要照抄畫面）。
   在自己的電腦跑：npm install --no-save playwright && npx playwright install chromium && node tests/check.cjs */
const { chromium } = require("playwright");
const http = require("http"), fs = require("fs"), path = require("path");

const ROOT = path.resolve(process.argv[2] || path.join(__dirname, ".."));
const SHEET = "https://sheet.test/macros/s/TEST/exec";   // 假網址，由下面的 route 回應
let home, browser, failed = 0, checked = 0;

/* ---------- 假的試算表 ---------- */
const sheet = { entries: [], settings: {}, offline: false };
function sheetReply(route) {
  if (sheet.offline) return route.abort("internetdisconnected");
  const req = route.request();
  if (req.method() === "POST") {
    const m = JSON.parse(req.postData());
    if (m.action === "add") for (const e of m.entries) if (!sheet.entries.some(x => x.id === e.id)) sheet.entries.push(e);
    if (m.action === "delete") sheet.entries = sheet.entries.filter(e => e.id !== m.id);
    if (m.action === "saveSettings") Object.assign(sheet.settings, m.settings);
  }
  return route.fulfill({ json: { ok: true, v: 3, entries: sheet.entries, ...sheet.settings } });
}

/* ---------- 工具 ---------- */
let seq = 0;
const E = (date, type, amount, more) => ({ id: "t" + (++seq), date, type, amount, note: "", ts: 1700000000000 + seq, ...more });
const F = (name, amount, since, more) => ({ id: "f" + (++seq), name, amount, day: 1, since, ...more });

/* 打開網頁：day＝今天是哪一天；data＝一開始就有的紀錄和設定（沒寫固定支出就是沒有） */
async function open(day, data) {
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 900 }, timezoneId: "Asia/Taipei", serviceWorkers: "block" });
  await ctx.route(u => !u.href.startsWith(home), r => r.request().url().startsWith(SHEET) ? sheetReply(r) : r.abort());
  const p = await ctx.newPage();
  p.setDefaultTimeout(10000);
  p.on("pageerror", e => { failed++; console.log("  ❌ 網頁出錯：" + e.message); });
  await p.clock.setFixedTime(new Date(day + "T10:00:00+08:00"));
  await p.addInitScript(d => { if (!localStorage.getItem("kyx-data-v1")) localStorage.setItem("kyx-data-v1", JSON.stringify(d)); },
    { entries: [], fixed: [], until: "", pay: 0, ...data });
  await p.goto(home, { waitUntil: "domcontentloaded" });
  return p;
}
const add = async (p, type, amount) => { await p.fill("#amount", String(amount)); await p.click('.tbtn[data-type="' + type + '"]'); };
const text = sel => p => p.locator(sel).first().textContent();
const money = sel => async p => Number((await text(sel)(p)).replace("−", "-").replace(/[^\d.-]/g, ""));
const rows = p => p.locator("#list li[data-eid]").count();

/* 大數字會滾動：等它停在答案上，最多等 5 秒，還不對就是真的不對 */
async function check(p, name, read, want) {
  let got;
  for (const end = Date.now() + 5000; ;) {
    got = await read(p);
    if (got === want || Date.now() > end) break;
    await new Promise(r => setTimeout(r, 60));
  }
  checked++;
  if (got !== want) failed++;
  console.log("  " + (got === want ? "✅ " + name + "：" + got : "❌ " + name + "：畫面是 " + got + "，應該是 " + want));
}

/* ---------- 情境 ---------- */
const CASES = {
  "驗收 1：薪水、製作費、交通費、私人花費": async () => {
    const p = await open("2026-10-02");
    for (const [t, n] of [["salary", 10000], ["q_prod", 3000], ["prod", 1000], ["q_trans", 500], ["trans", 800], ["personal", 200]]) await add(p, t, n);
    await check(p, "我欠公司（製作費）3,000 − 1,000", money("#s_prod_owe .mid"), 2000);
    await check(p, "公司欠我（交通費）800 − 500", money("#s_trans_owed .mid"), 300);
    await check(p, "目前可花 10,000 − 200 − 300", money("#spendable"), 9500);
  },
  "驗收 2：每月 1 號的固定支出 8,000 自動扣": async () => {
    const p = await open("2026-10-02", { fixed: [F("範例", 8000, "2026-10")] });
    await check(p, "目前可花", money("#spendable"), -8000);
    await check(p, "明細有幾筆自動扣款", q => q.locator("#list li.virtual", { hasText: "範例" }).count(), 1);
  },
  "驗收 3、4：兩台裝置同步、離線補送": async () => {
    const link = async p => {
      await p.evaluate(() => { document.getElementById("settingsBox").open = true; });
      await p.fill("#sheetUrl", SHEET); await p.fill("#sheetToken", "test"); await p.click("#saveSheet");
      await check(p, "連上試算表", text("#sync"), "已連結 Google 試算表");
    };
    const phone = await open("2026-10-02"), mac = await open("2026-10-02");
    await link(phone); await link(mac);
    await add(phone, "personal", 111);
    await check(phone, "手機記一筆，試算表有幾筆", async () => sheet.entries.length, 1);
    await mac.reload();
    await check(mac, "電腦重新整理，看到幾筆", rows, 1);
    sheet.offline = true;
    await add(phone, "personal", 222);
    await check(phone, "離線時手機上有幾筆", rows, 2);
    await check(phone, "右上角寫", text("#sync"), "離線，恢復連線後會自動補送");   // 等它真的送失敗過，才恢復連線
    await check(phone, "離線時試算表還是幾筆", async () => sheet.entries.length, 1);
    await phone.waitForTimeout(5000);   // 通知看過 3 秒、再過 1.2 秒會另外同步一次：等它也過了，才確定是「恢復連線」觸發補送的
    sheet.offline = false;
    await phone.evaluate(() => window.dispatchEvent(new Event("online")));
    await check(phone, "恢復連線後，試算表有幾筆", async () => sheet.entries.length, 2);
  },
  "工作帳結清：還公司、公司還我": async () => {
    const p = await open("2026-10-02", { entries: [E("2026-10-01", "salary", 10000),
      E("2026-10-01", "q_prod", 3000), E("2026-10-01", "prod", 1000), E("2026-10-02", "ret_prod", 500),
      E("2026-10-01", "trans", 800), E("2026-10-02", "rb_trans", 300)] });
    await check(p, "我欠公司（製作費）3,000 − 1,000 − 已還 500", money("#s_prod_owe .mid"), 1500);
    await check(p, "公司欠我（交通費）800 − 已還我 300", money("#s_trans_owed .mid"), 500);
    await check(p, "目前可花 10,000 − 500", money("#spendable"), 9500);
  },
  "日期還沒到：薪水先不算、花費照算": async () => {
    const p = await open("2026-10-02", { entries: [E("2026-10-01", "salary", 10000), E("2026-10-10", "salary", 5000), E("2026-10-05", "personal", 300)] });
    await check(p, "目前可花 10,000 − 300", money("#spendable"), 9700);
  },
  "浮動的固定支出：沒記實際金額只預留，記了才扣": async () => {
    const fx = F("電費", 2000, "2026-10", { vary: true }), pay = E("2026-09-07", "salary", 50000);
    let p = await open("2026-10-02", { entries: [pay], fixed: [fx] });
    await check(p, "還沒記：目前可花不變", money("#spendable"), 50000);
    await check(p, "還沒記：剩餘資產先留 2,000", money("#assets"), 48000);
    p = await open("2026-10-02", { entries: [pay, E("2026-10-02", "fixpay", 1800, { fx: fx.id })], fixed: [fx] });
    await check(p, "記了實際 1,800：目前可花", money("#spendable"), 48200);
    await check(p, "記了實際 1,800：預留放回來", money("#assets"), 48200);
  },
  "固定支出改過金額：扣過的月份不變": async () => {
    const p = await open("2026-11-02", { entries: [E("2026-09-07", "salary", 50000)],
      fixed: [F("房租", 8000, "2026-10", { sid: "s", end: "2026-10" }), F("房租", 9000, "2026-11", { sid: "s" })] });
    await check(p, "目前可花 50,000 − 8,000 − 9,000", money("#spendable"), 33000);
  },
  "固定支出設 31 號：2 月在月底扣": async () => {
    const at = d => open(d, { fixed: [F("範例", 1000, "2027-02", { day: 31 })] });
    await check(await at("2027-02-27"), "2/27 還沒扣", money("#spendable"), 0);
    await check(await at("2027-02-28"), "2/28 扣掉", money("#spendable"), -1000);
  },
  "今天還可花：每日基準 500": async () => {
    const p = await open("2026-10-10", { daily: 500, entries: [E("2026-10-10", "salary", 50000)] });
    await add(p, "personal", 190);
    await check(p, "花 190：500 − 190", text("#miniToday"), "$310");
    await add(p, "personal", 410);
    await check(p, "再花 410：超支 100", text("#miniToday"), "−$100");
    await check(p, "標示", text("#todayTag"), "超支");
  },
  "錢不多：每天的額度照剩下的錢平均": async () => {
    const p = await open("2026-10-10", { daily: 500, entries: [E("2026-10-10", "salary", 3200)] });
    await check(p, "今日額度 3,200 ÷ 32 天（10/10～11/10）", text("#todayMaxV"), "$100");
    await check(p, "一天不到 250：標示", text("#todayTag"), "緊繃");
  },
  "錢可以撐到幾號：之後每月的固定支出也要扣": async () => {
    /* 80,000 − 11/1 的 23,000 ＝ 57,000；每天 875 花到 11/30（52 天）剩 11,500，付不起 12/1 的 23,000 */
    const p = await open("2026-10-10", { daily: 875, fixed: [F("固定", 18000, "2026-11"), F("卡費", 5000, "2026-11")] });
    await add(p, "salary", 80000);
    await check(p, "撐到", text("#miniUntil"), "11/30");
  },
};

(async () => {
  const srv = http.createServer((q, r) => {
    const u = q.url.split("?")[0], f = path.join(ROOT, u === "/" ? "index.html" : path.normalize(u));
    fs.readFile(f, (err, buf) => { r.writeHead(err ? 404 : 200, { "content-type": f.endsWith(".html") ? "text/html; charset=utf-8" : "application/octet-stream" }); r.end(buf); });
  });
  await new Promise(r => srv.listen(0, "127.0.0.1", r));
  home = "http://127.0.0.1:" + srv.address().port + "/";
  browser = await chromium.launch();
  for (const [name, run] of Object.entries(CASES)) {
    console.log(name);
    try { await run(); } catch (e) { failed++; console.log("  ❌ 跑到一半停住：" + e.message.split("\n")[0]); }
  }
  await browser.close(); srv.close();
  console.log(failed ? "\n❌ 有 " + failed + " 個不對，先不要合併。" : "\n✅ " + checked + " 個數字全部正確。");
  process.exit(failed ? 1 : 0);
})();
