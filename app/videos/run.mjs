// 影片的唯一入口: node run.mjs <影片資料夾> <check|lint|preview|render|snapshot> [其餘參數照傳給 hyperframes]
// 為什麼要暫存一份: HyperFrames 以 composition 所在資料夾為專案根, 不允許 ../ 跳出去取共用的 lib/。
// 所以每次把 lib/ 與該影片資料夾複製到 .stage/<影片>/ (不進 git) 再執行, 共用的 lib 在 repo 裡仍只有一份。
// 這裡也是遙測關閉、版本固定的唯一決定點; 只放行下面五個指令, 不含任何會上傳的指令 (share / publish)。
import { cpSync, existsSync, mkdirSync, rmSync } from "node:fs";
import { spawnSync } from "node:child_process";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const VERSION = "0.10.39";
const ALLOWED = new Set(["check", "lint", "preview", "render", "snapshot"]);
const root = dirname(fileURLToPath(import.meta.url));
const [video, cmd, ...rest] = process.argv.slice(2);

if (!video || !ALLOWED.has(cmd)) {
  console.error(`用法: node run.mjs <影片資料夾> <${[...ALLOWED].join("|")}> [參數]`);
  process.exit(2);
}
const src = join(root, video);
if (!existsSync(join(src, "index.html"))) { console.error(`找不到 ${src}/index.html`); process.exit(2); }
if (!existsSync(join(root, "lib", "gsap.min.js"))) { console.error("缺 lib/gsap.min.js: 先在 videos/ 執行 npm install"); process.exit(2); }
if (!existsSync(join(src, "shots"))) { console.error(`缺 ${video}/shots: 依 storyboards.md 的「製作方式」先產生截圖`); process.exit(2); }

const stage = join(root, ".stage", video);
try { rmSync(stage, { recursive: true, force: true, maxRetries: 5, retryDelay: 400 }); }
catch (e) { console.error(`警告: 無法清掉舊的暫存 ${stage} (${e.code}), 直接覆蓋; 若殘留的 chrome-headless-shell 還在, 先結束它`); }
mkdirSync(stage, { recursive: true });
cpSync(join(root, "lib"), join(stage, "lib"), { recursive: true });
cpSync(src, stage, { recursive: true });
cpSync(join(root, "hyperframes.json"), join(stage, "hyperframes.json"));

const args = [`hyperframes@${VERSION}`, cmd, "."];
if (cmd === "render" && !rest.includes("-o") && !rest.includes("--output")) {
  mkdirSync(join(root, "out"), { recursive: true });
  args.push("-o", resolve(root, "out", `${video}.mp4`));
}
args.push(...rest);
const r = spawnSync("npx", ["--yes", ...args], {
  cwd: stage, stdio: "inherit", shell: true,
  env: { ...process.env, HYPERFRAMES_NO_TELEMETRY: "1", DO_NOT_TRACK: "1" },
});
process.exit(r.status ?? 1);
