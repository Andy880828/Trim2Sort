// 替影片配上背景音樂: 用程式合成 (沒有授權問題, 每次產生的結果相同), 再用 ffmpeg 混進 out/<影片>.mp4 (畫面不重新算圖)
//
// 用法 (在 app/videos/ 底下, 先 render 出 out/<影片>.mp4):
//   node music.mjs 01-ngs-flow                合成內建的配樂並混入
//   node music.mjs 01-ngs-flow 我的音樂.mp3    改用自己的音樂檔 (太短會循環, 太長會截掉; 同樣淡入淡出並調到相同音量)
//
// 內建配樂: 84 BPM, 四個和弦循環 (每個和弦兩小節), 三層: 和弦墊底 (pad)、八分音符的分解和弦 (加延遲)、低音; 第二輪起加很輕的沙鈴。
// 三支影片用同一個動機、不同的調與分解和弦順序 (VARIANTS), 聽起來是同一系列但不完全一樣。
// 音量: 先量整體響度 (EBU R128), 再用固定增益調到 TARGET_LUFS; 不用動態的 loudnorm, 避免音量忽大忽小。

import { execFileSync, spawnSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const SR = 44100;
const BPM = 84;
const BEAT = 60 / BPM;
const BAR = 4 * BEAT;
const TARGET_LUFS = -22; // 沒有旁白, 但要能當背景播放而不搶畫面
const FADE_IN = 1.5;
const FADE_OUT = 3.5;

// 和弦 (MIDI 音高, 由低到高五個音): Cmaj7、Am7、Fmaj7、G6
const CHORDS = [
  [48, 55, 59, 64, 67],
  [45, 52, 55, 60, 64],
  [41, 48, 52, 57, 60],
  [43, 50, 52, 59, 62],
];
// 每支影片: 移調 (半音) 與分解和弦的順序 (和弦音的索引, 八個八分音符一輪; -1 是休止)
const VARIANTS = {
  "01-ngs-flow": { shift: 0, pattern: [0, 2, 1, 3, 2, 4, 3, 1] },
  "02-results": { shift: 2, pattern: [0, 3, 2, 4, -1, 3, 1, 2] },
  "03-database": { shift: -3, pattern: [1, 2, 4, 3, 2, -1, 3, 0] },
};
const DEFAULT_VARIANT = VARIANTS["01-ngs-flow"];

const hz = (midi) => 440 * 2 ** ((midi - 69) / 12);
const TAU = 2 * Math.PI;

function synth(duration, variant) {
  const n = Math.ceil(duration * SR);
  const left = new Float32Array(n);
  const right = new Float32Array(n);
  const arpL = new Float32Array(n); // 分解和弦另外一軌, 之後加延遲
  const arpR = new Float32Array(n);
  const chordAt = (bar) => CHORDS[Math.floor(bar / 2) % CHORDS.length].map((m) => m + variant.shift);
  const lastNoteAt = duration - 6; // 結尾只留 pad, 讓淡出乾淨

  // 1. pad: 每個和弦兩小節, 慢起慢收, 前後和弦的收與起重疊
  const attack = 1.1;
  const release = 1.8;
  for (let bar = 0; bar * BAR < duration; bar += 2) {
    const t0 = bar * BAR;
    const t1 = t0 + 2 * BAR;
    const start = Math.max(0, Math.floor(t0 * SR));
    const end = Math.min(n, Math.ceil((t1 + release) * SR));
    chordAt(bar).forEach((midi, index) => {
      for (const [cents, panL, panR] of [[-5, 0.62, 0.38], [5, 0.38, 0.62]]) {
        const w = (TAU * hz(midi) * 2 ** (cents / 1200)) / SR;
        for (let i = start; i < end; i++) {
          const t = i / SR;
          let env = Math.min(1, (t - t0) / attack);
          if (t > t1) env *= Math.max(0, 1 - (t - t1) / release);
          const lfo = 1 + 0.12 * Math.sin(TAU * 0.17 * t + index);
          const p = w * i;
          const s = (Math.sin(p) + 0.3 * Math.sin(2 * p) + 0.1 * Math.sin(3 * p)) * env * lfo * 0.03;
          left[i] += s * panL;
          right[i] += s * panR;
        }
      }
    });
  }

  // 2. 分解和弦: 第 3 小節進來, 八分音符, 高八度的撥弦音色
  const eighth = BEAT / 2;
  const velocity = [1, 0.55, 0.7, 0.5, 0.85, 0.55, 0.7, 0.5];
  for (let k = 0; ; k++) {
    const t0 = 2 * BAR + k * eighth;
    if (t0 > lastNoteAt) break;
    const step = variant.pattern[k % 8];
    if (step < 0) continue;
    const midi = chordAt(Math.floor(t0 / BAR))[step] + 12;
    const w = (TAU * hz(midi)) / SR;
    const pan = k % 2 === 0 ? 0.32 : 0.68;
    const start = Math.floor(t0 * SR);
    const end = Math.min(n, start + Math.floor(1.4 * SR));
    for (let i = start; i < end; i++) {
      const dt = (i - start) / SR;
      const env = Math.exp(-dt / 0.24) * (1 - Math.exp(-dt / 0.004));
      const p = w * (i - start);
      const s = (Math.sin(p) + 0.25 * Math.sin(2 * p) + 0.08 * Math.sin(3 * p)) * env * 0.085 * velocity[k % 8];
      arpL[i] += s * (1 - pan);
      arpR[i] += s * pan;
    }
  }
  // 延遲: 附點四分音符, 左右交叉回授
  const delay = Math.round(3 * eighth * SR);
  for (let i = delay; i < n; i++) {
    arpL[i] += 0.34 * arpR[i - delay];
    arpR[i] += 0.34 * arpL[i - delay];
  }
  for (let i = 0; i < n; i++) {
    left[i] += arpL[i];
    right[i] += arpR[i];
  }

  // 3. 低音: 第 5 小節進來, 每小節第一拍與第三拍後半拍
  for (let bar = 4; bar * BAR < lastNoteAt; bar++) {
    const root = chordAt(bar)[0] - 12;
    const w = (TAU * hz(root)) / SR;
    for (const [offset, length, gain] of [[0, 2.2 * BEAT, 1], [2.5 * BEAT, 1.3 * BEAT, 0.7]]) {
      const start = Math.floor((bar * BAR + offset) * SR);
      const end = Math.min(n, start + Math.floor(length * SR));
      for (let i = start; i < end; i++) {
        const dt = (i - start) / SR;
        const tail = (end - i) / SR;
        const env = Math.min(1, dt / 0.03) * (0.55 + 0.45 * Math.exp(-dt / 0.6)) * Math.min(1, tail / 0.12);
        const p = w * (i - start);
        const s = (Math.sin(p) + 0.4 * Math.sin(2 * p)) * env * 0.085 * gain;
        left[i] += s;
        right[i] += s;
      }
    }
  }

  // 4. 沙鈴: 第二輪 (第 9 小節) 起, 每個後半拍一下很輕的高頻雜訊; 亂數用固定種子, 每次結果相同
  let seed = 20261213;
  const noise = () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 31 - 1;
  };
  for (let k = 0; ; k++) {
    const t0 = 8 * BAR + k * BEAT + eighth;
    if (t0 > lastNoteAt) break;
    const start = Math.floor(t0 * SR);
    const end = Math.min(n, start + Math.floor(0.12 * SR));
    let previous = 0;
    for (let i = start; i < end; i++) {
      const dt = (i - start) / SR;
      const x = noise();
      const s = (x - previous) * Math.exp(-dt / 0.03) * 0.012; // 相鄰相減 = 簡單的高通
      previous = x;
      left[i] += s * 0.45;
      right[i] += s * 0.55;
    }
  }

  // 軟性限幅, 避免疊加後超過 1
  for (let i = 0; i < n; i++) {
    left[i] = Math.tanh(left[i] * 1.4) / 1.4;
    right[i] = Math.tanh(right[i] * 1.4) / 1.4;
  }
  return { left, right };
}

function writeWav(file, { left, right }) {
  const n = left.length;
  const buffer = Buffer.alloc(44 + n * 4);
  buffer.write("RIFF", 0);
  buffer.writeUInt32LE(36 + n * 4, 4);
  buffer.write("WAVEfmt ", 8);
  buffer.writeUInt32LE(16, 16);
  buffer.writeUInt16LE(1, 20); // PCM
  buffer.writeUInt16LE(2, 22); // 立體聲
  buffer.writeUInt32LE(SR, 24);
  buffer.writeUInt32LE(SR * 4, 28);
  buffer.writeUInt16LE(4, 32);
  buffer.writeUInt16LE(16, 34);
  buffer.write("data", 36);
  buffer.writeUInt32LE(n * 4, 40);
  for (let i = 0; i < n; i++) {
    buffer.writeInt16LE(Math.round(Math.max(-1, Math.min(1, left[i])) * 32767), 44 + i * 4);
    buffer.writeInt16LE(Math.round(Math.max(-1, Math.min(1, right[i])) * 32767), 46 + i * 4);
  }
  fs.writeFileSync(file, buffer);
}

function probeDuration(file) {
  const out = execFileSync("ffprobe", ["-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", file]);
  const value = Number(String(out).trim());
  if (!(value > 0)) throw new Error(`讀不到影片長度: ${file}`);
  return value;
}

/** 量整體響度 (LUFS): ffmpeg 的 ebur128 把摘要印在 stderr */
function measureLufs(inputArgs, filters) {
  const result = spawnSync("ffmpeg", ["-hide_banner", "-nostats", ...inputArgs, "-af", `${filters},ebur128`, "-f", "null", "-"], {
    encoding: "utf8",
  });
  const matches = [...String(result.stderr).matchAll(/I:\s*(-?[\d.]+) LUFS/g)];
  if (result.status !== 0 || matches.length === 0) throw new Error(`量不到響度:\n${result.stderr}`);
  return Number(matches.at(-1)[1]);
}

const [video, userFile] = process.argv.slice(2);
if (!video) {
  console.error("用法: node music.mjs <影片資料夾> [自己的音樂檔]");
  process.exit(2);
}
const mp4 = path.join(ROOT, "out", `${video}.mp4`);
if (!fs.existsSync(mp4)) {
  console.error(`找不到 ${mp4}; 先執行 node run.mjs ${video} render`);
  process.exit(1);
}
const duration = probeDuration(mp4);
const stage = path.join(ROOT, ".stage");
fs.mkdirSync(stage, { recursive: true });

let inputArgs;
let source;
if (userFile) {
  if (!fs.existsSync(userFile)) {
    console.error(`找不到音樂檔: ${userFile}`);
    process.exit(1);
  }
  inputArgs = ["-stream_loop", "-1", "-t", String(duration), "-i", path.resolve(userFile)];
  source = path.basename(userFile);
} else {
  const wav = path.join(stage, `${video}.music.wav`);
  writeWav(wav, synth(duration, VARIANTS[video] ?? DEFAULT_VARIANT));
  inputArgs = ["-i", wav];
  source = "內建配樂";
}
// 內建配樂加一點殘響與高頻收邊; 自己的音樂檔不加工, 只做淡入淡出
const shape = userFile ? "anull" : "aecho=0.8:0.55:90|170:0.2|0.13,lowpass=f=10000";
const fades = `afade=t=in:st=0:d=${FADE_IN},afade=t=out:st=${(duration - FADE_OUT).toFixed(3)}:d=${FADE_OUT}`;
const measured = measureLufs(inputArgs, `${shape},${fades}`);
const gain = TARGET_LUFS - measured;
const mixed = path.join(stage, `${video}.with-music.mp4`);
// -map 0:v -map 1:a: 只取原片的畫面, 所以重複執行不會疊兩層音樂; 畫面直接複製, 不重新編碼
execFileSync(
  "ffmpeg",
  [
    "-hide_banner", "-loglevel", "error", "-y", "-i", mp4, ...inputArgs,
    "-map", "0:v", "-map", "1:a", "-c:v", "copy",
    "-af", `${shape},${fades},volume=${gain.toFixed(2)}dB,alimiter=limit=0.89`,
    "-c:a", "aac", "-b:a", "192k", "-t", String(duration), "-movflags", "+faststart", mixed,
  ],
  { stdio: "inherit" },
);
fs.copyFileSync(mixed, mp4);
fs.rmSync(mixed);
console.log(`${video}: ${source}, ${duration.toFixed(1)} 秒, 原始響度 ${measured.toFixed(1)} LUFS, 增益 ${gain.toFixed(1)} dB → 目標 ${TARGET_LUFS} LUFS`);
