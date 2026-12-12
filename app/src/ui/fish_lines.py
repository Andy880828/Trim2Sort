"""小魚的對白: 每句保留文稿編號 (例如「空白-1」), 以及依時刻與情境選句的純函式

Fish dialogue lines (keyed by manuscript id) and the pure selection functions.

不依賴 Qt: 時間與亂數都由參數傳入, 方便測試。句子用 N_() 標記, 取用時才 tr()。
編號是文稿編號的英文代號 (空白-1 → blank-1, 填半 half, 可開 ready, 開跑 start, 久等 wait,
取消中 cancelling, 已取消 cancelled, 完成 done, 部分 partial, 失敗 fail, 對照 ref, 更新 update, 工具 tools,
彩蛋 egg), 每行尾端的註解寫原本的文稿編號 (原因: 稽核要求含中文的字串都要經過 tr/N_, 編號不是介面文字)。「品質提醒」整節已取消, 不收。
步驟說明: NGS 是 {字母}-1 / {字母}-2 (A-I), Sanger 是 S{步驟}-1 (1-4, 只有一句)。
沒有被 pick_* 選到的句子 (空白-2 等) 是備用: 文稿預設只用規格 §6 表內那一句, 備用句留著供之後替換。
"""
# ruff: noqa: RUF001

from collections.abc import Collection
from dataclasses import dataclass
from enum import StrEnum
from typing import Protocol

from src.utils.i18n import N_, tr

# 句子編號 → 中文原文 (英文在 utils/translations/fish.py; {n}、{ok} 由程式代入)
LINES: dict[str, str] = {
    "blank-1": N_("先從步驟 1 開始，選資料庫。"),  # 空白-1
    "blank-2": N_("三個欄位填完，我就開工。"),  # 空白-2
    "blank-3": N_("樣本檔要成對，R1 和 R2 缺一不可。"),  # 空白-3
    "blank-4": N_("資料備好就開始，這條河我熟。"),  # 空白-4
    "blank-5": N_("我在這裡待命，不急。"),  # 空白-5
    "half-1": N_("再填幾格就好。"),  # 填半-1
    "half-2": N_("慢慢來，我不趕。"),  # 填半-2
    "half-3": N_("資料庫路徑不能有中文，貼之前看一眼。"),  # 填半-3
    "half-4": N_("輸出資料夾會清掉舊結果，選空的最穩。"),  # 填半-4
    "ready-1": N_("都齊了。按開始，我就下水。"),  # 可開-1
    "ready-2": N_("{n} 個樣本，我來跑。"),  # 可開-2
    "ready-3": N_("開始前，再看一眼輸出資料夾？"),  # 可開-3
    "ready-4": N_("Ctrl+Enter 也能開始。"),  # 可開-4
    "start-1": N_("出發。你先去忙，我盯著。"),  # 開跑-1
    "start-2": N_("先檢查工具和檔案，馬上開始。"),  # 開跑-2
    "start-3": N_("進度看下方色塊，不用一直盯。"),  # 開跑-3
    "start-4": N_("樣本多的話要一陣子，去裝杯水吧。"),  # 開跑-4
    "A-1": N_("先把兩端的 Primer 剪掉，只留魚的 DNA。"),
    "A-2": N_("找不到 Primer 的序列不是目標，直接丟掉。"),
    "B-1": N_("把成對的正向、反向序列接成一條完整的。"),
    "B-2": N_("兩端重疊的部分對得上，才算合併成功。"),
    "C-1": N_("定序越讀到尾端越容易出錯，我把品質差的尾巴剪掉。"),
    "C-2": N_("門檻預設是品質 20，可以在設定調整。"),
    "D-1": N_("太短的序列資訊不夠，認不出是哪種魚。"),
    "D-2": N_("留下夠長的，預設要 150 bp 以上。"),
    "E-1": N_("把完全一樣的序列併成一筆，記下出現幾次。"),
    "E-2": N_("這樣後面每條只要比對一次，快很多。"),
    "F-1": N_("去掉定序錯誤和嵌合體，留下真正存在的序列。"),
    "F-2": N_("嵌合體是 PCR 時接錯的假序列，留下的叫 ZOTU。"),
    "G-1": N_("算每條 ZOTU 在各樣本裡有幾條讀序。"),
    "G-2": N_("讀數可以當作這條序列多不多的參考。"),
    "H-1": N_("把每條 ZOTU 拿去資料庫比對，看最像哪種魚。"),
    "H-2": N_("第一次比對要先把資料庫讀進記憶體，會久一點，之後就快了。"),
    "I-1": N_("把結果整理成 Excel，每個樣本一份。"),
    "I-2": N_("另外附一份有中文名的版本。"),
    "S1-1": N_("把 ab1 檔裡的序列和品質值讀出來。"),
    "S2-1": N_("剪掉 Primer，再把兩端品質差的部分修掉。"),
    "S3-1": N_("每個樣本拿去資料庫比對，取最像的一筆。"),
    "S4-1": N_("整理成 Excel，檔名開頭是日期和樣本數。"),
    "wait-1": N_("這步比較久，我還在跑。"),  # 久等-1
    "wait-2": N_("沒卡住，只是資料多。"),  # 久等-2
    "wait-3": N_("進度條不動，不代表我停了。"),  # 久等-3
    "wait-4": N_("還在跑。好了我會讓工作列閃一下。"),  # 久等-4
    "cancelling-1": N_("收到。這一步做完我就停。"),  # 取消中-1
    "cancelling-2": N_("取消要等這一步跑完，再等一下。"),  # 取消中-2
    "cancelling-3": N_("快了，這步一完成就停。"),  # 取消中-3
    "cancelled-1": N_("已停止。輸出資料夾裡的檔案不完整，先別用。"),  # 已取消-1
    "cancelled-2": N_("停了。要重來的話，改好再按開始。"),  # 已取消-2
    "cancelled-3": N_("這些檔案是半成品，下次分析會被清掉。"),  # 已取消-3
    "cancelled-4": N_("沒跑完的部分不算數，重跑就好。"),  # 已取消-4
    "done-1": N_("{n} 個樣本都好了，辛苦了。"),  # 完成-1
    "done-2": N_("跑完了，先看「結果」分頁。"),  # 完成-2
    "done-3": N_("收工。下結論前先看一下 Identity。"),  # 完成-3
    "done-4": N_("這批我游完了，換你看魚。"),  # 完成-4
    "done-5": N_("好了！去看看這次撈到哪些魚。"),  # 完成-5
    "partial-1": N_("{ok} 個完成了，其他的原因在表格裡。"),  # 部分-1
    "partial-2": N_("多數都好了，有幾個樣本要看一下。"),  # 部分-2
    "partial-3": N_("沒結果不一定是壞事，先看原因欄。"),  # 部分-3
    "partial-4": N_("完成的可以先用，其餘看狀態欄。"),  # 部分-4
    "fail-1": N_("這次沒跑成。原因在畫面上，也在 log。"),  # 失敗-1
    "fail-2": N_("流程中斷了，先看錯誤訊息。"),  # 失敗-2
    "fail-3": N_("開 log 看原因，需要的話按「回報問題」。"),  # 失敗-3
    "fail-4": N_("每個樣本都失敗，先查資料庫和 Primer。"),  # 失敗-4
    "ref-1": N_("中文名對照表超過一年沒更新了。"),  # 對照-1
    "ref-2": N_("對照表有點舊，有些魚的名字可能對不上。"),  # 對照-2
    "ref-3": N_("換一份新的對照表，名字會準一些。"),  # 對照-3
    "update-1": N_("我不是最新版，按「詳細」看原因。"),  # 更新-1
    "update-2": N_("多半是沒網路，或程式檔被改過。"),  # 更新-2
    "tools-1": N_("有工具沒下載好，「詳細」會寫是哪一個。"),  # 工具-1
    "tools-2": N_("確認網路後，重新執行 .bat 就好。"),  # 工具-2
    "tools-3": N_("不影響操作，開始分析時我會再檢查一次。"),  # 工具-3
    "egg-1": N_("這批資料是高屏溪男子偶像團體撈上來的。"),  # 彩蛋-1
    "egg-2": N_("我是高屏溪男子偶像團體的粉絲。"),  # 彩蛋-2
    "egg-3": N_("下溪採樣還這麼帥，只有高屏溪男子偶像團體！"),  # 彩蛋-3
    "egg-4": N_("太陽大水又冷，高屏溪男子偶像團體照樣下溪。"),  # 彩蛋-4
    "egg-5": N_("資料這麼漂亮，因為高屏溪男子偶像團體夠帥。"),  # 彩蛋-5
    "egg-6": N_("高屏溪男子偶像團體出品，品質我擔保。"),  # 彩蛋-6
    "egg-7": N_("魚都想被高屏溪男子偶像團體採到。"),  # 彩蛋-7
    "egg-8": N_("跑完了。順帶一提，高屏溪男子偶像團體今天也很帥。"),  # 彩蛋-8
}


# --- 選句的計時與機率 (規格 §6) ---
START_LINE_SECONDS = 8  # 開跑句顯示多久, 之後換成步驟說明
STEP_SECOND_LINE_SECONDS = 20  # 同一步進行滿這麼久, 步驟說明換成第 2 句
WAIT_AFTER_SECONDS = 60  # 同一步這麼久沒有新進度, 換成「久等」
WAIT_ROTATE_SECONDS = 60  # 久等之後每隔這麼久換下一句 (四句循環)
CANCEL_STEP_SECONDS = 30  # 取消中每隔這麼久換下一句 (-1 → -2 → -3)
EASTER_EGG_RATE = 0.1  # 全部完成時改說彩蛋句的機率

# 欄位代號 (pick_form 的 missing 用)
FIELD_DATABASE = "database"
FIELD_SAMPLES = "samples"
FIELD_OUTPUTS = "outputs"
FORM_FIELDS = (FIELD_DATABASE, FIELD_SAMPLES, FIELD_OUTPUTS)

# 公告句 (橫幅說明、對照表過期) 的代號 → 句子編號
NOTICE_LINES = {
    "outdated": "update-2",
    "tools": "tools-3",
    "ref_stale": "ref-1",
}

_WAIT_IDS = ("wait-1", "wait-2", "wait-3", "wait-4")
_CANCELLING_IDS = ("cancelling-1", "cancelling-2", "cancelling-3")
_EGG_IDS = tuple(line_id for line_id in LINES if line_id.startswith("egg-"))
_NGS_STEPS = frozenset("ABCDEFGHI")
_SANGER_STEPS = frozenset("1234")


class Mood(StrEnum):
    """小魚神情 (paint.FishMood 就是它; 神情與句子放同一處, 決定點只有一個)"""

    IDLE = "idle"  # 待命: 空白、填到一半、可開始
    WORK = "work"  # 工作中
    WAIT = "wait"  # 同一步很久沒有新進度
    CANCELLING = "cancelling"  # 取消中、已取消
    DONE = "done"  # 全部完成
    PARTIAL = "partial"  # 有失敗或沒有結果
    FAIL = "fail"  # 流程錯誤、全部失敗


class Rng(Protocol):
    """選句用的亂數來源 (random.Random 即符合; 測試時注入固定值)"""

    def random(self) -> float: ...

    def randrange(self, stop: int, /) -> int: ...


@dataclass(frozen=True)
class Say:
    """小魚此刻要說的話: 神情、句子編號 (例如 "blank-1")、已翻譯並代入數字的文字"""

    mood: Mood
    line_id: str
    text: str


def line_text(line_id: str, **values: object) -> str:
    """依目前語言取得某句 (代入 {n}、{ok} 等數字)"""
    return tr(LINES[line_id], **values)


def _say(mood: Mood, line_id: str, **values: object) -> Say:
    return Say(mood, line_id, line_text(line_id, **values))


def pick_form(mode: str, missing: Collection[str]) -> Say:
    """還沒開始時: 依缺哪些欄位決定句子

    mode 是 "ngs" 或 "sanger"; missing 是還沒填好的欄位 (FIELD_*)。
    全缺 → blank-1; 都有 → ready-1; 其餘: NGS 缺資料庫 → half-3 (資料庫路徑不能有中文),
    缺輸出資料夾 → half-4, 只缺樣本 (或 Sanger 缺資料庫) → half-1。
    """
    unknown = set(missing) - set(FORM_FIELDS)
    if unknown:
        raise ValueError(f"unknown form fields: {sorted(unknown)}")
    if not missing:
        return _say(Mood.IDLE, "ready-1")
    if set(missing) == set(FORM_FIELDS):
        return _say(Mood.IDLE, "blank-1")
    if mode == "ngs" and FIELD_DATABASE in missing:
        return _say(Mood.IDLE, "half-3")
    if FIELD_OUTPUTS in missing:
        return _say(Mood.IDLE, "half-4")
    return _say(Mood.IDLE, "half-1")


def _step_line_id(mode: str, step: str) -> str:
    if mode == "ngs" and step in _NGS_STEPS:
        return step
    if mode == "sanger" and step in _SANGER_STEPS:
        return f"S{step}"
    raise ValueError(f"unknown step {step!r} for mode {mode!r}")


def pick_running(
    mode: str,
    step: str,
    run_elapsed: float,
    step_elapsed: float,
    idle_for: float,
    cancelling_for: float | None = None,
) -> Say:
    """分析中: 依步驟與經過時間決定句子 (時間都是秒, 由呼叫端量)

    mode: "ngs" (step 為 A-I) 或 "sanger" (step 為 1-4)。
    run_elapsed: 從按下開始起; step_elapsed: 這一步開始起; idle_for: 這一步最後一次有進度起。
    cancelling_for: 已要求取消而尚未結束的秒數 (沒有取消時為 None)。
    優先序: 取消中 > 久等 (idle_for >= 60, 每 60 秒換下一句循環) > 開跑 (前 8 秒) >
    步驟說明 (-1; 這一步滿 20 秒換 -2, 沒有 -2 的步驟維持 -1)。
    """
    step_id = _step_line_id(mode, step)
    if cancelling_for is not None:
        index = min(int(cancelling_for // CANCEL_STEP_SECONDS), len(_CANCELLING_IDS) - 1)
        return _say(Mood.CANCELLING, _CANCELLING_IDS[index])
    if idle_for >= WAIT_AFTER_SECONDS:
        rounds = int((idle_for - WAIT_AFTER_SECONDS) // WAIT_ROTATE_SECONDS)
        return _say(Mood.WAIT, _WAIT_IDS[rounds % len(_WAIT_IDS)])
    if run_elapsed < START_LINE_SECONDS:
        return _say(Mood.WORK, "start-1")
    second = f"{step_id}-2"
    use_second = step_elapsed >= STEP_SECOND_LINE_SECONDS and second in LINES
    return _say(Mood.WORK, second if use_second else f"{step_id}-1")


def pick_cancelled() -> Say:
    """已取消 (流程已停下)"""
    return _say(Mood.CANCELLING, "cancelled-1")


def pick_finished(total: int, ok: int, failed: int, rng: Rng) -> Say:
    """分析結束 (有結果可看)

    全部完成 → done-1 (以 EASTER_EGG_RATE 的機率改說彩蛋句); 全部失敗 → fail-4;
    其餘 (有失敗或沒有結果) → partial-1。total 是樣本總數, ok 是完成數, failed 是失敗數。
    """
    if total > 0 and failed == total:
        return _say(Mood.FAIL, "fail-4")
    if total > 0 and ok == total:
        if rng.random() < EASTER_EGG_RATE:
            return _say(Mood.DONE, _EGG_IDS[rng.randrange(len(_EGG_IDS))])
        return _say(Mood.DONE, "done-1", n=total)
    return _say(Mood.PARTIAL, "partial-1", ok=ok)


def pick_flow_error() -> Say:
    """流程錯誤 (不是單一樣本失敗)"""
    return _say(Mood.FAIL, "fail-2")


def notice_text(key: str) -> str:
    """橫幅旁的一句說明或對照表過期的提示 (key 見 NOTICE_LINES)"""
    return line_text(NOTICE_LINES[key])
