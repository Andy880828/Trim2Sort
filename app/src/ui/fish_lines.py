"""小魚的對白: 每句的編號、原文，以及依時刻與情境選句的純函式

Fish dialogue lines (keyed by id) and the pure selection functions.

不依賴 Qt: 時間與亂數都由參數傳入, 方便測試。句子用 N_() 標記, 取用時才 tr()。
編號的英文代號: 空白 blank、填半 half、可開 ready、開跑 start、久等 wait、取消中 cancelling、
已取消 cancelled、完成 done、部分 partial、失敗 fail、對照 ref、更新 update、工具 tools、彩蛋 egg。
步驟說明: NGS 是 {字母}-1 / {字母}-2 (A-I), Sanger 是 S{步驟}-1 (1-4, 只有一句)。

輪替規則: 進入一個時刻時, 從該時刻「條件成立」的候選句裡用注入的亂數挑一句; 之後在同一個狀態期間
維持不變 (呼叫端把目前顯示的那句當 held 傳回來, 它仍是候選就沿用)。被點擊時改傳 avoid, 換成另一句。
"""

from collections.abc import Collection, Sequence
from dataclasses import dataclass
from enum import StrEnum
import random
from typing import Protocol

from src.utils.i18n import N_, tr

# 句子編號 → 中文原文 (英文在 utils/translations/fish.py; {n}、{ok} 由程式代入)
LINES: dict[str, str] = {
    "blank-1": N_("先從第一個欄位開始，選資料庫。"),  # 空白-1
    "blank-2": N_("三個欄位填完，我就開工。"),  # 空白-2
    "blank-3": N_("樣本檔要成對，R1 和 R2 缺一不可。"),  # 空白-3
    "blank-4": N_("資料備好就開始，資料流我熟。"),  # 空白-4
    "blank-5": N_("我在這裡待命，不急。"),  # 空白-5
    "half-1": N_("再填幾格就好。"),  # 填半-1
    "half-2": N_("慢慢來，我不趕。"),  # 填半-2
    "half-3": N_("資料庫路徑不能有中文，貼之前看一眼。"),  # 填半-3
    "half-4": N_("輸出資料夾會清掉舊結果，選空的最穩。"),  # 填半-4
    "ready-1": N_("都齊了。按開始，讓資料開始流。"),  # 可開-1
    "ready-2": N_("{n} 個樣本，我來跑。"),  # 可開-2
    "ready-3": N_("開始前，再看一眼輸出資料夾？"),  # 可開-3
    "ready-4": N_("Ctrl+Enter 也能開始。"),  # 可開-4
    "start-1": N_("出發。你先去忙，我盯著。"),  # 開跑-1
    "start-2": N_("先檢查工具和檔案，馬上開始。"),  # 開跑-2
    "start-3": N_("進度看下方色塊，不用一直盯。"),  # 開跑-3
    "start-4": N_("樣本多的話要一陣子，去裝杯水吧。"),  # 開跑-4
    "A-1": N_("先把兩端的 Primer 剪掉，只留物種的 DNA。"),  # A 修剪 Primers-1
    "A-2": N_("找不到 Primer 的序列不是目標，直接丟掉。"),  # A-2
    "B-1": N_("把成對的正向、反向序列接成一條完整的。"),  # B 合併配對序列-1
    "B-2": N_("兩端重疊的部分對得上，才算合併成功。"),  # B-2
    "C-1": N_("定序越讀到尾端越容易出錯，我把品質差的尾巴剪掉。"),  # C 品質控制-1
    "C-2": N_("門檻預設是品質 20，可以在「參數」調整。"),  # C-2
    "D-1": N_("太短的序列資訊不夠，認不出是哪種物種。"),  # D 過濾長度-1
    "D-2": N_("留下夠長的，預設要 150 bp 以上。"),  # D-2
    "E-1": N_("把完全一樣的序列併成一筆，記下出現幾次。"),  # E 序列去重-1
    "E-2": N_("這樣後面的步驟處理的序列少很多。"),  # E-2
    "F-1": N_("去掉定序錯誤和嵌合體，留下真正存在的序列。"),  # F 建立 ZOTU-1
    "F-2": N_("嵌合體是 PCR 時接錯的假序列，留下的叫 ZOTU。"),  # F-2
    "G-1": N_("算每條 ZOTU 在各樣本裡有幾條 read。"),  # G 建立 OTU 表格-1
    "G-2": N_("讀數可以當作這條序列多不多的參考。"),  # G-2
    "H-1": N_("把每條 ZOTU 拿去資料庫比對，看最像哪種物種。"),  # H BLAST 比對-1
    "H-2": N_("第一次比對要先把資料庫讀進記憶體，會久一點，之後就快了。"),  # H-2
    "I-1": N_("把結果整理成 Excel，每個樣本一份。"),  # I 整理結果-1
    "I-2": N_("有對照表時，另外附一份有中文名的版本。"),  # I-2
    "S1-1": N_("把 ab1 檔裡的序列和品質值讀出來。"),  # Sanger 1 讀取 ab1 檔
    "S2-1": N_("剪掉 Primer，再把兩端品質差的部分修掉。"),  # Sanger 2 修剪 primer 與低品質端
    "S3-1": N_("每個樣本拿去資料庫比對，取最像的一筆。"),  # Sanger 3 BLAST 比對
    "S4-1": N_("整理成 Excel，檔名開頭是日期和樣本數。"),  # Sanger 4 整理結果
    "wait-1": N_("這步比較久，我還在跑。"),  # 久等-1
    "wait-2": N_("沒卡住，只是資料多。"),  # 久等-2
    "wait-3": N_("進度條不動，不代表我停了。"),  # 久等-3
    "wait-4": N_("還在跑。好了我會讓工作列閃一下。"),  # 久等-4
    "cancelling-1": N_("收到。這一步做完我就停。"),  # 取消中-1
    "cancelling-2": N_("取消要等這一步跑完，再等一下。"),  # 取消中-2
    "cancelling-3": N_("快了，這步一完成就停。"),  # 取消中-3
    "cancelled-1": N_("已取消。輸出資料夾裡的檔案不完整，先別用。"),  # 已取消-1
    "cancelled-2": N_("停了。要重來的話，改好再按開始。"),  # 已取消-2
    "cancelled-3": N_("這些檔案是半成品，下次分析會被清掉。"),  # 已取消-3
    "cancelled-4": N_("沒跑完的部分不算數，重跑就好。"),  # 已取消-4
    "done-1": N_("{n} 個樣本都好了，辛苦了。"),  # 完成-1
    "done-2": N_("跑完了，先看「結果」分頁。"),  # 完成-2
    "done-3": N_("收工。下結論前先看一下 Identity。"),  # 完成-3
    "done-4": N_("這批幫你跑完了，換你了。"),  # 完成-4
    "done-5": N_("好了。去看看這次撈到誰。"),  # 完成-5
    "partial-1": N_("{ok} 個完成了，其他的原因在表格裡。"),  # 部分-1
    "partial-2": N_("多數都好了，有幾個樣本要看一下。"),  # 部分-2
    "partial-3": N_("沒結果不一定是壞事，先看原因欄。"),  # 部分-3
    "partial-4": N_("完成的可以先用，其餘看狀態欄。"),  # 部分-4
    "fail-1": N_("這次沒跑成。原因在畫面上，也在 log。"),  # 失敗-1
    "fail-2": N_("流程中斷了，先看錯誤訊息。"),  # 失敗-2
    "fail-3": N_("開 log 看原因，需要的話按「回報問題」。"),  # 失敗-3
    "fail-4": N_("每個樣本都失敗，先查資料庫和 Primer。"),  # 失敗-4
    "ref-1": N_("中文名對照表超過一年沒更新了。"),  # 對照-1
    "ref-2": N_("對照表有點舊，有些物種的名字可能對不上。"),  # 對照-2
    "ref-3": N_("換一份新的對照表，名字會準一些。"),  # 對照-3
    "update-1": N_("我不是最新版，按「詳細」看原因。"),  # 更新-1
    "update-2": N_("多半是沒網路，或程式檔被改過。"),  # 更新-2
    "tools-1": N_("有工具沒下載好，「詳細」會寫是哪一個。"),  # 工具-1
    "tools-2": N_("確認網路後，重新執行啟動檔就好。"),  # 工具-2
    "tools-3": N_("不影響操作，開始分析時我會再檢查一次。"),  # 工具-3
    "egg-1": N_("這批資料是高屏溪男子偶像團體撈上來的。"),  # 彩蛋-1
    "egg-2": N_("我是高屏溪男子偶像團體的粉絲。"),  # 彩蛋-2
    "egg-3": N_("出海採樣還這麼帥，只有高屏溪男子偶像團體。"),  # 彩蛋-3
    "egg-4": N_("太陽大水又冷，高屏溪男子偶像團體照樣趴溪。"),  # 彩蛋-4
    "egg-5": N_("資料這麼漂亮，像高屏溪男子偶像團體一樣。"),  # 彩蛋-5
    "egg-6": N_("高屏溪男子偶像團體出品，品質我擔保。"),  # 彩蛋-6
    "egg-7": N_("魚都想被高屏溪男子偶像團體採到。"),  # 彩蛋-7
    "egg-8": N_("跑完了。順帶一提，高屏溪男子偶像團體今天也很酷。"),  # 彩蛋-8
    "form-error-1": N_("有欄位標紅了，先看標紅的地方。"),
    # 資料庫頁: db-* 是建庫、dbm-* 是併庫; db-1-1 ~ db-4-1 與 dbm-1-1 ~ dbm-2-1 是各步驟的說明
    "db-blank-1": N_("建庫要準備三樣：序列 FASTA、accession2taxid、taxdb。"),
    "db-blank-2": N_("每一格下面都寫了這是什麼、去哪裡拿。"),
    "db-half-1": N_("還缺幾格，填完我才能檢查。"),
    "db-ready-1": N_("檢查都過了。看過「將要做什麼」再開始。"),
    "db-ready-2": N_("對不上的序列會全部列出，不會略過。"),
    "db-unmapped-1": N_(
        "有 {n} 條序列對不到 taxid，請展開「有自己定序的序列（沒有 accession）」，在序列對照表補上。"
    ),
    "dbm-blank-1": N_("合併要兩個以上的資料庫，名稱不能和來源重複。"),
    "dbm-ready-1": N_("會先複製再產生別名檔，要複製多少寫在下面。"),
    "db-1-1": N_("在 accession2taxid 裡找每條序列的 taxid，檔案很大，要一陣子。"),
    "db-2-1": N_("標頭有多個 accession 的，我只留一個，並寫進報告。"),
    "db-3-1": N_("用 makeblastdb 建立資料庫。"),
    "db-4-1": N_("把資料庫和 taxdb 放進輸出資料夾。"),
    "dbm-1-1": N_("把來源資料庫複製到輸出資料夾，檔案大就要等一下。"),
    "dbm-2-1": N_("別名檔只是一份清單，把幾個資料庫串成一個。"),
    "db-done-1": N_("建好了，資料庫共 {n} 條序列。"),
    "dbm-done-1": N_("併好了。到分析頁選這個資料夾就看得到。"),
    "db-cancelled-1": N_("已取消，這次產生的檔案都清掉了。"),
}

# --- 還沒給使用者審過的句子 ---
# 使用者規定新對白要先審: 新增或改寫的句子先放這裡, 審過再移進 LINES 並從這裡拿掉。
# 2026-12-13 使用者審完全部句子 (含資料庫頁 17 句與 form-error-1), 所以目前是空的。
UNREVIEWED_LINES: dict[str, str] = {}
LINES.update(UNREVIEWED_LINES)
UNREVIEWED_IDS = frozenset(UNREVIEWED_LINES)

# --- 選句的計時與機率 ---
START_LINE_SECONDS = 8  # 開跑句顯示多久, 之後換成步驟說明
STEP_SECOND_LINE_SECONDS = 20  # 同一步進行滿這麼久, 步驟說明換成第 2 句
WAIT_AFTER_SECONDS = 60  # 同一步這麼久沒有新進度, 換成「久等」
WAIT_ROTATE_SECONDS = 60  # 久等之後每隔這麼久換下一句 (四句循環)
CANCEL_STEP_SECONDS = 30  # 取消中每隔這麼久換下一句 (-1 → -2 → -3)
EASTER_EGG_RATE = 0.3  # 全部完成時改說彩蛋句的機率 (原本 0.1; 使用者 2026-12-13 說太少看到)
MANY_SAMPLES = 8  # 樣本數達到這麼多才會說「樣本多的話要一陣子」(start-4)
FEW_PROBLEMS = 3  # 失敗與沒有結果合計不超過這麼多, 才算「少數」(partial-2)

# 欄位代號 (pick_form 的 missing 用)
FIELD_DATABASE = "database"
FIELD_SAMPLES = "samples"
FIELD_OUTPUTS = "outputs"
FORM_FIELDS = (FIELD_DATABASE, FIELD_SAMPLES, FIELD_OUTPUTS)

# 資料庫頁的操作代號 (pick_db_* 的 op)
DB_BUILD = "build"
DB_MERGE = "merge"

# 公告句 (橫幅說明、對照表過期) 的代號 → 候選句編號
NOTICE_LINES: dict[str, tuple[str, ...]] = {
    "outdated": ("update-1", "update-2"),
    "tools": ("tools-1", "tools-2", "tools-3"),
    "ref_stale": ("ref-1", "ref-2", "ref-3"),
}

_WAIT_IDS = ("wait-1", "wait-2", "wait-3", "wait-4")
_CANCELLING_IDS = ("cancelling-1", "cancelling-2", "cancelling-3")
_CANCELLED_IDS = ("cancelled-1", "cancelled-2", "cancelled-3", "cancelled-4")
_EGG_IDS = tuple(line_id for line_id in LINES if line_id.startswith("egg-"))
_NGS_STEPS = frozenset("ABCDEFGHI")
_SANGER_STEPS = frozenset("1234")

# 沒有指定亂數來源時用的: 整個程式共用一個
_DEFAULT_RNG = random.Random()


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


def choose_line(
    candidates: Sequence[str],
    rng: Rng | None = None,
    held: Say | None = None,
    avoid: str | None = None,
) -> str:
    """從候選句挑一句

    held 是目前正在顯示的句子: 它仍是候選 (表示還在同一個時刻) 就沿用, 不重抽。
    avoid 是要避開的句子 (被點擊換句時傳目前這句); 候選只剩它一句時維持原句。
    """
    pool = list(candidates)
    if not pool:
        raise ValueError("no candidate lines")
    if held is not None and held.line_id in pool and held.line_id != avoid:
        return held.line_id
    if avoid in pool and len(pool) > 1:
        pool.remove(avoid)  # type: ignore[arg-type]
    source = rng if rng is not None else _DEFAULT_RNG
    return pool[source.randrange(len(pool))]


def form_candidates(
    mode: str, missing: Collection[str], errors: Collection[str] = (), samples: int | None = None
) -> list[str]:
    """還沒開始時: 這個時刻條件成立的候選句編號

    全缺 → blank (blank-3 只在 NGS); 有欄位標紅 → form-error-1; 都有 → ready (ready-2 需要樣本數);
    其餘 → half (half-3 只在資料庫欄未填、half-4 只在輸出資料夾未填; 兩頁的資料庫欄都是路徑)。
    """
    unknown = (set(missing) | set(errors)) - set(FORM_FIELDS)
    if unknown:
        raise ValueError(f"unknown form fields: {sorted(unknown)}")
    if errors:
        return ["form-error-1"]
    if not missing:
        return ["ready-1", "ready-3", "ready-4", *(["ready-2"] if samples else [])]
    if set(missing) == set(FORM_FIELDS):
        return ["blank-1", "blank-2", *(["blank-3"] if mode == "ngs" else []), "blank-4", "blank-5"]
    ids = ["half-1", "half-2"]
    if FIELD_DATABASE in missing:
        ids.append("half-3")
    if FIELD_OUTPUTS in missing:
        ids.append("half-4")
    return ids


def pick_form(
    mode: str,
    missing: Collection[str],
    errors: Collection[str] = (),
    samples: int | None = None,
    rng: Rng | None = None,
    held: Say | None = None,
    avoid: str | None = None,
) -> Say:
    """還沒開始時: 依缺哪些欄位、哪些欄位有錯決定句子 (候選見 form_candidates)"""
    line_id = choose_line(form_candidates(mode, missing, errors, samples), rng, held, avoid)
    return _say(Mood.IDLE, line_id, n=samples)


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
    samples: int | None = None,
    rng: Rng | None = None,
    held: Say | None = None,
) -> Say:
    """分析中: 依步驟與經過時間決定句子 (時間都是秒, 由呼叫端量)

    mode: "ngs" (step 為 A-I) 或 "sanger" (step 為 1-4)。
    run_elapsed: 從按下開始起; step_elapsed: 這一步開始起; idle_for: 這一步最後一次有進度起。
    cancelling_for: 已要求取消而尚未結束的秒數 (沒有取消時為 None)。
    優先序: 取消中 > 久等 (idle_for >= 60, 每 60 秒換下一句循環) > 開跑 (前 8 秒, start-4 只在
    樣本數達 MANY_SAMPLES 時) > 步驟說明 (-1; 這一步滿 20 秒換 -2, 沒有 -2 的步驟維持 -1)。
    """
    step_id = _step_line_id(mode, step)
    if cancelling_for is not None:
        index = min(int(cancelling_for // CANCEL_STEP_SECONDS), len(_CANCELLING_IDS) - 1)
        return _say(Mood.CANCELLING, _CANCELLING_IDS[index])
    if idle_for >= WAIT_AFTER_SECONDS:
        rounds = int((idle_for - WAIT_AFTER_SECONDS) // WAIT_ROTATE_SECONDS)
        return _say(Mood.WAIT, _WAIT_IDS[rounds % len(_WAIT_IDS)])
    if run_elapsed < START_LINE_SECONDS:
        ids = ["start-1", "start-2", "start-3"]
        if samples is not None and samples >= MANY_SAMPLES:
            ids.append("start-4")
        return _say(Mood.WORK, choose_line(ids, rng, held))
    second = f"{step_id}-2"
    use_second = step_elapsed >= STEP_SECOND_LINE_SECONDS and second in LINES
    return _say(Mood.WORK, second if use_second else f"{step_id}-1")


def pick_cancelled(
    rng: Rng | None = None, held: Say | None = None, avoid: str | None = None
) -> Say:
    """已取消 (流程已停下)"""
    return _say(Mood.CANCELLING, choose_line(_CANCELLED_IDS, rng, held, avoid))


def pick_finished(
    total: int,
    ok: int,
    failed: int,
    rng: Rng | None = None,
    held: Say | None = None,
    avoid: str | None = None,
    allow_egg: bool = True,
) -> Say:
    """分析結束 (有結果可看)

    全部完成 → done (以 EASTER_EGG_RATE 的機率改說彩蛋句, 從 8 句裡隨機挑; allow_egg=False 時不抽彩蛋);
    全部失敗 → fail-1 / fail-4; 其餘 (有失敗或沒有結果) → partial (partial-2 只在問題樣本是少數時)。
    total 是樣本總數, ok 是完成數, failed 是失敗數。held 與 avoid 的用法見 choose_line。
    """
    source = rng if rng is not None else _DEFAULT_RNG
    if total > 0 and failed == total:
        return _say(Mood.FAIL, choose_line(["fail-1", "fail-4"], source, held, avoid))
    if total > 0 and ok == total:
        showing_egg = held is not None and held.line_id in _EGG_IDS
        if showing_egg and avoid is None:
            return held  # type: ignore[return-value]
        if allow_egg and held is None and source.random() < EASTER_EGG_RATE:
            return _say(Mood.DONE, _EGG_IDS[source.randrange(len(_EGG_IDS))])
        normal = ["done-1", "done-2", "done-3", "done-4", "done-5"]
        stable = held if held is not None and not showing_egg else None
        return _say(Mood.DONE, choose_line(normal, source, stable, avoid), n=total)
    problems = total - ok
    ids = ["partial-1", "partial-3", "partial-4"]
    if 0 < problems <= FEW_PROBLEMS:
        ids.append("partial-2")
    return _say(Mood.PARTIAL, choose_line(ids, source, held, avoid), ok=ok)


def pick_flow_error(
    rng: Rng | None = None, held: Say | None = None, avoid: str | None = None
) -> Say:
    """流程錯誤 (不是單一樣本失敗)"""
    return _say(Mood.FAIL, choose_line(["fail-1", "fail-2", "fail-3"], rng, held, avoid))


def db_form_candidates(
    op: str, missing: Collection[str], required: int, errors: bool = False, unmapped: int = 0
) -> list[str]:
    """資料庫頁還沒開始時的候選句編號

    有欄位標紅 → 對不到 taxid 的序列 (unmapped > 0) 用 db-unmapped-1, 其餘 form-error-1;
    必填欄位全缺 (len(missing) == required) → blank; 還缺幾格 → db-half-1 (建庫與併庫相同);
    都填了 → ready。
    """
    if op not in (DB_BUILD, DB_MERGE):
        raise ValueError(f"unknown database operation: {op!r}")
    if errors:
        return ["db-unmapped-1" if unmapped > 0 else "form-error-1"]
    if not missing:
        return ["db-ready-1", "db-ready-2"] if op == DB_BUILD else ["dbm-ready-1"]
    if len(missing) >= required:
        return ["db-blank-1", "db-blank-2"] if op == DB_BUILD else ["dbm-blank-1"]
    return ["db-half-1"]


def pick_db_form(
    op: str,
    missing: Collection[str],
    required: int,
    errors: bool = False,
    unmapped: int = 0,
    rng: Rng | None = None,
    held: Say | None = None,
    avoid: str | None = None,
) -> Say:
    """資料庫頁還沒開始時 (候選見 db_form_candidates)"""
    line_id = choose_line(
        db_form_candidates(op, missing, required, errors, unmapped), rng, held, avoid
    )
    return _say(Mood.IDLE, line_id, n=unmapped)


def pick_db_running(
    op: str,
    step: int,
    idle_for: float,
    cancelling_for: float | None = None,
) -> Say:
    """資料庫頁執行中: step 從 0 起算; 優先序同 pick_running (取消中 > 久等 > 步驟說明)"""
    if cancelling_for is not None:
        index = min(int(cancelling_for // CANCEL_STEP_SECONDS), len(_CANCELLING_IDS) - 1)
        return _say(Mood.CANCELLING, _CANCELLING_IDS[index])
    if idle_for >= WAIT_AFTER_SECONDS:
        rounds = int((idle_for - WAIT_AFTER_SECONDS) // WAIT_ROTATE_SECONDS)
        return _say(Mood.WAIT, _WAIT_IDS[rounds % len(_WAIT_IDS)])
    prefix = "db" if op == DB_BUILD else "dbm"
    return _say(Mood.WORK, f"{prefix}-{step + 1}-1")


def pick_db_done(op: str, sequences: int | None = None) -> Say:
    """資料庫頁完成: 建庫說序列數, 併庫提示到 NGS 頁選"""
    if op == DB_BUILD:
        return _say(Mood.DONE, "db-done-1", n=sequences)
    return _say(Mood.DONE, "dbm-done-1")


def pick_db_cancelled() -> Say:
    """資料庫頁已取消 (後端已清掉這次產生的檔案)"""
    return _say(Mood.CANCELLING, "db-cancelled-1")


def notice_text(key: str, rng: Rng | None = None) -> str:
    """橫幅旁的一句說明或對照表過期的提示 (key 見 NOTICE_LINES; 從候選裡挑一句)"""
    return line_text(choose_line(NOTICE_LINES[key], rng))
