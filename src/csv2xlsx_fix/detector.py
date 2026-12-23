"""Format detection by magic bytes, encoding detection by CJK character frequency, and delimiter detection."""

from __future__ import annotations

import csv
import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass

from .exceptions import EncodingDetectionError, UnsupportedFormatError

# Magic signatures
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGICS = (b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")

KNOWN_UNSUPPORTED_MAGICS: list[tuple[bytes, str]] = [
    (b"%PDF-", "PDF"),
    (b"\x89PNG\r\n\x1a\n", "PNG image"),
    (b"\xff\xd8\xff", "JPEG image"),
    (b"GIF87a", "GIF image"),
    (b"GIF89a", "GIF image"),
    (b"\x7fELF", "ELF binary"),
    (b"Rar!\x1a\x07", "RAR archive"),
    (b"\x1f\x8b\x08", "GZIP archive"),
]

# High-frequency Simplified Chinese & shared Chinese characters (general + spreadsheet terms)
COMMON_SIMP_CHARS: frozenset[str] = frozenset(
    "的一是不了人我在有他这为之大来以个中上们到说国和地也子时道出而要于就下得可你年生自会那后能对着事其里所去行过家十用发天如然作方成者多日都三小军二无同么经法当起与好看学进种将还分此心前面又定见只主没公从"
    "动面把问实已长明高体很现机开老点重意民外但因由头相全关力情化新部本回正水正手理女内最此表给位走打名义使特话老世向便被真比才少望直系度美先气总品报导程格建基结区运市农工科教文卫政企"
    "编号名称日期金额数量单价总计合计备注部门姓名电话地址客户订单商品产品类型状态时间年月元公司账号银行卡号身份证邮编省市区县学校班级成绩分数工资奖金税率折扣库存入库出库审核经办人汇总明细报表项目预算成本利润销售采购合同发票物流快递运单收件发件渠道来源比例占比同比环比增长率平均最大最小统计序号编码代码规格型号单位批次有效期负责人联系方式邮箱性别年龄职位职级入职离职考勤请假加班绩效城市省份国家地区货币汇率付款收款余额应付应收完成待处理取消异常正常有效无效男女"
    "张王李赵刘陈杨黄周吴徐孙胡朱高林何郭马罗梁宋郑谢韩唐冯于董萧程曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田任姜范方石姚谭廖邹熊金陆郝孔白崔康毛邱秦江史顾侯邵孟龙万段雷钱汤尹黎易常武乔贺赖龚文"
    "北京上海天津重庆河北山西辽宁吉林黑龙江江苏浙江安徽福建江西山东河南湖北湖南广东海南四川贵州云南陕西甘肃青海台湾内蒙古广西西藏宁夏新疆香港澳门"
    "一二三四五六七八九十百千万亿零两每各该本此其某待已未含税净额毛利营收费用支出收入贷方借方凭证科目资产负债权益现金流量"
)

# High-frequency Traditional Chinese specific & shared characters
COMMON_TRAD_CHARS: frozenset[str] = frozenset(
    "這為國個們說時來會對裡過發經當與進種還點見沒從機開關問間實業長東車書電門馬風飛魚鳥龍齊學體萬專絲兩嚴喪豐臨麗舉義烏樂喬習鄉買亂爭於虧雲亞產畝親億僅倉儀價眾優夥傘偉傳傷倫偽伯估伴伸似佈何餘佛作佔併例侍供依俠偵側僑儂儘償儲兒兌黨蘭興茲養兼獸內冊再寫軍農冠沖決況冷准涼凌減湊凜幾鳳憑凱擊函鑿劃劉則剛創刪別利刮到制刷券刺刻劑剪副割剿劇功加務動助努劫勁勞勢勤勸區醫華協單賣衛卻廠廳歷厲壓厭廁廂廈廚去參雙變敘疊台葉號司嘆籲吃各合吊同名後吐向嚇嗎君吝吞吟否吧含聽啟吳吵吸吹吻吼呀呆呈告員嗚呢周味呵呼命咬咱咳咸咽哀品哄哇哈哉哥哦哨哭哲哺哼唆唇唉唐喚售唯唱商啞啡啤啥啦啪喀喂善喇喉喊喘喜喝喧嘉嘗嘛嘴嘻嘿器噴噸嚼囊囉圖團園圓圍圈場報塊塑塔塗塞填境墊墓牆增墨墮壁墾壘壞壯聲壺處備複夏夠夢頭夾奪獎奮婦媽妖妙妥妨妮妹妻姆姊始姐姑姓委姿威娃娘娛婁婆婚媒媛嫩嬰孫宅宇守安宋完宏宗官定宛宜寶客宣室宮宰害宴宵家容宿寂寄密富寒寓察寡寢寧審寬寵尋導爾尖尚尤就尺尼盡尾局層居屆屈屋屍屏展屬歲豈崗島嶺嶽岸峽峰崇崎崑崖崩嵐嵩川州巡巢巧巨差幣帥師席帳帶常帽幅幕幫幹幸幻幼幽廣莊慶庇床序底店府度座庫庭康庸廉廊廢延建異棄弄弊式引弘弟張彌弦弧彎弱彈強歸錄形彩彬彭彰影役彼往征待很律徐徑徒得御復循微徵德徹必憶忌忍志忘忙忠快念忽態怎怒怕怖思怠急怨怪怯總恥恨恩恭息恰懇惡惱悄悉悔悟悠患悅懸悲悶悼情惑惜惠惰想惹愁愈愉意愚愛感愧慈慌慎慕慢慣慧慨憊憐憑憲應懂懈懦懲懷戀戒戰戲房扁扇扎打托扣執擴掃揚扭扮扯擾批找承技抄把抑抓投抗折撫拋搶護擔拆拉拌拍拐拒拓拔拖拘拙招拜擬攏揀擁攔擰撥擇括拭拳拷拼拾拿持指按挑挖挪振挺挽挾捆捉捕損換搗捧據捶捷掀授掉掌掏排掖掘掛掠採探接控推掩措描提插握揮援搖搜搞搬搭攜攝擺攤摔摘摩摸摹撐撒撕撞撤播撮撰撲撻撼擂擅操擎擠擦擱擲攀攘攢攪攬"
    "編號名稱日期金額數量單價總計合計備註部門姓名電話地址客戶訂單商品產品類型狀態時間年月元公司帳號銀行卡號身份證郵編省市區縣學校班級成績分數工資獎金稅率折扣庫存入庫出庫審核經辦人匯總明細報表項目預算成本利潤銷售採購合同發票物流快遞運單收件發件渠道來源比例佔比同比環比增長率平均最大最小統計序號編碼代碼規格型號單位批次有效期負責人聯繫方式郵箱性別年齡職位職級入職離職考勤請假加班績效城市省份國家地區貨幣匯率付款收款餘額應付應收完成待處理取消異常正常有效無效男女台灣台北高雄台中台南新竹桃園財務會計營運採購業務管理系統資料清單檔案測試"
)

COMMON_CJK_PUNCT: frozenset[str] = frozenset("，。、；：？！“”‘’（）【】《》—…·￥「」『』〔〕〈〉")

SUPPORTED_DELIMITERS: tuple[str, ...] = (",", "\t", ";", "|")

_HTML_START_RE = re.compile(
    r"^\s*(?:<!doctype\s+html|<html\b|<head\b|<meta\b|<style\b|<table\b|<!--)",
    re.IGNORECASE,
)
_HTML_TABLE_RE = re.compile(r"<table\b", re.IGNORECASE)
_HTML_ROW_RE = re.compile(r"<tr\b", re.IGNORECASE)
_HTML_CELL_RE = re.compile(r"<(?:td|th)\b", re.IGNORECASE)


@dataclass(frozen=True)
class EncodingResult:
    """Result of encoding detection."""

    encoding: str
    confidence_score: float
    had_errors: bool = False


def _score_decoded_text(text: str, is_utf8: bool = False) -> float:
    """Score decoded text using common Chinese character frequency and mojibake penalties."""
    non_ascii_count = 0
    score = 0.0

    for ch in text:
        code = ord(ch)
        if code < 128:
            # Penalize raw NUL or unexpected control characters (excluding \t \n \r \f)
            if code < 32 and code not in (9, 10, 12, 13):
                score -= 15.0
                non_ascii_count += 1
            elif code == 127:
                score -= 10.0
                non_ascii_count += 1
            continue

        non_ascii_count += 1
        if ch == "\ufffd":
            score -= 25.0
        elif ch in COMMON_SIMP_CHARS or ch in COMMON_TRAD_CHARS:
            score += 3.0
        elif ch in COMMON_CJK_PUNCT:
            score += 2.0
        elif 0x4E00 <= code <= 0x9FFF:
            # Uncommon CJK unified ideograph (mojibake often lands here)
            score -= 0.6
        elif 0x3400 <= code <= 0x4DBF or 0xF900 <= code <= 0xFAFF:
            # Rare CJK Extension A / compatibility ideographs
            score -= 1.5
        elif 0xE000 <= code <= 0xF8FF:
            # Private Use Area (very common artifact when UTF-8 is misdecoded as GBK)
            score -= 12.0
        elif 0x0080 <= code <= 0x009F:
            # C1 control characters
            score -= 12.0
        elif 0xFF01 <= code <= 0xFF5E:
            # Fullwidth ASCII forms (common in Chinese spreadsheets)
            score += 0.5
        elif 0x00A0 <= code <= 0x024F:
            # Latin-1 / Latin Extended (occasionally real accents, often UTF-8/GBK artifacts)
            score -= 0.2
        else:
            # Box drawing, Hangul, Cyrillic, obscure symbols
            score -= 2.0

    if non_ascii_count == 0:
        return 0.0

    avg = score / non_ascii_count
    # Modest structural bonus for strictly valid multi-byte UTF-8
    if is_utf8:
        avg += 0.35
    return avg


def _decode_sample(data: bytes, encoding: str, strict: bool = True) -> tuple[str, bool]:
    """Decode bytes (handling potential multi-byte boundary cut when sampled)."""
    if not strict:
        return data.decode(encoding, errors="replace"), True

    # Try full sample first; if truncated mid-char at the very end, trim up to 3 bytes
    for trim in range(0, min(4, len(data))):
        chunk = data if trim == 0 else data[:-trim]
        try:
            return chunk.decode(encoding, errors="strict"), False
        except UnicodeDecodeError as exc:
            # Only retry trimming if failure is right near the end of a truncated buffer
            if exc.start < len(data) - 4:
                raise
    return data.decode(encoding, errors="strict"), False


def normalize_encoding_name(encoding: str) -> str:
    """Normalize common user-supplied encoding aliases."""
    cleaned = encoding.strip().lower().replace("_", "-")
    aliases = {
        "utf8": "utf-8",
        "utf-8-bom": "utf-8-sig",
        "utf8-sig": "utf-8-sig",
        "gb2312": "gb18030",
        "cp936": "gbk",
        "cp950": "big5",
        "big5hkscs": "big5hkscs",
    }
    return aliases.get(cleaned, cleaned)


def detect_encoding(data: bytes, preferred_encoding: str | None = None) -> EncodingResult:
    """Detect text encoding among UTF-8 (with/without BOM), GBK/GB18030, and Big5.

    Uses BOM checks first, then common Chinese character frequency scoring across
    strictly decodable candidates.
    """
    if preferred_encoding:
        enc = normalize_encoding_name(preferred_encoding)
        try:
            data.decode(enc, errors="strict")
            return EncodingResult(encoding=enc, confidence_score=100.0, had_errors=False)
        except LookupError as exc:
            raise EncodingDetectionError(f"不支持的编码名称: {preferred_encoding}") from exc
        except UnicodeDecodeError as exc:
            raise EncodingDetectionError(
                f"无法使用指定编码 '{preferred_encoding}' 解码文件: {exc}"
            ) from exc

    if not data:
        return EncodingResult(encoding="utf-8", confidence_score=0.0, had_errors=False)

    # 1. BOM checks
    if data.startswith(b"\xef\xbb\xbf"):
        try:
            data.decode("utf-8-sig", errors="strict")
            return EncodingResult(encoding="utf-8-sig", confidence_score=10.0, had_errors=False)
        except UnicodeDecodeError:
            pass
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            data.decode("utf-16", errors="strict")
            return EncodingResult(encoding="utf-16", confidence_score=10.0, had_errors=False)
        except UnicodeDecodeError:
            pass

    # 2. Pure ASCII fast path
    if all(b < 128 for b in data[:262144]) and all(b < 128 for b in data):
        return EncodingResult(encoding="utf-8", confidence_score=1.0, had_errors=False)

    sample = data[:262144]
    is_truncated = len(data) > len(sample)

    # Candidate encodings to score strictly
    strict_candidates: list[tuple[str, float]] = []
    for candidate in ("utf-8", "gb18030", "big5"):
        try:
            if is_truncated:
                text, _ = _decode_sample(sample, candidate, strict=True)
            else:
                text = data.decode(candidate, errors="strict")
        except UnicodeDecodeError:
            continue

        score = _score_decoded_text(text, is_utf8=(candidate == "utf-8"))
        # Distinguish GBK vs GB18030 when gb18030 succeeds
        reported = candidate
        if candidate == "gb18030":
            try:
                if is_truncated:
                    _decode_sample(sample, "gbk", strict=True)
                else:
                    data.decode("gbk", errors="strict")
                reported = "gbk"
            except UnicodeDecodeError:
                reported = "gb18030"

        strict_candidates.append((reported, score))

    if strict_candidates:
        # Sort by highest score; deterministic preference utf-8 > gbk > gb18030 > big5 on exact tie
        priority = {"utf-8": 3, "gbk": 2, "gb18030": 1, "big5": 0}
        strict_candidates.sort(key=lambda item: (round(item[1], 6), priority.get(item[0], -1)), reverse=True)
        best_enc, best_score = strict_candidates[0]
        return EncodingResult(encoding=best_enc, confidence_score=best_score, had_errors=False)

    # 3. Fallback with replacement characters if file contains isolated corrupted bytes
    fallback_candidates: list[tuple[str, float]] = []
    for candidate in ("utf-8", "gb18030", "big5"):
        text, _ = _decode_sample(sample, candidate, strict=False)
        score = _score_decoded_text(text, is_utf8=(candidate == "utf-8"))
        fallback_candidates.append((candidate, score))

    fallback_candidates.sort(key=lambda item: item[1], reverse=True)
    best_enc, best_score = fallback_candidates[0]
    return EncodingResult(encoding=best_enc, confidence_score=best_score, had_errors=True)


def detect_format(data: bytes, filename: str = "") -> str:
    """Detect real input format from magic bytes and content structure.

    Returns one of: 'ole', 'xlsx', 'ods', 'html', 'csv'.
    Raises UnsupportedFormatError for unrecognized binary formats.
    """
    if not data:
        return "csv"

    # 1. OLE2 Compound File (.xls / .et)
    if data.startswith(OLE_MAGIC):
        return "ole"

    # 2. ZIP-based formats (.xlsx / .ods)
    if data.startswith(ZIP_MAGICS):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                names = set(zf.namelist())
                if "mimetype" in names:
                    mime = zf.read("mimetype").decode("ascii", errors="ignore").strip()
                    if "opendocument.spreadsheet" in mime:
                        return "ods"
                if "content.xml" in names and "xl/workbook.xml" not in names:
                    # Also check content.xml for OpenDocument spreadsheet root
                    head = zf.read("content.xml")[:512].decode("utf-8", errors="ignore")
                    if "office:spreadsheet" in head or "opendocument" in head:
                        return "ods"
                if "xl/workbook.xml" in names or any(n.startswith("xl/") for n in names):
                    return "xlsx"
        except zipfile.BadZipFile as exc:
            raise UnsupportedFormatError(
                f"文件包含 ZIP 魔数但无法作为有效压缩包读取: {filename or '<bytes>'}"
            ) from exc
        raise UnsupportedFormatError(
            f"不支持的 ZIP 压缩包格式（非 .xlsx 或 .ods）: {filename or '<bytes>'}"
        )

    # 3. Known unsupported binary files
    for magic, label in KNOWN_UNSUPPORTED_MAGICS:
        if data.startswith(magic):
            raise UnsupportedFormatError(f"不支持的二进制格式 ({label}): {filename or '<bytes>'}")

    # 4. Guard against arbitrary binary files (high ratio of NUL bytes unless UTF-16)
    if not data.startswith((b"\xff\xfe", b"\xfe\xff")):
        sample = data[:4096]
        if sample.count(0) > max(4, len(sample) // 20):
            raise UnsupportedFormatError(
                f"检测到无法识别的二进制内容，不是文本或支持的表格格式: {filename or '<bytes>'}"
            )

    # 5. HTML table disguised as .xls / .html / .csv
    probe_bytes = data[:65536]
    # Strip UTF-8 BOM if present
    if probe_bytes.startswith(b"\xef\xbb\xbf"):
        probe_bytes = probe_bytes[3:]
    # ASCII tags are identical in UTF-8, GBK, Big5; UTF-16 needs decoding
    if probe_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
        probe_text = probe_bytes.decode("utf-16", errors="ignore")
    else:
        probe_text = probe_bytes.decode("latin-1", errors="ignore")

    has_table = bool(_HTML_TABLE_RE.search(probe_text))
    has_row = bool(_HTML_ROW_RE.search(probe_text))
    has_cell = bool(_HTML_CELL_RE.search(probe_text))
    starts_like_html = bool(_HTML_START_RE.search(probe_text))

    if has_table and has_row and (starts_like_html or has_cell):
        return "html"

    # 6. Plain text delimited table (.csv / .txt / .tsv)
    return "csv"


def normalize_delimiter(delimiter: str) -> str:
    """Normalize user-specified delimiter (e.g. '\\t' or 'tab' -> tab char)."""
    if delimiter in ("\\t", "tab", "TAB"):
        return "\t"
    if len(delimiter) != 1:
        raise ValueError(f"分隔符必须是单个字符（或 '\\t' / 'tab'），收到: {delimiter!r}")
    return delimiter


def detect_delimiter(text: str, preferred_delimiter: str | None = None) -> str:
    """Detect CSV delimiter among comma, tab, semicolon, and pipe."""
    if preferred_delimiter is not None:
        return normalize_delimiter(preferred_delimiter)

    # Collect up to 50 non-empty lines
    lines = [line for line in text.splitlines() if line.strip()][:50]
    if not lines:
        return ","

    sample = "\n".join(lines)
    best_delim = ","
    best_score = -1.0

    # Priority weight for ties: comma > tab > semicolon > pipe
    tie_bias = {",": 0.04, "\t": 0.03, ";": 0.02, "|": 0.01}

    for delim in SUPPORTED_DELIMITERS:
        # Fast skip if delimiter doesn't appear at all
        if delim not in sample:
            continue
        try:
            rows = list(csv.reader(io.StringIO(sample), delimiter=delim))
        except csv.Error:
            continue
        col_counts = [len(r) for r in rows if r]
        if not col_counts:
            continue
        max_cols = max(col_counts)
        if max_cols < 2:
            continue

        freq = Counter(col_counts)
        # Prefer modal column count >= 2
        multi_col_counts = {k: v for k, v in freq.items() if k >= 2}
        if not multi_col_counts:
            continue
        modal_cols, modal_rows = max(multi_col_counts.items(), key=lambda kv: (kv[1], kv[0]))
        consistency = modal_rows / len(col_counts)

        # Score favors high row consistency and >= 2 columns, without letting random commas in text beat consistent tabs
        score = consistency * 10.0 + min(modal_cols, 20) * 0.15 + tie_bias[delim]
        if score > best_score:
            best_score = score
            best_delim = delim

    return best_delim
