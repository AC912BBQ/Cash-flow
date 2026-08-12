"""
多品类利润管理系统
支持：得物商品、化妆品、相纸、门票、电子产品
每个品类独立 Excel 文件，共享通用功能
"""

import json
import os
import shutil
from datetime import datetime, timedelta

try:
    import pandas as pd
except ImportError:
    print("缺少依赖库，请安装：pip install pandas openpyxl")
    exit(1)

# ── 终端颜色 ──
RED = "\033[91m"
YELLOW = "\033[93m"
RESET = "\033[0m"

DATE_FORMATS = ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"]

# ── 新增功能：修改日志 / 提醒数据 ──
LOG_FILE = "edit_log.xlsx"            # 修改记录日志
LOG_COLUMNS = ["修改时间", "品类", "记录编号", "字段", "原值", "新值", "备份文件"]
REMINDER_FILE = "reminders.xlsx"      # 提醒数据（独立 Excel）
REMINDER_COLUMNS = ["提醒ID", "品类", "商品名称", "提醒时间", "提醒类型", "提醒内容", "状态", "创建时间", "完成时间"]
REMINDER_TYPES = ["卖出", "退货", "检查"]

# ── 货品观察（得物搬砖选品） ──
WATCH_FILE = "dewu_watch.xlsx"        # 观察货品数据
WATCH_IMAGE_DIR = "watch_images"      # 商品图片存放目录
WATCH_DRAFT_FILE = "dewu_watch_draft.json"  # 未完成输入的草稿
WATCH_COLUMNS = [
    "品牌名", "商品全称", "种类", "货号", "推荐颜色", "推荐码数",
    "推荐下单价格", "推荐下单日期", "商品图片", "状态", "备注",
]
WATCH_STATUSES = ["观察中", "已下单", "已放弃"]

# ══════════════════════════════════════════
#  品类配置
# ══════════════════════════════════════════

CATEGORIES = {
    "1": {
        "name": "得物商品",
        "file": "dewu_records.xlsx",
        "columns": [
            "下单日期", "设备", "购物平台", "商品货号", "商品类目", "尺码", "品牌",
            "总价", "支付方式", "是否闪电发货", "建议出价", "情况", "签收日期",
            "交易状态", "售价", "进价", "运费", "返利金额", "利润", "净利润",
            "售出日期", "备注",
        ],
        "status_col": "交易状态",
        "sold": ["已售出"], "unsold": ["未售出"], "returned": ["退货"],
        "order_col": "下单日期", "sell_col": "售出日期",
        "brand_col": "品牌", "platform_col": "购物平台",
        "profit_col": "利润", "net_col": "净利润",
        "inv_name_col": "商品货号", "inv_cost_col": "进价",
        "fee_rate": 0.95,  # 得物扣 5% 手续费
    },
    "2": {
        "name": "化妆品",
        "file": "cosmetics_records.xlsx",
        "columns": [
            "下单日期", "购物平台", "商品名称", "品牌", "规格", "总价", "进价", "售价",
            "运费", "返利金额", "利润", "净利润", "交易状态", "售出日期", "保质期", "备注",
        ],
        "status_col": "交易状态",
        "sold": ["已售出"], "unsold": ["未售出"], "returned": ["退货"],
        "order_col": "下单日期", "sell_col": "售出日期",
        "brand_col": "品牌", "platform_col": "购物平台",
        "profit_col": "利润", "net_col": "净利润",
        "inv_name_col": "商品名称", "inv_cost_col": "进价",
        "fee_rate": 1.0,
        "expiry_col": "保质期",  # 临期预警
    },
    "3": {
        "name": "相纸",
        "file": "film_records.xlsx",
        "columns": [
            "下单日期", "购物平台", "品牌", "型号", "张数", "单价", "总价", "进价", "售价",
            "运费", "利润", "净利润", "交易状态", "售出日期", "库存数量", "备注",
        ],
        "status_col": "交易状态",
        "sold": ["已售出"], "unsold": ["未售出"], "returned": ["退货"],
        "order_col": "下单日期", "sell_col": "售出日期",
        "brand_col": "品牌", "platform_col": "购物平台",
        "profit_col": "利润", "net_col": "净利润",
        "inv_name_col": "型号", "inv_cost_col": "进价", "inv_qty_col": "库存数量",
        "fee_rate": 1.0,
        "stock_col": "库存数量",
    },
    "4": {
        "name": "门票",
        "file": "ticket_records.xlsx",
        "columns": [
            "下单日期", "抢票平台", "演出名称", "艺人", "场次日期", "座位区域",
            "原价", "抢票价", "售价", "利润", "净利润", "交易状态",
            "售出日期", "客户来源", "备注",
        ],
        "status_col": "交易状态",
        "sold": ["已售"], "unsold": ["未售"], "returned": ["退票"],
        "order_col": "下单日期", "sell_col": "售出日期",
        "brand_col": "艺人", "platform_col": "抢票平台",
        "profit_col": "利润", "net_col": "净利润",
        "inv_name_col": "演出名称", "inv_cost_col": "抢票价",
        "fee_rate": 1.0,
        "event_col": "场次日期",  # 演出前提醒
    },
    "5": {
        "name": "电子产品",
        "file": "electronics_records.xlsx",
        "columns": [
            "下单日期", "购物平台", "商品名称", "品牌", "型号", "配置/颜色",
            "总价", "进价", "售价", "运费", "返利金额", "利润", "净利润",
            "交易状态", "售出日期", "保修期", "备注",
        ],
        "status_col": "交易状态",
        "sold": ["已售出"], "unsold": ["未售出"], "returned": ["退货"],
        "order_col": "下单日期", "sell_col": "售出日期",
        "brand_col": "品牌", "platform_col": "购物平台",
        "profit_col": "利润", "net_col": "净利润",
        "inv_name_col": "商品名称", "inv_cost_col": "进价",
        "fee_rate": 1.0,
        "warranty_col": "保修期",
    },
}

# 当前选中的品类（运行时设置）
CURRENT: dict = {}


# ══════════════════════════════════════════
#  输入工具
# ══════════════════════════════════════════

# 表单退出机制（目前用于添加观察货品）：任意输入框输入以下词可退出
_EXIT_WORDS = {"退出", "quit", "q"}
_EXIT_ENABLED = False


class DraftExit(Exception):
    """用户输入退出指令时抛出，由表单捕获后提供保存草稿选项"""


def read_float(prompt: str, allow_empty: bool = False, default: float = 0) -> float:
    while True:
        value = input(prompt).strip()
        if _EXIT_ENABLED and value.lower() in _EXIT_WORDS:
            raise DraftExit()
        if not value:
            if allow_empty:
                return default
            print("  不能为空。")
            continue
        try:
            return float(value)
        except ValueError:
            print("  请输入有效数字。")


def read_int(prompt: str, default: int = 0) -> int:
    while True:
        value = input(prompt).strip()
        if not value:
            return default
        try:
            return int(value)
        except ValueError:
            print("  请输入整数。")


def read_str(prompt: str, default: str = "", required: bool = False) -> str:
    value = input(f"{prompt}{'（回车=' + default + '）' if default else ''}：").strip()
    if _EXIT_ENABLED and value.lower() in _EXIT_WORDS:
        raise DraftExit()
    if value:
        return value
    if required and not default:
        print("  不能为空。")
        return read_str(prompt, default, required)
    return default


def read_yes_no(prompt: str, default: str = "否") -> str:
    value = input(f"{prompt}（是/否，回车={default}）：").strip()
    return value if value in ("是", "否") else default


def parse_datetime(text: str) -> datetime | None:
    if not text or str(text) == "nan":
        return None
    text = str(text).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def read_date(prompt: str, allow_empty: bool = False, default_today: bool = False,
              default: str = "") -> str:
    """读取日期，返回字符串格式；default_today=True 时回车自动用今天，default 用于恢复上次输入"""
    while True:
        value = input(prompt).strip()
        if _EXIT_ENABLED and value.lower() in _EXIT_WORDS:
            raise DraftExit()
        if not value:
            if default:
                return default
            if default_today:
                return datetime.now().strftime("%Y-%m-%d")
            if allow_empty:
                return ""
            print("  不能为空。")
            continue
        if parse_datetime(value):
            return value if len(value) > 10 else value + " 00:00:00" if " " not in value else value
        print("  格式无效，请用 2026-07-25。")


def read_status(cat: dict) -> str:
    sold = "/".join(cat["sold"])
    unsold = "/".join(cat["unsold"])
    ret = "/".join(cat["returned"])
    print(f"  1={sold}  2={unsold}  3={ret}")
    opts = {cat["sold"][0]: "1", cat["unsold"][0]: "2", cat["returned"][0]: "3"}
    rev = {"1": cat["sold"][0], "2": cat["unsold"][0], "3": cat["returned"][0]}
    while True:
        v = input("交易状态（1/2/3）：").strip()
        if v in rev:
            return rev[v]
        if v in opts:
            return v
        print("  无效选项。")


def read_year_month() -> tuple[int, int]:
    while True:
        v = input("年月（2026-07）：").strip()
        try:
            dt = datetime.strptime(v, "%Y-%m")
            return dt.year, dt.month
        except ValueError:
            print("  格式无效。")


def read_date_range() -> tuple[datetime, datetime]:
    s = read_date("起始日期：")
    while True:
        e = read_date("结束日期：")
        sd, ed = parse_datetime(s), parse_datetime(e)
        if sd and ed and ed >= sd:
            return sd, ed.replace(hour=23, minute=59, second=59)
        print("  结束日期不能早于起始。")


# ══════════════════════════════════════════
#  数据处理
# ══════════════════════════════════════════

def to_dt(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce")


# 金额/数量列（保持数字类型，不转 object）
_NUMERIC_COLS = {
    "总价", "建议出价", "售价", "进价", "运费", "返利金额", "利润", "净利润",
    "单价", "张数", "库存数量", "原价", "抢票价",
}


def load_data(cat: dict) -> pd.DataFrame:
    """加载品类数据，自动补全缺失列"""
    if os.path.exists(cat["file"]):
        df = pd.read_excel(cat["file"])
        for col in cat["columns"]:
            if col not in df.columns:
                df[col] = ""
        df = df[cat["columns"]]
        # 文本列统一为 object，避免空列被读成 float 后写回字符串报错（兼容 pandas 3.0）
        for col in cat["columns"]:
            if col not in _NUMERIC_COLS and df[col].dtype.kind not in "OUS":
                df[col] = df[col].astype(object)
        return df
    return pd.DataFrame(columns=cat["columns"])


def save_data(cat: dict, df: pd.DataFrame) -> None:
    df.to_excel(cat["file"], index=False)
    print(f"  已保存 → {cat['file']}")


def calc_profit(cat_id: str, buy: float, sell: float, shipping: float = 0, rebate: float = 0) -> tuple[float, float]:
    """计算利润和净利润"""
    profit = round(sell - buy - shipping + rebate, 2)
    net = round(profit * CATEGORIES[cat_id]["fee_rate"], 2)
    return profit, net


def print_table(df: pd.DataFrame, cols: list[str] | None = None,
                warn_rows: set | None = None) -> None:
    """表格形式展示，warn_rows 为需要标红的行索引集合"""
    if df.empty:
        print("  （无数据）")
        return
    cols = [c for c in (cols or df.columns) if c in df.columns]
    display = df[cols].reset_index(drop=True)

    widths = {c: min(max(len(str(c)), *(len(str(v)) for v in display[c])), 18) for c in cols}
    header = " | ".join(str(c).ljust(widths[c])[:widths[c]] for c in cols)
    print(header)
    print("-+-".join("-" * widths[c] for c in cols))

    for i, row in display.iterrows():
        cells = [str(row[c]).ljust(widths[c])[:widths[c]] for c in cols]
        line = " | ".join(cells)
        orig_idx = df.index[i] if i < len(df.index) else i
        if warn_rows and orig_idx in warn_rows:
            print(f"{RED}{line}{RESET}")
        else:
            print(line)


# ══════════════════════════════════════════
#  通用辅助：库存总览 / 修改记录
# ══════════════════════════════════════════

def _get_cat_id(cat: dict) -> str:
    """按品类名反查配置 key（1-5）"""
    for k, v in CATEGORIES.items():
        if v["name"] == cat["name"]:
            return k
    return ""


def _num(v, default: float = 0.0) -> float:
    """安全转数字，空值/NaN/非数字返回 default"""
    if v is None:
        return default
    try:
        if isinstance(v, float) and pd.isna(v):
            return default
        s = str(v).strip()
        if s == "" or s.lower() == "nan":
            return default
        return float(s)
    except (ValueError, TypeError):
        return default


def _clean(v) -> str:
    """把 None/NaN 显示为空字符串"""
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    s = str(v).strip()
    return "" if s.lower() == "nan" else s


# ══════════════════════════════════════════
#  品类专属：添加记录
# ══════════════════════════════════════════

def add_record() -> None:
    """根据当前品类添加记录"""
    cat = CURRENT
    cat_id = [k for k, v in CATEGORIES.items() if v["name"] == cat["name"]][0]
    print(f"\n--- 添加记录 [{cat['name']}] ---")

    row: dict = {}

    if cat_id == "1":  # 得物
        row["下单日期"] = read_date("下单日期（回车=今天）：", default_today=True)
        row["设备"] = read_str("设备（手机1/2/3/4）")
        row["购物平台"] = read_str("购物平台", required=True)
        row["商品货号"] = read_str("商品货号")
        row["商品类目"] = read_str("商品类目（鞋子/衣服等）")
        row["尺码"] = read_str("尺码")
        row["品牌"] = read_str("品牌")
        row["总价"] = read_float("总价：")
        row["支付方式"] = read_str("支付方式（现金/信用卡/花呗/白条）")
        row["是否闪电发货"] = read_yes_no("是否闪电发货")
        row["建议出价"] = read_float("建议出价：", allow_empty=True)
        row["情况"] = read_str("情况（正常/瑕疵等）", "正常")
        row["签收日期"] = read_date("签收日期（回车跳过）：", allow_empty=True)
        row["交易状态"] = read_status(cat)
        row["售价"] = read_float("售价：")
        row["进价"] = read_float("进价：")
        row["运费"] = read_float("运费：", allow_empty=True)
        row["返利金额"] = read_float("返利金额：", allow_empty=True)
        row["利润"], row["净利润"] = calc_profit(cat_id, row["进价"], row["售价"], row["运费"], row["返利金额"])
        row["售出日期"] = read_date("售出日期（回车跳过）：", allow_empty=True) if row["交易状态"] in cat["sold"] else ""
        row["备注"] = read_str("备注")

    elif cat_id == "2":  # 化妆品
        row["下单日期"] = read_date("下单日期（回车=今天）：", default_today=True)
        row["购物平台"] = read_str("购物平台", required=True)
        row["商品名称"] = read_str("商品名称", required=True)
        row["品牌"] = read_str("品牌")
        row["规格"] = read_str("规格（如 50ml）")
        row["总价"] = read_float("总价：")
        row["进价"] = read_float("进价：")
        row["售价"] = read_float("售价：")
        row["运费"] = read_float("运费：", allow_empty=True)
        row["返利金额"] = read_float("返利金额：", allow_empty=True)
        row["利润"], row["净利润"] = calc_profit(cat_id, row["进价"], row["售价"], row["运费"], row["返利金额"])
        row["交易状态"] = read_status(cat)
        row["售出日期"] = read_date("售出日期（回车跳过）：", allow_empty=True) if row["交易状态"] in cat["sold"] else ""
        row["保质期"] = read_date("保质期/到期日（回车跳过）：", allow_empty=True)
        row["备注"] = read_str("备注")

    elif cat_id == "3":  # 相纸
        row["下单日期"] = read_date("下单日期（回车=今天）：", default_today=True)
        row["购物平台"] = read_str("购物平台", required=True)
        row["品牌"] = read_str("品牌（富士/柯达等）")
        row["型号"] = read_str("型号（如 instax mini）")
        row["张数"] = read_int("张数：", 1)
        row["单价"] = read_float("单价：")
        row["总价"] = round(row["张数"] * row["单价"], 2)
        print(f"  总价自动计算：{row['总价']} 元")
        row["进价"] = read_float("进价：")
        row["售价"] = read_float("售价：")
        row["运费"] = read_float("运费：", allow_empty=True)
        row["利润"], row["净利润"] = calc_profit(cat_id, row["进价"], row["售价"], row["运费"])
        row["交易状态"] = read_status(cat)
        row["售出日期"] = read_date("售出日期（回车跳过）：", allow_empty=True) if row["交易状态"] in cat["sold"] else ""
        row["库存数量"] = read_int("库存数量：", 1 if row["交易状态"] in cat["unsold"] else 0)
        row["备注"] = read_str("备注")

    elif cat_id == "4":  # 门票
        row["下单日期"] = read_date("下单日期（回车=今天）：", default_today=True)
        row["抢票平台"] = read_str("抢票平台", required=True)
        row["演出名称"] = read_str("演出名称", required=True)
        row["艺人"] = read_str("艺人")
        row["场次日期"] = read_date("场次日期：")
        row["座位区域"] = read_str("座位区域")
        row["原价"] = read_float("原价：")
        row["抢票价"] = read_float("抢票价（成本）：")
        row["售价"] = read_float("售价：")
        row["利润"], row["净利润"] = calc_profit(cat_id, row["抢票价"], row["售价"])
        row["交易状态"] = read_status(cat)
        row["售出日期"] = read_date("售出日期（回车跳过）：", allow_empty=True) if row["交易状态"] in cat["sold"] else ""
        row["客户来源"] = read_str("客户来源（闲鱼/朋友圈/黄牛群）")
        row["备注"] = read_str("备注")

    elif cat_id == "5":  # 电子产品
        row["下单日期"] = read_date("下单日期（回车=今天）：", default_today=True)
        row["购物平台"] = read_str("购物平台", required=True)
        row["商品名称"] = read_str("商品名称", required=True)
        row["品牌"] = read_str("品牌")
        row["型号"] = read_str("型号")
        row["配置/颜色"] = read_str("配置/颜色")
        row["总价"] = read_float("总价：")
        row["进价"] = read_float("进价：")
        row["售价"] = read_float("售价：")
        row["运费"] = read_float("运费：", allow_empty=True)
        row["返利金额"] = read_float("返利金额：", allow_empty=True)
        row["利润"], row["净利润"] = calc_profit(cat_id, row["进价"], row["售价"], row["运费"], row["返利金额"])
        row["交易状态"] = read_status(cat)
        row["售出日期"] = read_date("售出日期（回车跳过）：", allow_empty=True) if row["交易状态"] in cat["sold"] else ""
        row["保修期"] = read_date("保修期/到期日（回车跳过）：", allow_empty=True)
        row["备注"] = read_str("备注")

    df = load_data(cat)
    df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    save_data(cat, df)
    print(f"\n✓ 录入成功 | 利润：{row['利润']} 元 | 净利润：{row['净利润']} 元")


# ══════════════════════════════════════════
#  通用功能
# ══════════════════════════════════════════

def view_history() -> None:
    print(f"\n--- 历史记录 [{CURRENT['name']}] ---")
    df = load_data(CURRENT)
    if df.empty:
        print("暂无记录。")
        return
    # 显示关键列（最多 8 列，避免太宽）
    key_cols = [CURRENT["order_col"], CURRENT["brand_col"], CURRENT["platform_col"],
                CURRENT["profit_col"], CURRENT["net_col"], CURRENT["status_col"]]
    extra = [c for c in df.columns if c not in key_cols][:4]
    print(f"共 {len(df)} 条：")
    print_table(df, key_cols + extra)
    print("\n  0.返回  1.修改记录")
    if input("选择：").strip() == "1":
        edit_record(df)


def edit_record(df: pd.DataFrame) -> None:
    """修改记录：售价/交易状态/售出日期/备注/建议出价（得物），改后重算利润并记日志"""
    cat = CURRENT
    cat_id = _get_cat_id(cat)
    if df.empty:
        print("暂无记录。")
        return

    # 带编号列表，方便定位要修改的记录
    show = df.copy()
    show.insert(0, "编号", range(1, len(show) + 1))
    key_cols = ["编号", cat["order_col"], cat["brand_col"], cat["platform_col"],
                cat["status_col"], cat["net_col"]]
    print_table(show, [c for c in key_cols if c in show.columns])

    try:
        n = int(input("输入要修改的记录编号（0取消）：").strip())
    except ValueError:
        print("  无效编号。")
        return
    if n == 0:
        return
    if not 1 <= n <= len(df):
        print("  编号超出范围。")
        return

    pos = n - 1
    row = df.loc[df.index[pos]].copy()  # 当前行（修改中）
    original = row.copy()               # 原始值（备份）
    changes: list[dict] = []
    has_sku_col = "建议出价" in df.columns

    while True:
        print(f"\n--- 修改第 {n} 条记录 ---")
        print(f"  当前：售价={_clean(row.get('售价'))} | 状态={_clean(row.get(cat['status_col']))} | "
              f"售出日期={_clean(row.get(cat['sell_col']))} | 备注={_clean(row.get('备注'))}"
              + (f" | 建议出价={_clean(row.get('建议出价'))}" if has_sku_col else ""))
        print("  1.售价  2.交易状态  3.售出日期  4.备注" + ("  5.建议出价" if has_sku_col else "") + "  0.保存退出")
        c = input("选择：").strip()
        if c == "0":
            break
        elif c == "1":
            old = _clean(row.get("售价"))
            new = read_float(f"新售价（回车保持 {old}）：", allow_empty=True, default=_num(row.get("售价")))
            if abs(_num(new) - _num(old)) > 1e-9:
                row["售价"] = new
                changes.append({"字段": "售价", "原值": old, "新值": _clean(new)})
        elif c == "2":
            _edit_status_field(cat, row, changes)
        elif c == "3":
            old = _clean(row.get(cat["sell_col"]))
            v = input(f"新售出日期（回车保持 {old or '空'}，输入'清空'清除）：").strip()
            if v == "清空":
                new = ""
            elif v:
                if not parse_datetime(v):
                    print("  日期格式无效，未修改。")
                    continue
                new = v if len(v) > 10 else v
            else:
                new = None
            if new is not None and new != old:
                row[cat["sell_col"]] = new
                changes.append({"字段": cat["sell_col"], "原值": old, "新值": new})
        elif c == "4":
            old = _clean(row.get("备注"))
            new = read_str("新备注", default=old)
            if new != old:
                row["备注"] = new
                changes.append({"字段": "备注", "原值": old, "新值": new})
        elif c == "5" and has_sku_col:
            old = _clean(row.get("建议出价"))
            new = read_float("新建议出价（回车保持）：", allow_empty=True, default=_num(row.get("建议出价")))
            if abs(_num(new) - _num(old)) > 1e-9:
                row["建议出价"] = new
                changes.append({"字段": "建议出价", "原值": old, "新值": _clean(new)})
        else:
            print("  无效选项。")

    if not changes:
        print("  未做任何修改。")
        return

    # 自动重算利润（与添加记录使用同一公式）
    _recalc_row_profit(cat_id, row)

    # 修改前备份原始数据文件
    backup = backup_file(cat)

    # 写回并保存
    df.loc[df.index[pos]] = row
    save_data(cat, df)

    # 写修改日志
    append_edit_log(cat, n, changes, backup)
    print(f"\n✓ 修改完成，已重新计算利润：利润 {_clean(row.get('利润'))} | 净利润 {_clean(row.get('净利润'))}")


def _edit_status_field(cat: dict, row: pd.Series, changes: list[dict]) -> None:
    """修改交易状态，并联动售出日期（已售无日期→今天；改回未售/退货→清空）"""
    sold, unsold, ret = cat["sold"][0], cat["unsold"][0], cat["returned"][0]
    old_status = _clean(row.get(cat["status_col"]))
    print(f"  1={sold}  2={unsold}  3={ret}（回车保持 {old_status}）")
    v = input("新交易状态（1/2/3）：").strip()
    new_status = {"1": sold, "2": unsold, "3": ret}.get(v)
    if new_status is None:
        print("  无效选项，未修改。")
        return
    if new_status == old_status:
        print("  状态未变化。")
        return
    row[cat["status_col"]] = new_status
    changes.append({"字段": cat["status_col"], "原值": old_status, "新值": new_status})
    # 联动售出日期
    sc = cat["sell_col"]
    old_sell = _clean(row.get(sc))
    if new_status in cat["sold"] and not old_sell:
        row[sc] = datetime.now().strftime("%Y-%m-%d")
        changes.append({"字段": sc, "原值": old_sell, "新值": _clean(row.get(sc))})
    elif new_status in cat["unsold"] + cat["returned"] and old_sell:
        row[sc] = ""
        changes.append({"字段": sc, "原值": old_sell, "新值": ""})


def _recalc_row_profit(cat_id: str, row: pd.Series) -> None:
    """修改后按品类原公式重算利润/净利润"""
    if cat_id == "4":  # 门票：成本为抢票价
        row["利润"], row["净利润"] = calc_profit(cat_id, _num(row.get("抢票价")), _num(row.get("售价")))
    elif cat_id == "3":  # 相纸：无返利
        row["利润"], row["净利润"] = calc_profit(cat_id, _num(row.get("进价")), _num(row.get("售价")), _num(row.get("运费")))
    else:
        row["利润"], row["净利润"] = calc_profit(
            cat_id, _num(row.get("进价")), _num(row.get("售价")),
            _num(row.get("运费")), _num(row.get("返利金额")))


def backup_file(cat: dict) -> str:
    """修改前把品类原始 Excel 复制到 backups/ 目录，返回备份路径"""
    if not os.path.exists(cat["file"]):
        return ""
    os.makedirs("backups", exist_ok=True)
    fn = os.path.join("backups", cat["file"].replace(".xlsx", f"_backup_{datetime.now():%Y%m%d_%H%M%S}.xlsx"))
    shutil.copy2(cat["file"], fn)
    return fn


def append_edit_log(cat: dict, record_no: int, changes: list[dict], backup: str) -> None:
    """把修改内容逐字段追加到 edit_log.xlsx（含修改时间）"""
    if os.path.exists(LOG_FILE):
        log_df = pd.read_excel(LOG_FILE)
        for c in LOG_COLUMNS:
            if c not in log_df.columns:
                log_df[c] = ""
    else:
        log_df = pd.DataFrame(columns=LOG_COLUMNS)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = [{
        "修改时间": now, "品类": cat["name"], "记录编号": record_no,
        "字段": ch["字段"], "原值": str(ch["原值"]), "新值": str(ch["新值"]), "备份文件": backup,
    } for ch in changes]
    log_df = pd.concat([log_df, pd.DataFrame(rows, columns=LOG_COLUMNS)], ignore_index=True)
    log_df.to_excel(LOG_FILE, index=False)


def analyze_data() -> None:
    print(f"\n--- 数据分析 [{CURRENT['name']}] ---")
    df = load_data(CURRENT)
    if df.empty:
        print("暂无记录。")
        return
    cat = CURRENT
    sc = cat["status_col"]
    sold = df[df[sc].isin(cat["sold"])]

    # 按平台
    pc = cat["platform_col"]
    if not sold.empty:
        print(f"\n【按{pc}统计（已售）】")
        stats = sold.groupby(pc).agg(
            数量=(pc, "count"),
            总利润=(cat["profit_col"], "sum"),
            总净利润=(cat["net_col"], "sum"),
        ).round(2).sort_values("总净利润", ascending=False)
        print_table(stats.reset_index())

    # 按品牌/艺人
    bc = cat["brand_col"]
    if not sold.empty and sold[bc].astype(str).str.strip().any():
        print(f"\n【按{bc}统计（已售）】")
        stats = sold[sold[bc].astype(str).str.strip() != ""].groupby(bc).agg(
            数量=(bc, "count"), 总净利润=(cat["net_col"], "sum"),
        ).round(2).sort_values("总净利润", ascending=False)
        print_table(stats.reset_index())

    # 总体
    print("\n【总体】")
    print(f"  总记录：{len(df)} | 已售：{len(sold)} | 未售：{len(df[df[sc].isin(cat['unsold'])])}")
    if not sold.empty:
        print(f"  总利润：{sold[cat['profit_col']].sum():.2f} | 总净利润：{sold[cat['net_col']].sum():.2f}")

    # 每月汇总
    if not sold.empty:
        st = to_dt(sold[cat["sell_col"]])
        valid = sold[st.notna()].copy()
        if not valid.empty:
            valid["月份"] = st[st.notna()].dt.strftime("%Y-%m")
            ms = valid.groupby("月份").agg(
                售出数=("月份", "count"), 总净利润=(cat["net_col"], "sum"),
            ).round(2)
            print("\n【每月汇总】")
            print_table(ms.reset_index())


def view_inventory() -> None:
    print(f"\n--- 库存管理 [{CURRENT['name']}] ---")
    print("  1.库存列表  2.库存总览  0.返回")
    c0 = input("选择：").strip()
    if c0 == "2":
        inventory_overview()  # 全品类库存总览
        return
    if c0 != "1":
        return
    cat = CURRENT
    df = load_data(cat)
    sc = cat["status_col"]
    inv = df[df[sc].isin(cat["unsold"])].copy()
    if inv.empty:
        print("当前无库存。")
        return

    warn_rows: set = set()
    now = datetime.now()
    ot = to_dt(inv[cat["order_col"]])
    inv["存放天数"] = (now - ot).dt.days

    # ── 品类专属预警 ──
    cat_id = [k for k, v in CATEGORIES.items() if v["name"] == cat["name"]][0]

    if cat_id == "2" and "expiry_col" in cat:
        exp = to_dt(inv[cat["expiry_col"]])
        for idx in inv.index:
            if pd.notna(exp.loc[idx]) and exp.loc[idx] <= now + timedelta(days=90):
                warn_rows.add(idx)
        if warn_rows:
            print(f"{RED}⚠ {len(warn_rows)} 件临期（3个月内到期）{RESET}")

    if cat_id == "4" and "event_col" in cat:
        ev = to_dt(inv[cat["event_col"]])
        for idx in inv.index:
            if pd.notna(ev.loc[idx]) and now <= ev.loc[idx] <= now + timedelta(days=7):
                warn_rows.add(idx)
        if warn_rows:
            print(f"{RED}⚠ {len(warn_rows)} 张票演出前7天仍未售出{RESET}")

    # 超 30 天未售
    for idx in inv.index:
        if inv.loc[idx, "存放天数"] > 30:
            warn_rows.add(idx)

    cols = [cat["brand_col"], cat["platform_col"], cat["order_col"], "存放天数"]
    if cat_id == "3":
        cols.insert(0, "库存数量")
    if cat_id == "2":
        cols.append("保质期")
    if cat_id == "4":
        cols += ["演出名称", "场次日期"]
    if cat_id == "5":
        cols.append("保修期")
    cols = [c for c in cols if c in inv.columns]

    print(f"库存 {len(inv)} 件：")
    print_table(inv, cols, warn_rows)

    # 标记已售
    if input("\n标记为已售？(y/n)：").strip().lower() == "y":
        _mark_sold(inv)


def _mark_sold(candidates: pd.DataFrame) -> None:
    cat = CURRENT
    display = candidates.head(20).copy()
    display.insert(0, "序号", range(1, len(display) + 1))
    show = [c for c in ["序号", cat["brand_col"], cat["platform_col"], cat["order_col"]] if c in display.columns or c == "序号"]
    print_table(display, show)

    try:
        idx = int(input("序号（0取消）：").strip()) - 1
        if idx < 0:
            return
        real = candidates.index[idx]
    except (ValueError, IndexError):
        print("无效序号。")
        return

    df = load_data(cat)
    df.loc[real, cat["status_col"]] = cat["sold"][0]
    df.loc[real, cat["sell_col"]] = datetime.now().strftime("%Y-%m-%d")
    save_data(cat, df)
    print("✓ 已标记为已售。")


# ══════════════════════════════════════════
#  库存总览（实时计算，不额外存储）
# ══════════════════════════════════════════

def _inv_name(cat_id: str, row: pd.Series) -> str:
    """统一取库存商品名称/货号（相纸用 品牌+型号）"""
    cat = CATEGORIES[cat_id]
    col = cat.get("inv_name_col", "")
    name = _clean(row.get(col, "")) if col else ""
    if cat_id == "3":  # 相纸：品牌 + 型号
        brand = _clean(row.get("品牌"))
        name = f"{brand} {name}".strip() if brand and name else (brand or name)
    return name or "（无名称）"


def _inv_qty(cat_id: str, row: pd.Series) -> int:
    """库存数量：相纸用 库存数量 列，其他品类一行算 1 件"""
    cat = CATEGORIES[cat_id]
    qcol = cat.get("inv_qty_col", "")
    if qcol and qcol in row.index:
        return max(int(_num(row.get(qcol), 1)), 0)
    return 1


def _inv_unit(cat_id: str, row: pd.Series) -> float:
    """单价（按进价/成本估算库存价值）"""
    cat = CATEGORIES[cat_id]
    return round(_num(row.get(cat.get("inv_cost_col", "进价"))), 2)


def _all_unsold_items() -> list[dict]:
    """收集所有品类的未售出商品（库存总览/选择商品共用）"""
    items = []
    for cat_id, cat in CATEGORIES.items():
        df = load_data(cat)
        if df.empty:
            continue
        inv = df[df[cat["status_col"]].isin(cat["unsold"])]
        for _, r in inv.iterrows():
            items.append({
                "品类": cat["name"],
                "商品名称": _inv_name(cat_id, r),
                "品牌": _clean(r.get(cat["brand_col"], "")),
                "平台": _clean(r.get(cat["platform_col"], "")),
                "数量": _inv_qty(cat_id, r),
                "单价": _inv_unit(cat_id, r),
            })
    return items


def inventory_overview() -> None:
    """库存总览：全部未售商品明细 + 底部汇总 + 按品类/品牌/平台分组"""
    print("\n--- 库存总览（所有品类未售出商品）---")
    items = _all_unsold_items()
    if not items:
        print("  当前无任何库存。")
        return
    ov = pd.DataFrame(items)
    ov["品牌"] = ov["品牌"].replace("", "（未填）")
    ov["平台"] = ov["平台"].replace("", "（未填）")
    ov["总价值"] = (ov["数量"] * ov["单价"]).round(2)
    print_table(ov, ["品类", "商品名称", "品牌", "平台", "数量", "单价", "总价值"])
    total_qty = int(ov["数量"].sum())
    total_val = round(ov["总价值"].sum(), 2)
    print(f"\n  汇总：总库存数量 {total_qty} 件 | 总库存价值 {total_val:.2f} 元")

    while True:
        print("\n  0.返回  1.按品类分组  2.按品牌分组  3.按平台分组")
        c = input("选择：").strip()
        if c == "0":
            return
        key = {"1": "品类", "2": "品牌", "3": "平台"}.get(c)
        if not key:
            print("  无效选项。")
            continue
        grp = (ov.groupby(key, dropna=False)
               .agg(数量=("数量", "sum"), 总价值=("总价值", "sum"))
               .round(2).sort_values("总价值", ascending=False)
               .reset_index())
        print(f"\n【按{key}分组统计】")
        print_table(grp, [key, "数量", "总价值"])
        print(f"  合计：{grp['数量'].sum():.0f} 件 | {grp['总价值'].sum():.2f} 元")


def filter_by_time() -> None:
    print(f"\n--- 时间筛选 [{CURRENT['name']}] ---")
    df = load_data(CURRENT)
    if df.empty:
        print("暂无记录。")
        return
    cat = CURRENT
    print("  1.某月下单  2.某月售出  3.时段利润  0.返回")
    c = input("选择：").strip()
    if c == "1":
        y, m = read_year_month()
        t = to_dt(df[cat["order_col"]])
        r = df[(t.dt.year == y) & (t.dt.month == m)]
        print(f"{y}年{m}月下单 {len(r)} 条：")
        print_table(r.head(30))
    elif c == "2":
        y, m = read_year_month()
        t = to_dt(df[cat["sell_col"]])
        r = df[df[cat["status_col"]].isin(cat["sold"]) & (t.dt.year == y) & (t.dt.month == m)]
        print(f"{y}年{m}月售出 {len(r)} 条：")
        print_table(r.head(30))
    elif c == "3":
        s, e = read_date_range()
        t = to_dt(df[cat["sell_col"]])
        r = df[df[cat["status_col"]].isin(cat["sold"]) & (t >= s) & (t <= e)]
        print(f"{s.date()}~{e.date()} 利润汇总：")
        if r.empty:
            print("  无数据。")
        else:
            print(f"  件数：{len(r)} | 利润：{r[cat['profit_col']].sum():.2f} | 净利润：{r[cat['net_col']].sum():.2f}")


def turnover_analysis() -> None:
    print(f"\n--- 周转分析 [{CURRENT['name']}] ---")
    cat = CURRENT
    df = load_data(cat)
    sold = df[df[cat["status_col"]].isin(cat["sold"])].copy()
    if sold.empty:
        print("暂无已售记录。")
        return
    ot, st = to_dt(sold[cat["order_col"]]), to_dt(sold[cat["sell_col"]])
    valid = ot.notna() & st.notna()
    sold = sold[valid].copy()
    if sold.empty:
        print("缺少日期信息。")
        return
    sold["周转天数"] = (st[valid] - ot[valid]).dt.days
    cols = [cat["brand_col"], cat["order_col"], cat["sell_col"], "周转天数", cat["net_col"]]
    cols = [c for c in cols if c in sold.columns]
    print_table(sold, cols)
    print(f"\n  平均 {sold['周转天数'].mean():.1f} 天 | 最快 {sold['周转天数'].min()} | 最慢 {sold['周转天数'].max()}")


def export_data() -> None:
    print(f"\n--- 数据导出 [{CURRENT['name']}] ---")
    df = load_data(CURRENT)
    if df.empty:
        print("暂无记录。")
        return
    cat = CURRENT
    print("  1.按下单  2.按售出  3.全部")
    c = input("选择：").strip()
    prefix = cat["file"].replace(".xlsx", "")
    if c == "3":
        fn = f"{prefix}_export_{datetime.now():%Y%m%d}.xlsx"
        df.to_excel(fn, index=False)
    elif c in ("1", "2"):
        s, e = read_date_range()
        col = cat["order_col"] if c == "1" else cat["sell_col"]
        t = to_dt(df[col])
        r = df[(t >= s) & (t <= e)]
        fn = f"{prefix}_export_{s:%Y%m%d}_{e:%Y%m%d}.xlsx"
        r.to_excel(fn, index=False)
        df = r
    else:
        print("无效。")
        return
    print(f"✓ 导出 {len(df)} 条 → {fn}")


def delete_record() -> None:
    print(f"\n--- 删除记录 [{CURRENT['name']}] ---")
    cat = CURRENT
    df = load_data(cat)
    if df.empty:
        print("暂无记录。")
        return
    show = df[[cat["brand_col"], cat["platform_col"], cat["status_col"]]].head(30).copy()
    show.insert(0, "序号", range(1, len(show) + 1))
    print_table(show, list(show.columns))

    v = input("删除序号（0取消，逗号分隔）：").strip()
    if v == "0":
        return
    try:
        indices = [int(x.strip()) - 1 for x in v.split(",")]
        if not all(0 <= i < len(df) for i in indices):
            raise ValueError
    except ValueError:
        print("无效序号。")
        return
    if input("确认删除？(y/n)：").strip().lower() != "y":
        return
    df = df.drop([df.index[i] for i in sorted(set(indices), reverse=True)]).reset_index(drop=True)
    save_data(cat, df)
    print(f"✓ 已删除 {len(indices)} 条。")


# ══════════════════════════════════════════
#  货品观察（得物搬砖选品）
#  数据存 dewu_watch.xlsx，图片复制到 watch_images/
# ══════════════════════════════════════════

def load_watch() -> pd.DataFrame:
    """加载观察货品数据，自动补全缺失列"""
    if os.path.exists(WATCH_FILE):
        df = pd.read_excel(WATCH_FILE)
        for c in WATCH_COLUMNS:
            if c not in df.columns:
                df[c] = ""
        df = df[WATCH_COLUMNS]
        for c in WATCH_COLUMNS:
            if c != "推荐下单价格" and df[c].dtype.kind not in "OUS":
                df[c] = df[c].astype(object)
        return df
    return pd.DataFrame(columns=WATCH_COLUMNS)


def save_watch(df: pd.DataFrame) -> None:
    df.to_excel(WATCH_FILE, index=False)
    print(f"  已保存 → {WATCH_FILE}")


def _safe_filename(text: str) -> str:
    """把文本转成可用于文件名的安全字符"""
    text = str(text or "").strip()
    for ch in '\\/:*?"<>|':
        text = text.replace(ch, "_")
    return text or "货品"


def store_watch_image(path: str, base: str = "货品") -> str:
    """保存商品图片：本地文件复制到 watch_images/，网址原样记录"""
    path = (path or "").strip().strip('"').strip("'")
    if not path:
        return ""
    if path.lower().startswith(("http://", "https://")):
        return path
    if not os.path.exists(path):
        print(f"{YELLOW}⚠ 找不到本地图片：{path}，将原样记录该路径{RESET}")
        return path.replace("\\", "/")
    os.makedirs(WATCH_IMAGE_DIR, exist_ok=True)
    ext = os.path.splitext(path)[1].lower() or ".jpg"
    base = _safe_filename(base)
    dst = os.path.join(WATCH_IMAGE_DIR, f"{base}{ext}")
    n = 1
    while os.path.exists(dst):
        dst = os.path.join(WATCH_IMAGE_DIR, f"{base}_{n}{ext}")
        n += 1
    try:
        shutil.copy2(path, dst)
        rel = os.path.relpath(dst).replace("\\", "/")
        print(f"  ✓ 图片已存入 {rel}")
        return rel
    except OSError as e:
        print(f"{YELLOW}⚠ 复制图片失败：{e}，将原样记录路径{RESET}")
        return path.replace("\\", "/")


def _sort_watch_by_date(df: pd.DataFrame) -> pd.DataFrame:
    """按推荐下单日期排序，无日期的排在最后"""
    df = df.copy()
    dt = to_dt(df["推荐下单日期"])
    df["__wdt"] = dt.fillna(pd.Timestamp.max)
    df = df.sort_values("__wdt").drop(columns="__wdt")
    return df


def _watch_display(df: pd.DataFrame) -> pd.DataFrame:
    """带序号的显示表，空值显示为空字符串"""
    show = df.reset_index(drop=True).copy()
    for c in show.columns:
        show[c] = show[c].map(lambda v: _clean(v))
    show.insert(0, "序号", range(1, len(show) + 1))
    return show


def _watch_choose(df: pd.DataFrame) -> int | None:
    """显示列表并让用户选择一行，返回对应 df 索引（取消返回 None）"""
    show = _watch_display(df)
    cols = ["序号", "品牌名", "商品全称", "种类", "货号", "推荐颜色", "推荐码数",
            "推荐下单价格", "推荐下单日期", "状态"]
    print_table(show, [c for c in cols if c in show.columns])
    try:
        n = int(input("输入序号（0取消）：").strip())
    except ValueError:
        return None
    if n == 0:
        return None
    if not 1 <= n <= len(show):
        print("  序号超出范围。")
        return None
    return df.index[n - 1]


def _open_watch_image(img: str) -> None:
    """打开商品图片：本地路径用系统看图工具，网址用浏览器"""
    img = _clean(img)
    if not img:
        print("  该货品没有图片。")
        return
    if img.lower().startswith(("http://", "https://")):
        import webbrowser
        webbrowser.open(img)
        print("  已用浏览器打开图片链接。")
        return
    full = os.path.abspath(img.replace("/", os.sep))
    if not os.path.exists(full):
        print(f"{YELLOW}⚠ 图片不存在：{full}{RESET}")
        return
    try:
        os.startfile(full)
    except AttributeError:
        import webbrowser
        webbrowser.open("file://" + full.replace("\\", "/"))
    print(f"  已打开：{full}")


_WATCH_FIELDS = [
    ("品牌名", "text"), ("商品全称", "text"), ("种类", "text"), ("货号", "text"),
    ("推荐颜色", "text"), ("推荐码数", "text"), ("推荐下单价格", "float"),
    ("推荐下单日期", "date"), ("商品图片", "image"), ("状态", "status"), ("备注", "text"),
]
_WATCH_PROMPTS = {
    "品牌名": "品牌名",
    "商品全称": "商品全称",
    "种类": "种类（衣服/背包/鞋子等）",
    "货号": "货号",
    "推荐颜色": "推荐颜色",
    "推荐码数": "推荐码数（如 M / 42.5）",
    "推荐下单价格": "推荐下单价格",
    "推荐下单日期": "推荐下单日期（如 2026-08-15）",
    "商品图片": "商品图片（本地路径或网址，回车跳过）",
    "状态": "状态",
    "备注": "备注",
}


def load_watch_draft() -> dict:
    """读取上次未完成的输入草稿"""
    if os.path.exists(WATCH_DRAFT_FILE):
        try:
            with open(WATCH_DRAFT_FILE, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return {k: ("" if data.get(k) is None else data.get(k)) for k in WATCH_COLUMNS}
        except (ValueError, OSError):
            pass
    return {}


def save_watch_draft(row: dict) -> None:
    with open(WATCH_DRAFT_FILE, "w", encoding="utf-8") as f:
        json.dump(row, f, ensure_ascii=False, indent=2)


def delete_watch_draft() -> None:
    if os.path.exists(WATCH_DRAFT_FILE):
        os.remove(WATCH_DRAFT_FILE)


def add_watch_product() -> None:
    """添加观察货品（得物搬砖选品），任意环节可退出并保存草稿"""
    print("\n--- 添加观察货品 [得物搬砖] ---")
    draft = load_watch_draft()
    row: dict = {}
    if draft and any(_clean(v) for v in draft.values()):
        print(f"  {YELLOW}检测到上次未完成的输入草稿{RESET}")
        print("  1.恢复草稿  2.放弃草稿重新输入  0.取消添加")
        c = input("选择：").strip()
        if c == "0":
            return
        if c == "1":
            row = dict(draft)
            print("  已恢复草稿：直接回车保留原值，随时输入 退出 或 q 可退出。")
        elif c == "2":
            delete_watch_draft()
            print("  已放弃旧草稿。")
        else:
            print("  无效选项。")
            return
    elif draft:
        delete_watch_draft()

    global _EXIT_ENABLED
    _EXIT_ENABLED = True
    try:
        i = 0
        while i < len(_WATCH_FIELDS):
            f, kind = _WATCH_FIELDS[i]
            cur = _clean(row.get(f))
            try:
                if kind == "text":
                    row[f] = read_str(_WATCH_PROMPTS[f], default=cur,
                                      required=f in ("品牌名", "种类"))
                elif kind == "float":
                    row[f] = read_float(_WATCH_PROMPTS[f] + "：",
                                        allow_empty=bool(cur), default=_num(cur))
                elif kind == "date":
                    d = read_date(_WATCH_PROMPTS[f] + "：",
                                  allow_empty=True, default=cur)
                    row[f] = d[:10] if len(d) > 10 else d
                elif kind == "image":
                    v = read_str(_WATCH_PROMPTS[f], default=cur)
                    if v == "清空":
                        row[f] = ""
                    elif v:
                        base = f"{_safe_filename(row.get('品牌名'))}_{_safe_filename(row.get('货号'))}"
                        row[f] = store_watch_image(v, base)
                elif kind == "status":
                    print(f"  1={WATCH_STATUSES[0]}  2={WATCH_STATUSES[1]}  3={WATCH_STATUSES[2]}"
                          f"（当前：{cur or WATCH_STATUSES[0]}，回车保持）")
                    v = read_str(_WATCH_PROMPTS[f], default="")
                    if v in ("1", "2", "3"):
                        row[f] = WATCH_STATUSES[int(v) - 1]
                    elif not row.get("状态"):
                        row[f] = WATCH_STATUSES[0]
                i += 1
            except DraftExit:
                while True:
                    c = input("\n已退出填写。请选择：1.保存草稿  2.不保存退出  0.继续填写：").strip()
                    if c == "1":
                        save_watch_draft(row)
                        print("  ✓ 草稿已保存，下次进入【添加货品】可选择恢复。")
                        return
                    if c == "2":
                        delete_watch_draft()
                        print("  已放弃本次输入。")
                        return
                    if c == "0":
                        print("  继续填写：")
                        break
                    print("  无效选项。")

        # 全部字段填写完成
        delete_watch_draft()
        df = load_watch()
        df = pd.concat([df, pd.DataFrame([row], columns=WATCH_COLUMNS)], ignore_index=True)
        save_watch(df)
        print(f"\n✓ 已添加：{row['品牌名']} {row['种类']} {row['货号'] or ''} | "
              f"推荐价 {row['推荐下单价格']} 元 | {row['推荐下单日期'] or '日期未定'}")
    finally:
        _EXIT_ENABLED = False


def view_watch() -> None:
    """查看/筛选观察货品：按品牌、种类、推荐下单日期"""
    print("\n--- 观察货品列表 [得物搬砖] ---")
    while True:
        df = load_watch()
        if df.empty:
            print("  暂无货品，请先添加。")
            return
        print("\n  筛选方式：1.按品牌  2.按种类  3.按推荐下单日期（月）  4.全部显示  0.返回")
        c = input("选择：").strip()
        if c == "0":
            return
        if c == "1":
            v = input("品牌名（可模糊）：").strip()
            if not v:
                continue
            df = df[df["品牌名"].astype(str).str.contains(v, case=False, na=False)]
        elif c == "2":
            v = input("种类（如 衣服/背包，可模糊）：").strip()
            if not v:
                continue
            df = df[df["种类"].astype(str).str.contains(v, case=False, na=False)]
        elif c == "3":
            y, m = read_year_month()
            t = to_dt(df["推荐下单日期"])
            df = df[(t.dt.year == y) & (t.dt.month == m)]
        elif c != "4":
            print("  无效选项。")
            continue
        df = _sort_watch_by_date(df)
        if df.empty:
            print("  筛选后无数据。")
            continue
        print(f"共 {len(df)} 条：")
        pos = _watch_choose(df)
        if pos is None:
            continue
        _open_watch_image(df.loc[pos, "商品图片"])


def edit_watch() -> None:
    """修改观察货品的任意字段"""
    print("\n--- 修改观察货品 [得物搬砖] ---")
    df = load_watch()
    if df.empty:
        print("  暂无货品。")
        return
    df = _sort_watch_by_date(df)
    pos = _watch_choose(df)
    if pos is None:
        return
    row = df.loc[pos].copy()
    original = row.copy()
    fields = ["品牌名", "商品全称", "种类", "货号", "推荐颜色", "推荐码数",
              "推荐下单价格", "推荐下单日期", "状态", "商品图片", "备注"]
    while True:
        print(f"\n--- 修改货品（当前值）---")
        for i, f in enumerate(fields, 1):
            print(f"  {i}.{f}：{_clean(row.get(f))}")
        print("  0.保存退出")
        c = input("选择：").strip()
        if c == "0":
            break
        try:
            fi = int(c) - 1
        except ValueError:
            print("  无效选项。")
            continue
        if not 0 <= fi < len(fields):
            print("  无效选项。")
            continue
        f = fields[fi]
        if f == "推荐下单价格":
            row[f] = read_float("新推荐下单价格（回车保持）：", allow_empty=True, default=_num(row.get(f)))
        elif f == "推荐下单日期":
            v = input(f"新推荐下单日期（回车保持 {_clean(row.get(f)) or '空'}，输入 清空 清除）：").strip()
            if v == "清空":
                row[f] = ""
            elif v:
                if not parse_datetime(v):
                    print("  日期格式无效。")
                else:
                    row[f] = v[:10] if len(v) > 10 else v
        elif f == "状态":
            print(f"  1={WATCH_STATUSES[0]}  2={WATCH_STATUSES[1]}  3={WATCH_STATUSES[2]}")
            v = input("新状态（1/2/3）：").strip()
            new = {"1": WATCH_STATUSES[0], "2": WATCH_STATUSES[1], "3": WATCH_STATUSES[2]}.get(v)
            if new:
                row[f] = new
        elif f == "商品图片":
            v = input("新图片（本地路径或网址，回车保持不变）：").strip()
            if v:
                base = f"{_safe_filename(row.get('品牌名'))}_{_safe_filename(row.get('货号'))}"
                row[f] = store_watch_image(v, base)
        else:
            row[f] = read_str(f"新{f}", default=_clean(row.get(f)))
    if not row.equals(original):
        df.loc[pos] = row
        save_watch(df)
        print("✓ 货品已更新。")
    else:
        print("  未做修改。")


def delete_watch() -> None:
    """删除观察货品"""
    print("\n--- 删除观察货品 [得物搬砖] ---")
    df = load_watch()
    if df.empty:
        print("  暂无货品。")
        return
    pos = _watch_choose(_sort_watch_by_date(df))
    if pos is None:
        return
    if input("确认删除该货品？(y/n)：").strip().lower() != "y":
        return
    df = df.drop([pos]).reset_index(drop=True)
    save_watch(df)
    print("✓ 已删除。")


def check_today_watch() -> None:
    """启动时提示：今日及已过推荐下单日的观察货品（状态=观察中）"""
    df = load_watch()
    if df.empty:
        return
    t = to_dt(df["推荐下单日期"])
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    due = df[(t.notna()) & (t <= today) & (df["状态"] == WATCH_STATUSES[0])]
    if due.empty:
        return
    due = _sort_watch_by_date(due)
    print(f"\n{RED}⚠ 今日及之前为推荐下单日的观察货品 {len(due)} 件（注意下单）{RESET}")
    show = _watch_display(due)
    cols = ["序号", "品牌名", "商品全称", "种类", "货号", "推荐颜色", "推荐码数",
            "推荐下单价格", "推荐下单日期"]
    print_table(show, [c for c in cols if c in show.columns])


_WATCH_HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>得物搬砖 · 货品观察</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: "Microsoft YaHei", "PingFang SC", sans-serif; background: #f3f4f6; color: #1f2937; }
  .top { position: sticky; top: 0; z-index: 10; background: #fff; border-bottom: 1px solid #e5e7eb; padding: 12px 20px 14px; box-shadow: 0 1px 3px rgba(0,0,0,.05); }
  h1 { font-size: 18px; }
  .sub { color: #6b7280; font-size: 12px; margin-top: 2px; }
  .filters { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 10px; align-items: center; }
  select, input[type=text], button { padding: 6px 10px; border: 1px solid #d1d5db; border-radius: 6px; font-size: 13px; background: #fff; }
  button { cursor: pointer; background: #111827; color: #fff; border-color: #111827; }
  #count { margin-left: auto; color: #6b7280; font-size: 13px; }
  .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(230px, 1fr)); gap: 16px; padding: 20px; }
  .card { background: #fff; border-radius: 10px; overflow: hidden; border: 1px solid #e5e7eb; box-shadow: 0 1px 2px rgba(0,0,0,.04); transition: transform .12s; }
  .card:hover { transform: translateY(-2px); box-shadow: 0 4px 12px rgba(0,0,0,.08); }
  .card.overdue { border-color: #ef4444; }
  .card.today { border-color: #f59e0b; }
  .thumb { width: 100%; aspect-ratio: 4 / 3; background: #f9fafb; display: flex; align-items: center; justify-content: center; overflow: hidden; cursor: zoom-in; }
  .thumb img { width: 100%; height: 100%; object-fit: cover; display: block; }
  .placeholder { color: #9ca3af; font-size: 13px; }
  .body { padding: 12px; }
  .head { display: flex; justify-content: space-between; align-items: center; gap: 8px; }
  .brand { font-size: 16px; font-weight: 700; }
  .badge { font-size: 11px; padding: 2px 8px; border-radius: 999px; white-space: nowrap; }
  .st-观察中 { background: #eff6ff; color: #2563eb; }
  .st-已下单 { background: #ecfdf5; color: #059669; }
  .st-已放弃 { background: #f3f4f6; color: #6b7280; }
  .fullname { font-size: 13px; color: #374151; margin-top: 6px; line-height: 1.4; }
  .cat { color: #6b7280; font-size: 12px; margin-top: 6px; }
  .fields { margin-top: 8px; font-size: 13px; line-height: 1.7; }
  .fields div { display: flex; }
  .fields .k { color: #9ca3af; width: 56px; flex: none; }
  .price { color: #dc2626; font-weight: 700; }
  .date { margin-top: 8px; font-size: 12px; }
  .date.overdue { color: #dc2626; font-weight: 700; }
  .date.today { color: #d97706; font-weight: 700; }
  .note { margin-top: 6px; font-size: 12px; color: #6b7280; border-top: 1px dashed #e5e7eb; padding-top: 6px; }
  .empty { text-align: center; color: #9ca3af; padding: 60px 20px; font-size: 14px; }
  @media (max-width: 600px) { .grid { grid-template-columns: 1fr 1fr; gap: 10px; padding: 12px; } }
</style>
</head>
<body>
<div class="top">
  <h1>得物搬砖 · 货品观察</h1>
  <div class="sub">点击图片可查看大图；按品牌 / 种类 / 推荐下单日期筛选</div>
  <div class="filters">
    <select id="fBrand"><option value="">全部品牌</option></select>
    <select id="fCat"><option value="">全部种类</option></select>
    <select id="fMonth"><option value="">全部月份</option></select>
    <select id="fStatus"><option value="">全部状态</option></select>
    <input type="text" id="fSearch" placeholder="搜货号 / 颜色 / 码数…">
    <button onclick="resetFilters()">重置</button>
    <span id="count"></span>
  </div>
</div>
<div id="grid" class="grid"></div>
<script>
const DATA = __DATA__;
const today = new Date(); today.setHours(0,0,0,0);
function esc(s){ return String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c])); }
function d10(s){ return s ? String(s).slice(0,10) : ""; }
function mkey(s){ const d = d10(s); return d ? d.slice(0,7) : ""; }
function dcls(s){
  const d = d10(s); if(!d) return {cls:"", label:"推荐日期未定"};
  const t = new Date(d + "T00:00:00");
  if (t.getTime() === today.getTime()) return {cls:"today", label:"今天下单"};
  if (t < today) return {cls:"overdue", label:"已过推荐日 " + d};
  return {cls:"", label:d};
}
function uniq(arr){ return [...new Set(arr.filter(Boolean))].sort(); }
function imgFail(el){ el.outerHTML = '<div class=placeholder>图片缺失</div>'; }
const brands = uniq(DATA.map(r=>r.品牌名));
const cats = uniq(DATA.map(r=>r.种类));
const months = uniq(DATA.map(r=>mkey(r.推荐下单日期)));
const statuses = uniq(DATA.map(r=>r.状态));
function fill(id, arr, label){
  const sel = document.getElementById(id);
  sel.innerHTML = '<option value="">' + label + '</option>' + arr.map(v => '<option value="' + esc(v) + '">' + esc(v) + '</option>').join("");
}
fill("fBrand", brands, "全部品牌");
fill("fCat", cats, "全部种类");
fill("fMonth", months, "全部月份");
fill("fStatus", statuses, "全部状态");
function matches(r){
  const b = document.getElementById("fBrand").value;
  const c = document.getElementById("fCat").value;
  const m = document.getElementById("fMonth").value;
  const s = document.getElementById("fStatus").value;
  const q = document.getElementById("fSearch").value.trim().toLowerCase();
  if (b && r.品牌名 !== b) return false;
  if (c && r.种类 !== c) return false;
  if (m && mkey(r.推荐下单日期) !== m) return false;
  if (s && r.状态 !== s) return false;
  if (q) {
    const hay = [r.品牌名, r.商品全称, r.种类, r.货号, r.推荐颜色, r.推荐码数, r.备注].join(" ").toLowerCase();
    if (!hay.includes(q)) return false;
  }
  return true;
}
function cardHtml(r){
  const st = r.状态 || "观察中";
  const dc = dcls(r.推荐下单日期);
  const img = r.商品图片;
  let media;
  if (img) {
    media = '<a class="thumb" href="' + esc(img) + '" target="_blank" title="点击查看大图"><img src="' + esc(img) + '" loading="lazy" onerror="imgFail(this)"></a>';
  } else {
    media = '<div class="thumb"><div class="placeholder">无图片</div></div>';
  }
  return '<div class="card ' + dc.cls + '">' + media +
    '<div class="body"><div class="head"><span class="brand">' + esc(r.品牌名 || "（未填品牌）") + '</span>' +
    '<span class="badge st-' + esc(st) + '">' + esc(st) + '</span></div>' +
    (r.商品全称 ? '<div class="fullname">' + esc(r.商品全称) + '</div>' : "") +
    '<div class="cat">' + esc(r.种类 || "种类未填") + (r.货号 ? ' · ' + esc(r.货号) : "") + '</div>' +
    '<div class="fields">' +
    (r.推荐颜色 ? '<div><span class="k">颜色</span><span>' + esc(r.推荐颜色) + '</span></div>' : "") +
    (r.推荐码数 ? '<div><span class="k">码数</span><span>' + esc(r.推荐码数) + '</span></div>' : "") +
    (r.推荐下单价格 !== "" && r.推荐下单价格 != null ? '<div><span class="k">下单价</span><span class="price">¥' + esc(r.推荐下单价格) + '</span></div>' : "") +
    '</div>' +
    '<div class="date ' + dc.cls + '">' + dc.label + '</div>' +
    (r.备注 ? '<div class="note">' + esc(r.备注) + '</div>' : "") +
    '</div></div>';
}
function render(){
  const list = DATA.filter(matches).slice().sort((a,b)=>{
    const da = d10(a.推荐下单日期), db = d10(b.推荐下单日期);
    if (!da && !db) return 0;
    if (!da) return 1;
    if (!db) return -1;
    return da < db ? -1 : da > db ? 1 : 0;
  });
  document.getElementById("count").textContent = "共 " + list.length + " 件";
  const grid = document.getElementById("grid");
  grid.innerHTML = list.length ? list.map(cardHtml).join("") : '<div class="empty">没有符合条件的货品</div>';
}
document.querySelectorAll(".filters select, #fSearch").forEach(el => el.addEventListener("input", render));
function resetFilters(){ document.querySelectorAll(".filters select").forEach(s=>s.value=""); document.getElementById("fSearch").value=""; render(); }
render();
</script>
</body>
</html>
"""


def generate_watch_html() -> str:
    """生成观察货品 HTML 看图页面（支持按品牌/种类/月份/状态筛选）"""
    df = load_watch()
    rows = []
    for _, r in df.iterrows():
        rows.append({
            "品牌名": _clean(r.get("品牌名")),
            "商品全称": _clean(r.get("商品全称")),
            "种类": _clean(r.get("种类")),
            "货号": _clean(r.get("货号")),
            "推荐颜色": _clean(r.get("推荐颜色")),
            "推荐码数": _clean(r.get("推荐码数")),
            "推荐下单价格": _clean(r.get("推荐下单价格")),
            "推荐下单日期": _clean(r.get("推荐下单日期")),
            "商品图片": _clean(r.get("商品图片")),
            "状态": _clean(r.get("状态")) or WATCH_STATUSES[0],
            "备注": _clean(r.get("备注")),
        })
    html_path = os.path.abspath("货品观察.html")
    data_json = json.dumps(rows, ensure_ascii=False).replace("</", "<\\/")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(_WATCH_HTML_TEMPLATE.replace("__DATA__", data_json))
    return html_path


def open_watch_html(path: str | None = None) -> None:
    """生成并在浏览器打开看图页面"""
    path = path or generate_watch_html()
    try:
        os.startfile(path)
    except AttributeError:
        import webbrowser
        webbrowser.open("file://" + path.replace("\\", "/"))
    print(f"  已打开看图页面：{path}")


def watch_menu() -> None:
    """货品观察主菜单（得物商品页面内）"""
    while True:
        print(f"\n{'─' * 44}")
        print("  【货品观察 · 得物搬砖选品】")
        print(f"{'─' * 44}")
        print("  1.添加货品  2.查看/筛选货品  3.修改货品")
        print("  4.删除货品  5.打开看图页面  0.返回")
        c = input("选择（0-5）：").strip()
        if c == "0":
            return
        elif c == "1":
            add_watch_product()
        elif c == "2":
            view_watch()
        elif c == "3":
            edit_watch()
        elif c == "4":
            delete_watch()
        elif c == "5":
            open_watch_html()
        else:
            print("  无效选项。")


# ══════════════════════════════════════════
#  提醒管理（数据存 reminders.xlsx）
# ══════════════════════════════════════════

def load_reminders() -> pd.DataFrame:
    """加载提醒数据，自动补全缺失列"""
    if os.path.exists(REMINDER_FILE):
        df = pd.read_excel(REMINDER_FILE)
        for c in REMINDER_COLUMNS:
            if c not in df.columns:
                df[c] = ""
        df = df[REMINDER_COLUMNS]
        # 文本列统一为 object，避免空列被读成 float 后写回字符串报错
        for c in REMINDER_COLUMNS:
            if c != "提醒ID" and df[c].dtype.kind not in "OUS":
                df[c] = df[c].astype(object)
        return df
    return pd.DataFrame(columns=REMINDER_COLUMNS)


def save_reminders(df: pd.DataFrame) -> None:
    df.to_excel(REMINDER_FILE, index=False)
    print(f"  已保存 → {REMINDER_FILE}")


def _parse_id_list(text: str) -> list[int]:
    """解析逗号分隔的 ID 列表"""
    ids = []
    for x in str(text).replace("，", ",").split(","):
        x = x.strip()
        if x.isdigit() and int(x) > 0:
            ids.append(int(x))
    return ids


def _mark_reminders_done(df: pd.DataFrame, ids: list[int]) -> list[int]:
    """把指定提醒标记为已完成，返回实际处理的 ID 列表"""
    id_set = set(df["提醒ID"].astype(int))
    done = [i for i in ids if i in id_set]
    if not done:
        return []
    mask = df["提醒ID"].astype(int).isin(done)
    df.loc[mask, "状态"] = "已完成"
    df.loc[mask, "完成时间"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    save_reminders(df)
    return done


def check_due_reminders() -> None:
    """启动时检查到期/过期提醒：高亮显示，处理后可标记已完成"""
    df = load_reminders()
    if df.empty:
        return
    today = datetime.now().date()
    due_idx = [
        idx for idx, r in df.iterrows()
        if r["状态"] == "待处理"
        and parse_datetime(r["提醒时间"]) is not None
        and parse_datetime(r["提醒时间"]).date() <= today
    ]
    if not due_idx:
        return
    due = df.loc[due_idx].reset_index(drop=True)
    print(f"\n{RED}⚠ 今日到期/过期提醒 {len(due)} 条（处理后可标记完成）{RESET}")
    print_table(due, ["提醒ID", "品类", "商品名称", "提醒时间", "提醒类型", "提醒内容"])
    v = input("输入要标记为已完成的提醒ID（0跳过，逗号分隔）：").strip()
    ids = _parse_id_list(v)
    if ids:
        done = _mark_reminders_done(load_reminders(), ids)
        if done:
            print(f"✓ 已标记 {len(done)} 条提醒为已完成。")


def reminder_menu() -> None:
    """提醒管理主菜单"""
    while True:
        print(f"\n{'─' * 44}")
        print("  【提醒管理】")
        print(f"{'─' * 44}")
        print("  1.添加提醒  2.查看提醒  3.标记完成")
        print("  4.修改提醒  5.删除提醒  0.返回")
        c = input("选择（0-5）：").strip()
        if c == "0":
            return
        elif c == "1":
            add_reminder()
        elif c == "2":
            view_reminders()
        elif c == "3":
            mark_reminders_menu()
        elif c == "4":
            edit_reminder()
        elif c == "5":
            delete_reminder()
        else:
            print("  无效选项。")


def add_reminder() -> None:
    """添加提醒：从库存中选择商品，设置时间/类型/内容"""
    print("\n--- 添加提醒 ---")
    items = _all_unsold_items()
    if not items:
        print("  当前无库存商品可选，请先添加记录。")
        return
    for i, it in enumerate(items, 1):
        print(f"  {i}. 【{it['品类']}】{it['商品名称']}（{it['品牌'] or '无品牌'} / {it['平台'] or '无平台'}）")
    try:
        pick = int(input("选择商品序号（0取消）：").strip())
    except ValueError:
        print("  无效序号。")
        return
    if pick == 0:
        return
    if not 1 <= pick <= len(items):
        print("  序号超出范围。")
        return
    item = items[pick - 1]

    rt = input("提醒时间（如 2026-08-15）：").strip()
    if not parse_datetime(rt):
        print("  日期格式无效。")
        return
    print("  1.卖出  2.退货  3.检查")
    t = input("提醒类型（1/2/3）：").strip()
    if t not in ("1", "2", "3"):
        print("  无效类型。")
        return
    content = read_str("提醒内容", default="")

    df = load_reminders()
    new_id = 1
    if not df.empty and pd.notna(df["提醒ID"].max()):
        new_id = int(df["提醒ID"].max()) + 1
    row = {
        "提醒ID": new_id,
        "品类": item["品类"],
        "商品名称": item["商品名称"],
        "提醒时间": rt[:10] if len(rt) > 10 else rt,
        "提醒类型": REMINDER_TYPES[int(t) - 1],
        "提醒内容": content,
        "状态": "待处理",
        "创建时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "完成时间": "",
    }
    df = pd.concat([df, pd.DataFrame([row], columns=REMINDER_COLUMNS)], ignore_index=True)
    save_reminders(df)
    print(f"\n✓ 提醒已添加：{row['提醒时间']} {row['提醒类型']} {row['商品名称']}")


def view_reminders() -> None:
    """查看提醒：按提醒时间排序，到期/过期未处理标红"""
    print("\n--- 查看提醒 ---")
    df = load_reminders()
    if df.empty:
        print("  暂无提醒。")
        return
    df = df.sort_values(["提醒时间", "提醒ID"], kind="stable").reset_index(drop=True)
    today = datetime.now().date()
    warn_rows = {
        i for i, r in df.iterrows()
        if r["状态"] == "待处理"
        and parse_datetime(r["提醒时间"]) is not None
        and parse_datetime(r["提醒时间"]).date() <= today
    }
    print_table(df, REMINDER_COLUMNS, warn_rows)
    print("  （红色 = 今日到期/已过期，待处理）")


def mark_reminders_menu() -> None:
    """标记提醒为已完成"""
    df = load_reminders()
    if df.empty:
        print("  暂无提醒。")
        return
    pending = df[df["状态"] == "待处理"]
    if pending.empty:
        print("  没有待处理的提醒。")
        return
    print_table(pending, ["提醒ID", "品类", "商品名称", "提醒时间", "提醒类型", "提醒内容"])
    v = input("输入要标记为已完成的提醒ID（0取消，逗号分隔）：").strip()
    ids = _parse_id_list(v)
    if not ids:
        return
    done = _mark_reminders_done(df, ids)
    print(f"✓ 已标记 {len(done)} 条为已完成。")


def edit_reminder() -> None:
    """修改提醒：提醒时间/类型/内容/状态"""
    df = load_reminders()
    if df.empty:
        print("  暂无提醒。")
        return
    print_table(df, ["提醒ID", "品类", "商品名称", "提醒时间", "提醒类型", "提醒内容", "状态"])
    try:
        rid = int(input("输入要修改的提醒ID（0取消）：").strip())
    except ValueError:
        print("  无效ID。")
        return
    if rid == 0:
        return
    mask = df["提醒ID"].astype(int) == rid
    if not mask.any():
        print("  找不到该提醒。")
        return
    pos = df.index[mask][0]
    row = df.loc[pos].copy()
    original = row.copy()
    while True:
        print(f"\n--- 修改提醒 #{rid} ---")
        print(f"  当前：时间={row['提醒时间']} | 类型={row['提醒类型']} | 内容={row['提醒内容']} | 状态={row['状态']}")
        print("  1.提醒时间  2.提醒类型  3.提醒内容  4.状态  0.保存退出")
        c = input("选择：").strip()
        if c == "0":
            break
        elif c == "1":
            v = input(f"新提醒时间（回车保持 {row['提醒时间']}）：").strip()
            if v and not parse_datetime(v):
                print("  日期格式无效。")
            elif v:
                row["提醒时间"] = v[:10] if len(v) > 10 else v
        elif c == "2":
            print("  1.卖出  2.退货  3.检查")
            v = input("新类型（1/2/3）：").strip()
            if v in ("1", "2", "3"):
                row["提醒类型"] = REMINDER_TYPES[int(v) - 1]
        elif c == "3":
            row["提醒内容"] = read_str("新提醒内容", default=_clean(row["提醒内容"]))
        elif c == "4":
            print("  1.待处理  2.已完成")
            v = input("新状态（1/2）：").strip()
            if v == "1":
                row["状态"] = "待处理"
                row["完成时间"] = ""
            elif v == "2":
                row["状态"] = "已完成"
                row["完成时间"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        else:
            print("  无效选项。")
    if not row.equals(original):
        df.loc[pos] = row
        save_reminders(df)
        print("✓ 提醒已更新。")
    else:
        print("  未做修改。")


def delete_reminder() -> None:
    """删除提醒（可多选）"""
    df = load_reminders()
    if df.empty:
        print("  暂无提醒。")
        return
    print_table(df, ["提醒ID", "品类", "商品名称", "提醒时间", "提醒类型", "提醒内容", "状态"])
    v = input("输入要删除的提醒ID（0取消，逗号分隔）：").strip()
    ids = _parse_id_list(v)
    if not ids:
        return
    mask = df["提醒ID"].astype(int).isin(ids)
    if not mask.any():
        print("  找不到对应提醒。")
        return
    if input(f"确认删除 {mask.sum()} 条提醒？(y/n)：").strip().lower() != "y":
        return
    df = df[~mask].reset_index(drop=True)
    save_reminders(df)
    print(f"✓ 已删除 {mask.sum()} 条提醒。")


# ══════════════════════════════════════════
#  品类选择与主菜单
# ══════════════════════════════════════════

def select_category() -> dict | None:
    """选择品类，返回配置 dict；选 0 返回 None"""
    print("\n" + "=" * 44)
    print("       多品类利润管理系统")
    print("=" * 44)
    for k, v in CATEGORIES.items():
        count = len(load_data(v)) if os.path.exists(v["file"]) else 0
        print(f"  {k}. {v['name']}" + (f"（{count} 条）" if count else ""))
    print("  0. 退出程序")
    print("=" * 44)
    choice = input("请选择品类：").strip()
    if choice == "0":
        return None
    if choice in CATEGORIES:
        return CATEGORIES[choice]
    print("无效选项。")
    return select_category()


def show_menu() -> None:
    print(f"\n{'─' * 44}")
    print(f"  【{CURRENT['name']}】利润管理")
    print(f"{'─' * 44}")
    print("  1.添加记录  2.查看历史  3.数据分析")
    print("  4.库存管理  5.时间筛选  6.周转分析")
    print("  7.数据导出  8.删除记录  9.提醒管理")
    print("  10.切换品类  11.退出")
    if CURRENT["name"] == "得物商品":
        print("  12.货品观察（得物搬砖选品）")
    print(f"{'─' * 44}")


def main() -> None:
    os.system("")  # 启用 Windows ANSI 颜色
    print("欢迎使用多品类利润管理系统！")
    check_due_reminders()  # 启动时检查到期提醒
    check_today_watch()    # 启动时提示今日推荐下单的观察货品

    while True:
        cat = select_category()
        if cat is None:
            print("再见！")
            break
        CURRENT.clear()
        CURRENT.update(cat)

        while True:
            show_menu()
            choice = input("请选择（1-12）：").strip()
            actions = {
                "1": add_record, "2": view_history, "3": analyze_data,
                "4": view_inventory, "5": filter_by_time, "6": turnover_analysis,
                "7": export_data, "8": delete_record, "9": reminder_menu,
            }
            if CURRENT["name"] == "得物商品":
                actions["12"] = watch_menu
            if choice == "10":
                break  # 返回品类选择
            elif choice == "11":
                print("再见！")
                return
            elif choice in actions:
                actions[choice]()
            else:
                print("无效选项，请输入 1-12。")


if __name__ == "__main__":
    main()
