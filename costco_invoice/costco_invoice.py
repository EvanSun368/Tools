"""开市客官方网页辅助开票。脚本只排队，不替用户提交。"""
import argparse
import csv
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
import re
import sqlite3
import sys
from urllib.parse import urlsplit
import webbrowser

from invoice_profile import configure, read_profile, show_copy_panel

ENTRY_HOST = "www.costco.com.cn"
ENTRY_PATH = "/ims-mobile/mobile-check"
FIELDS = ("order_id", "amount", "invoice_url")
DEFAULT_STATE = Path.home() / ".tools-costco-invoice" / "progress.sqlite3"
DEFAULT_PROFILE = DEFAULT_STATE.with_name("profile.json")


@dataclass(frozen=True)
class Order:
    order_id: str
    amount: Decimal
    url: str


def official_url(url):
    try:
        parts = urlsplit(url)
        return (
            parts.scheme == "https" and parts.netloc == ENTRY_HOST
            and parts.path == ENTRY_PATH and bool(parts.query)
            and not parts.fragment and "\\" not in url
            and not any(c.isspace() or ord(c) < 32 or ord(c) == 127 for c in url)
        )
    except ValueError:
        return False


def read_orders(path):
    orders = []
    ids, urls = set(), set()
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = csv.DictReader(stream)
        if tuple(rows.fieldnames or ()) != FIELDS:
            raise ValueError("CSV 表头应为 order_id,amount,invoice_url")
        for row in rows:
            line = rows.line_num
            if set(row) != set(FIELDS) or any(row[key] is None for key in FIELDS):
                raise ValueError(f"第 {line} 行：需要恰好 3 列")
            oid, amount, url = (row[key].strip() for key in FIELDS)
            if not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", oid):
                raise ValueError(f"第 {line} 行：订单编号只接受字母、数字、横线或下划线")
            if not re.fullmatch(r"[0-9]{1,12}(?:\.[0-9]{1,2})?", amount) or Decimal(amount) <= 0:
                raise ValueError(f"第 {line} 行：金额须大于零，最多两位小数")
            if not official_url(url):
                raise ValueError(f"第 {line} 行：不是支持的开市客官方开票链接")
            if oid in ids or url in urls:
                raise ValueError(f"第 {line} 行：订单编号或开票链接重复")
            ids.add(oid)
            urls.add(url)
            orders.append(Order(oid, Decimal(amount), url))
    if not orders:
        raise ValueError("没有订单")
    return orders


def statuses(path):
    if not path.exists():
        return {}
    with sqlite3.connect(path.resolve().as_uri() + "?mode=ro", uri=True) as db:
        return dict(db.execute("SELECT order_id, status FROM progress"))


def init_state(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(path) as db:
        db.execute("CREATE TABLE IF NOT EXISTS progress (order_id TEXT PRIMARY KEY,"
                   " status TEXT NOT NULL CHECK(status IN ('review','done')))")


def mark_for_review(path, oid):
    with sqlite3.connect(path) as db:
        return db.execute("INSERT OR IGNORE INTO progress VALUES (?, 'review')", (oid,)).rowcount == 1


def resolve(path, oid, status):
    with sqlite3.connect(path) as db:
        if status == "done":
            count = db.execute("UPDATE progress SET status='done' WHERE order_id=? AND status='review'", (oid,)).rowcount
        else:
            count = db.execute("DELETE FROM progress WHERE order_id=? AND status='review'", (oid,)).rowcount
        return count == 1


def run(args, ask=input, open_page=webbrowser.open, show_profile=show_copy_panel):
    path = args.state
    profile_path = args.profile
    if args.configure:
        configure(profile_path, ask)
        return 0
    if args.login:
        order = read_orders(args.csv)[0]
        print("将用默认浏览器打开官方开票入口。若要求登录，请在官方页面完成。")
        if not open_page(order.url, new=2):
            raise ValueError("浏览器未打开；请到官方 App 或小程序办理。")
        return 0
    if args.resolve is not None:
        oid, decision = args.resolve
        if decision not in {"done", "retry"} or statuses(path).get(oid) != "review":
            raise ValueError("只能处理待核对订单；结果须为 done 或 retry")
        note = "已开票" if decision == "done" else "未开票，也没有处理中申请"
        if ask(f"确认已在官方页面核实：该订单{note}？输入 YES 确认：") != "YES":
            return 0
        if not resolve(path, oid, decision):
            raise ValueError("状态已变化，请重新预览")
        print("已更新本地记录。")
        return 0
    orders = read_orders(args.csv)
    prior = statuses(path)
    current = [o for o in orders if o.order_id not in prior]
    labels = {"review": "待核对", "done": "已开票"}
    for order in orders:
        print(f"{order.order_id:<24} ¥{order.amount:>12.2f}  {labels.get(prior.get(order.order_id), '待办理')}")
    print(f"共 {len(orders)} 笔，待办理 {len(current)} 笔，待办理金额合计 ¥{sum(o.amount for o in current):.2f}。")
    if not args.apply or not current:
        return 0
    profile = read_profile(profile_path)
    if ask("逐笔打开官网，由你核对抬头、税号、金额并提交。输入 YES 开始：") != "YES":
        return 0
    init_state(path)
    for order in current:
        action = ask(f"{order.order_id} ¥{order.amount:.2f}：[o] 打开 / [s] 跳过 / [q] 退出：").strip().lower()
        while action not in {"o", "s", "q"}:
            action = ask("请输入 o、s 或 q：").strip().lower()
        if action == "q":
            break
        if action == "s":
            continue
        # 先落盘；中断或结果不明时不会自动重新打开同一订单。
        if not mark_for_review(path, order.order_id):
            print("该订单已被处理或正在核对，跳过。")
            continue
        if not open_page(order.url, new=2):
            print("浏览器未能打开，订单保留为待核对。")
            break
        prompt = "已明确开具请输入 DONE；否则回车暂停"
        if profile:
            prompt += "；输入 P 打开本机开票资料"
        answer = ask(prompt + "：")
        while profile and answer.strip().upper() == "P":
            try:
                show_profile(profile)
            except ValueError as exc:
                print(exc, file=sys.stderr)
                print("也可在官网手动填写。", file=sys.stderr)
            answer = ask(prompt + "：")
        if answer != "DONE":
            print("结果未确认，已暂停；请先到官网核对后再处理。")
            break
        if not resolve(path, order.order_id, "done"):
            raise ValueError("状态已变化，请重新预览")
    return 0


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", type=Path, nargs="?", help="UTF-8 待开票清单")
    parser.add_argument("--apply", action="store_true", help="逐笔打开官方网页，默认仅预览")
    parser.add_argument("--state", type=Path, default=DEFAULT_STATE, help="本地进度库")
    parser.add_argument("--resolve", nargs=2, metavar=("ORDER_ID", "done|retry"), help="手动核对中断的订单")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--login", action="store_true", help="通过清单第一笔打开官方入口，手动登录")
    mode.add_argument("--configure", action="store_true", help="设置本地开票抬头、税号、收件邮箱")
    parser.add_argument("--profile", type=Path, default=DEFAULT_PROFILE, help="本机发票资料路径")
    args = parser.parse_args()
    if args.resolve and (args.csv or args.apply or args.configure or args.login):
        parser.error("--resolve 须单独使用")
    if args.configure and (args.csv or args.apply):
        parser.error("--configure 不与清单或 --apply 同用")
    if args.login and (not args.csv or args.apply):
        parser.error("--login 需要提供清单，不与 --apply 同用")
    try:
        if args.csv is None and args.resolve is None and not args.configure:
            choice = input("[1] 预览/办理  [2] 打开官方入口登录  [3] 配置发票资料（回车退出）：").strip()
            if not choice:
                return 0
            if choice == "3":
                args.configure = True
                return run(args)
            if choice not in {"1", "2"}:
                raise ValueError("请输入 1、2 或 3。")
            args.login = choice == "2"
            entry = input("请输入本地 CSV 路径（回车退出）：").strip().strip('"')
            if not entry:
                return 0
            args.csv = Path(entry)
            args.apply = not args.login and input("输入 A 进入逐笔办理，回车仅预览：").strip().upper() == "A"
        return run(args)
    except (EOFError, KeyboardInterrupt):
        print("\n已停止；如有待核对订单，请先确认官网状态。", file=sys.stderr)
        return 130
    except (ValueError, OSError, sqlite3.Error, csv.Error, webbrowser.Error) as exc:
        # 不回显输入内容或第三方异常文本，避免泄露链接中的授权参数。
        print(f"无法继续：{exc if type(exc) is ValueError else type(exc).__name__}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
