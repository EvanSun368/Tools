"""本机开票资料；不是账号或登录凭证库。"""
from dataclasses import asdict, dataclass
import json
import os
import re
from tempfile import NamedTemporaryFile


@dataclass(frozen=True)
class InvoiceProfile:
    kind: str
    title: str
    tax_id: str
    email: str

    def __post_init__(self):
        if self.kind not in {"个人", "企业"}:
            raise ValueError("抬头类型必须是个人或企业。")
        if not self.title or len(self.title) > 200 or any(ord(c) < 32 or ord(c) == 127 for c in self.title):
            raise ValueError("请输入有效的发票抬头。")
        if self.kind == "企业" and not re.fullmatch(r"[0-9A-Z]{15,20}", self.tax_id):
            raise ValueError("企业税号应为 15 至 20 位字母或数字。")
        if self.kind == "个人" and self.tax_id:
            raise ValueError("个人抬头不保存税号或身份证号。")
        if len(self.email) > 254 or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", self.email):
            raise ValueError("请输入有效的收件邮箱。")


def read_profile(path):
    if not path.exists():
        return None
    try:
        with path.open(encoding="utf-8") as stream:
            payload = json.load(stream)
        if type(payload) is not dict or set(payload) != {"kind", "title", "tax_id", "email"}:
            raise TypeError
        if any(type(v) is not str for v in payload.values()):
            raise TypeError
        return InvoiceProfile(**payload)
    except (ValueError, TypeError) as exc:
        raise ValueError("本机发票资料无效；请使用 --configure 重新配置。") from exc


def save_profile(path, profile):
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    name = None
    try:
        # 同目录原子替换，配置过程中断不会把旧文件截断。
        with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as temp:
            name = temp.name
            json.dump(asdict(profile), temp, ensure_ascii=False, indent=2)
        os.replace(name, path)
    finally:
        if name is not None and os.path.exists(name):
            os.unlink(name)


def configure(path, ask=input):
    kind = {"1": "个人", "2": "企业"}.get(ask("抬头类型 [1] 个人 / [2] 企业：").strip())
    if kind is None:
        raise ValueError("请选择 1 或 2。")
    title = ask("发票抬头：").strip()
    tax_id = ask("纳税人识别号：").strip().upper() if kind == "企业" else ""
    email = ask("发票收件邮箱：").strip()
    profile = InvoiceProfile(kind, title, tax_id, email)
    if ask("确认将这些发票资料保存到本机？输入 YES：") == "YES":
        save_profile(path, profile)
        print("本机发票资料已保存。")


def show_copy_panel(profile):
    try:
        import tkinter as tk
    except ImportError:
        raise ValueError("当前 Python 未安装 tkinter，无法打开资料复制窗口。") from None
    try:
        root = tk.Tk()
    except tk.TclError:
        raise ValueError("当前没有可用的桌面，无法打开资料复制窗口。") from None
    root.title("开票资料 · 逐项复制到官方页面")
    frame = tk.Frame(root, padx=12, pady=10)
    frame.pack(fill="both", expand=True)
    status = tk.StringVar(root, value="复制后请在官网核对订单和开票资料。")
    tk.Label(frame, text="抬头类型：" + profile.kind).pack(anchor="w")

    def copy(caption, value):
        root.clipboard_clear()
        root.clipboard_append(value)
        status.set("已复制" + caption + "，请粘贴到官网对应输入框。")

    for caption, value in (("发票抬头", profile.title), ("税号", profile.tax_id), ("收件邮箱", profile.email)):
        if not value:
            continue
        tk.Button(frame, text="复制" + caption, command=lambda c=caption, v=value: copy(c, v)).pack(fill="x", pady=3)
    tk.Label(frame, textvariable=status, wraplength=300).pack(anchor="w", pady=5)
    tk.Button(frame, text="关闭并返回队列", command=root.destroy).pack(fill="x")
    root.mainloop()
