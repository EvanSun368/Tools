"""
开市客 (Costco) 批量开票与发票导出工具 (GUI 版)

功能：
1. 支持选择时间段拉取开市客订单并查询每笔订单的开票状态
2. 一键为时间段内所有未开票订单批量申请开具电子发票
3. 一键导出时间段内所有已开发票 PDF（并生成 Excel 汇总表）
4. 支持发票抬头/税号/邮箱/开户行等信息设置、本地持久化、GB 32100 税号校验与联网抬头检索
5. 支持直接从抓包 .har 文件一键导入 costco-authorization Token
"""

import json
import os
import re
import secrets
import threading
import time
import webbrowser
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, HTTPServer
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, quote, urlparse

import openpyxl
import requests
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

BASE_URL = "https://www.costco.com.cn"
TENCENT_CAPTCHA_APP_ID = "197506561"
CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "costco_invoice_config.json")

DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (iPhone; CPU iPhone OS 18_6 like Mac OS X) "
    "AppleWebKit/605.1.15 (KHTML, like Gecko) Mobile/15E148 "
    "Html5Plus/1.0 (Immersed/44) uni-app"
)

INVOICE_TYPE_MAP = {
    "02": "数电票(普通发票)",
    "01": "数电票(专用发票)",
    "026": "增值税电子发票",
    "028": "增值税电子专用发票",
    "007": "增值税普通发票",
    "004": "增值税专用发票",
    "025": "增值税卷式发票",
}

CHANNEL_NAME_MAP = {
    "FrontEnd": "门店收银",
    "FUELSTATION": "加油站",
    "EC": "电商",
    "WH": "门店",
    "DM": "退货/服务台",
}

# GB 32100-2015 统一社会信用代码字符集与加权因子
USCC_CHARS = "0123456789ABCDEFGHJKLMNPQRTUWXY"
USCC_WEIGHTS = [1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28]


@dataclass
class InvoiceProfile:
    title_type: str = "2"       # "2"=企业/单位, "1"=个人
    invoice_type: str = "02"    # "02"=数电普票, "01"=数电专票
    invoice_title: str = ""
    buyer_tax_no: str = ""
    mail: str = ""
    bank_name: str = ""
    bank_account: str = ""
    detailed_address: str = ""
    contacts_mobile: str = ""
    remake: str = ""


@dataclass
class OrderRecord:
    barcode: str
    trans_time: str
    trans_amount: float
    warehouse_name: str
    channel: str
    order_channel: str
    site_code: str
    member_card_no: str
    invoice_url: str
    trans_type_code: str = ""
    at: str = "1"
    cr: str = ""
    # 由 queryOrder 填充
    inv_status: str = ""        # "0"=未开票, "2"=已开票, 其他=不可开/异常
    inv_status_text: str = "未查询"
    invoiceable_amount: float = 0.0
    org_code: str = ""
    mbr: str = ""
    seller_name: str = ""
    invoice_title: str = ""
    query_error: str = ""


def validate_uscc(code: str) -> Tuple[bool, str]:
    """校验 18 位统一社会信用代码 (GB 32100-2015 Mod-31)"""
    code = code.strip().upper()
    if len(code) != 18:
        return False, "长度不是 18 位"
    for ch in code:
        if ch not in USCC_CHARS:
            return False, f"包含非法字符 '{ch}'（不应含 I/O/Z/S/V）"
    total = sum(USCC_CHARS.index(code[i]) * USCC_WEIGHTS[i] for i in range(17))
    check_idx = (31 - (total % 31)) % 31
    expected = USCC_CHARS[check_idx]
    if code[17] != expected:
        return False, f"校验位不匹配（第18位应为 {expected}，当前为 {code[17]}）"
    return True, "18位统一社会信用代码校验通过"


def validate_invoice_profile(profile: InvoiceProfile) -> Tuple[List[str], List[str]]:
    """
    校验发票配置信息。
    返回 (errors, warnings)：
    - errors 非空时不允许提交开票
    - warnings 仅作提醒，不阻止开票
    """
    errors: List[str] = []
    warnings: List[str] = []

    title = profile.invoice_title.strip()
    tax_no = profile.buyer_tax_no.strip().upper()
    mail = profile.mail.strip()
    bank_name = profile.bank_name.strip()
    bank_account = profile.bank_account.strip()
    address = profile.detailed_address.strip()
    mobile = profile.contacts_mobile.strip()

    if profile.title_type not in ("1", "2"):
        errors.append("抬头类型无效，必须为「企业/单位」或「个人」。")

    if profile.invoice_type not in ("01", "02"):
        errors.append("发票类型无效，必须为「数电票(普通发票)」或「数电票(专用发票)」。")

    if profile.title_type == "1":
        # 个人抬头
        if profile.invoice_type == "01":
            errors.append("个人抬头不可开具「数电票(专用发票)」，请改选普通发票或企业抬头。")
        if not title:
            errors.append("个人抬头名称不能为空（可填「个人」或姓名）。")
        if tax_no:
            warnings.append("个人抬头通常无需填写税号，提交时将忽略税号字段。")
    else:
        # 企业/单位抬头
        if not title:
            errors.append("企业抬头名称不能为空。")
        elif title == "个人" or len(title) < 2:
            errors.append("企业抬头名称过短或不能为「个人」。")

        if not tax_no:
            errors.append("企业抬头必须填写纳税人识别号（税号）。")
        elif len(tax_no) == 18:
            ok, msg = validate_uscc(tax_no)
            if not ok:
                errors.append(f"税号校验失败：{msg}。")
        elif len(tax_no) in (15, 17, 20) and re.fullmatch(r"[0-9A-Z]+", tax_no):
            warnings.append(f"税号为 {len(tax_no)} 位旧版/特殊税号格式，请人工确认无误。")
        else:
            errors.append("纳税人识别号格式不正确（应为 18 位统一社会信用代码，或 15/17/20 位税号）。")

        if profile.invoice_type == "01":
            if not bank_name or not bank_account:
                warnings.append("数电专票建议填写开户银行与银行账号，以免财务报销退回。")
            if not address:
                warnings.append("数电专票建议填写注册地址。")

    if mail:
        if len(mail) > 255:
            errors.append("接收邮箱长度不能超过 255 个字符。")
        else:
            # 与开市客前端一致，支持逗号分隔多邮箱
            parts = [p.strip() for p in mail.split(",") if p.strip()]
            email_re = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")
            bad = [p for p in parts if not email_re.fullmatch(p)]
            if not parts or bad:
                errors.append(f"接收邮箱格式不正确：{', '.join(bad) if bad else mail}")
    else:
        warnings.append("未填写接收邮箱，开票后将不会自动发送电子发票邮件（仍可在本工具中导出 PDF）。")

    if bank_account:
        clean_acc = bank_account.replace(" ", "").replace("-", "")
        if not re.fullmatch(r"\d{8,30}", clean_acc):
            errors.append("银行账号格式不正确（应为 8~30 位数字）。")

    if mobile:
        if not re.fullmatch(r"(\+?\d{1,4}-?)?(\d{3,4}-?)?\d{7,11}", mobile):
            errors.append("联系电话格式不正确（请输入手机号或区号-座机号）。")

    if len(profile.remake.strip()) > 200:
        errors.append("备注长度不能超过 200 个字符。")

    return errors, warnings


def extract_token_from_har(har_path: str) -> Tuple[str, str]:
    """
    从抓包 .har 文件中提取最新的 costco-authorization 与 devicetoken。
    返回 (token, device_token)。
    """
    with open(har_path, "r", encoding="utf-8", errors="replace") as f:
        har = json.load(f)

    entries = har.get("log", {}).get("entries", [])
    latest_token = ""
    latest_device_token = ""
    latest_time = ""

    for entry in entries:
        req = entry.get("request", {})
        url = req.get("url", "")
        if "costco.com.cn" not in url:
            continue
        started = entry.get("startedDateTime", "")
        headers = {h.get("name", "").lower(): h.get("value", "") for h in req.get("headers", [])}
        token = headers.get("costco-authorization", "").strip()
        dev_token = headers.get("devicetoken", "").strip()

        # 有些 URL 的 query 里也会带 token
        if not token and "token=" in url:
            qs = parse_qs(urlparse(url).query)
            if qs.get("token"):
                token = qs["token"][0].strip()

        if token and started >= latest_time:
            latest_time = started
            latest_token = token
            if dev_token:
                latest_device_token = dev_token
        elif dev_token and not latest_device_token:
            latest_device_token = dev_token

    return latest_token, latest_device_token


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


CAPTCHA_HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <title>开市客登录滑块验证</title>
  <script src="https://turing.captcha.qcloud.com/TJCaptcha.js"></script>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif;
           background: #f5f7fa; color: #222; display: flex; justify-content: center; align-items: center;
           min-height: 100vh; margin: 0; }
    .card { background: #fff; border-radius: 10px; box-shadow: 0 4px 20px rgba(0,0,0,.08);
            padding: 28px 32px; max-width: 420px; width: 90%; text-align: center; }
    h2 { margin: 0 0 12px; font-size: 18px; }
    p { color: #555; font-size: 14px; line-height: 1.6; }
    button { margin-top: 14px; padding: 10px 22px; font-size: 14px; border: none; border-radius: 6px;
             background: #e31837; color: #fff; cursor: pointer; }
    button:hover { background: #c4142f; }
    .ok { color: #16a34a; font-weight: 600; }
    .err { color: #dc2626; font-weight: 600; }
  </style>
</head>
<body>
  <div class="card">
    <h2>开市客 (Costco) 安全验证</h2>
    <p id="status">正在加载腾讯滑块验证码，请手动完成拼图验证...</p>
    <button id="btn" onclick="openCaptcha()">打开滑块验证</button>
  </div>
  <script>
    function report(payload) {
      fetch('/callback', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      }).catch(function() {});
    }
    function openCaptcha() {
      var st = document.getElementById('status');
      if (typeof TencentCaptcha === 'undefined') {
        st.className = 'err';
        st.innerText = '腾讯验证码脚本加载失败，请检查网络后刷新重试。';
        return;
      }
      var captcha = new TencentCaptcha('__APP_ID__', function(res) {
        if (res && res.ret === 0) {
          st.className = 'ok';
          st.innerText = '验证成功！正在通知本地工具发送短信验证码，可关闭此页面。';
          document.getElementById('btn').style.display = 'none';
          report({ ok: true, ticket: res.ticket, randstr: res.randstr });
        } else {
          st.className = 'err';
          st.innerText = '验证已取消或未完成，可点击下方按钮重试。';
          report({ ok: false, cancelled: true, ret: res ? res.ret : -1 });
        }
      });
      captcha.show();
    }
    window.addEventListener('load', function() { setTimeout(openCaptcha, 300); });
  </script>
</body>
</html>
"""


class LocalCaptchaServer:
    """本地临时 HTTP 服务：用于在用户默认浏览器中完成腾讯滑块验证并回传 ticket/randstr"""

    def __init__(self, app_id: str = TENCENT_CAPTCHA_APP_ID):
        self.app_id = app_id
        self.result: Optional[Dict[str, Any]] = None
        self.done_event = threading.Event()
        self._server: Optional[HTTPServer] = None
        self._thread: Optional[threading.Thread] = None

    def start(self) -> str:
        parent = self
        html_bytes = CAPTCHA_HTML_TEMPLATE.replace("__APP_ID__", self.app_id).encode("utf-8")

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(html_bytes)))
                self.end_headers()
                self.wfile.write(html_bytes)

            def do_POST(self):
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length) if length > 0 else b"{}"
                try:
                    data = json.loads(raw.decode("utf-8", errors="replace"))
                except Exception:
                    data = {"ok": False}
                if data.get("ok"):
                    parent.result = data
                    parent.done_event.set()
                resp = b'{"ok":true}'
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(resp)))
                self.end_headers()
                self.wfile.write(resp)

            def log_message(self, format, *args):
                return

        self._server = HTTPServer(("127.0.0.1", 0), Handler)
        port = self._server.server_address[1]
        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)
        self._thread.start()
        return f"http://127.0.0.1:{port}/"

    def wait(self, timeout: float = 180.0) -> Optional[Dict[str, Any]]:
        self.done_event.wait(timeout=timeout)
        return self.result

    def close(self):
        self.done_event.set()
        if self._server is not None:
            try:
                self._server.shutdown()
                self._server.server_close()
            except Exception:
                pass
            self._server = None


class CostcoInvoiceClient:
    """开市客发票接口客户端"""

    def __init__(self, token: str, device_token: str = "", timeout: int = 20):
        self.token = token.strip()
        self.device_token = device_token.strip()
        self.timeout = timeout
        self.session = requests.Session()

    def _app_headers(self, include_auth: bool = True) -> Dict[str, str]:
        headers = {
            "content-type": "application/json;charset=UTF-8",
            "versioncode": "330110",
            "lang": "cn",
            "device": "ios",
            "user-agent": DEFAULT_USER_AGENT,
        }
        if include_auth and self.token:
            headers["costco-authorization"] = self.token
        if self.device_token:
            headers["devicetoken"] = self.device_token
        return headers

    def send_verify_code(
        self, mobile: str, ticket: str, randstr: str, country_code: str = "86"
    ) -> Tuple[bool, str]:
        """发送短信登录验证码（需用户先在浏览器完成腾讯滑块获取 ticket/randstr）"""
        resp = self.session.post(
            f"{BASE_URL}/api/em-costco/validate/v2/send-verify-code",
            headers=self._app_headers(include_auth=False),
            json={
                "data": {
                    "mobile": mobile.strip(),
                    "ticket": ticket.strip(),
                    "randstr": randstr.strip(),
                    "countryCode": country_code.strip() or "86",
                }
            },
            timeout=self.timeout,
        )
        resp.raise_for_status()
        body = resp.json()
        if body.get("code") == "000000" and (body.get("data") or {}).get("send", True):
            return True, "短信验证码已发送，请查收手机短信。"
        return False, str(body.get("msg") or body.get("code") or "发送验证码失败")

    def login_with_sms(
        self, mobile: str, sms_code: str, country_code: str = "86"
    ) -> Tuple[bool, str, str]:
        """使用手机号与短信验证码登录，返回 (ok, token, message)"""
        resp = self.session.post(
            f"{BASE_URL}/api/em-costco/login/v3/login",
            headers=self._app_headers(include_auth=False),
            json={
                "data": {
                    "login": mobile.strip(),
                    "auth": sms_code.strip(),
                    "countryCode": country_code.strip() or "86",
                    "loginType": 1,
                    "appVersion": "3.3.1",
                }
            },
            timeout=self.timeout,
        )
        resp.raise_for_status()
        body = resp.json()
        if body.get("code") != "000000":
            return False, "", str(body.get("msg") or body.get("code") or "登录失败")
        data = body.get("data") or {}
        token = str(data.get("token") or "").strip()
        if not token:
            return False, "", "登录成功但响应中未返回 token"
        member = data.get("memberDto") or {}
        card_no = member.get("cardNo") or ""
        name = member.get("name") or ""
        desc = f"登录成功（会员：{name} {card_no}）" if (name or card_no) else "登录成功"
        return True, token, desc

    def _ims_headers(self, referer: str = "") -> Dict[str, str]:
        headers = {
            "content-type": "application/json;charset=utf-8",
            "costco-authorization": self.token,
            "origin": BASE_URL,
            "user-agent": DEFAULT_USER_AGENT,
        }
        if referer:
            headers["referer"] = referer
        return headers

    def verify_token(self) -> Tuple[bool, str]:
        """通过拉取 1 条订单验证 Token 是否有效"""
        try:
            resp = self.session.post(
                f"{BASE_URL}/api/em-costco/member/order/list/plain",
                headers=self._app_headers(),
                json={"data": {"page": 1, "size": 1, "orderChannel": None}},
                timeout=self.timeout,
            )
            if resp.status_code != 200:
                return False, f"HTTP {resp.status_code}"
            body = resp.json()
            if body.get("code") == "000000":
                total = body.get("data", {}).get("total", 0)
                return True, f"Token 有效，共检测到 {total} 笔历史订单"
            return False, f"接口返回异常：{body.get('msg') or body.get('code')}"
        except Exception as exc:
            return False, f"请求失败：{exc}"

    def fetch_orders_in_range(
        self,
        start_date: date,
        end_date: date,
        order_channel: Optional[str] = None,
        page_size: int = 20,
        stop_event: Optional[threading.Event] = None,
        progress_cb: Optional[Callable[[str], None]] = None,
    ) -> List[OrderRecord]:
        """分页拉取指定日期范围内 [start_date, end_date] 的订单"""
        results: List[OrderRecord] = []
        seen_barcodes = set()
        page = 1
        total_pages = 1

        while page <= total_pages:
            if stop_event and stop_event.is_set():
                break

            if progress_cb:
                progress_cb(f"正在拉取订单列表第 {page} 页...")

            resp = self.session.post(
                f"{BASE_URL}/api/em-costco/member/order/list/plain",
                headers=self._app_headers(),
                json={"data": {"page": page, "size": page_size, "orderChannel": order_channel}},
                timeout=self.timeout,
            )
            resp.raise_for_status()
            body = resp.json()
            if body.get("code") != "000000":
                raise RuntimeError(f"拉取订单失败：{body.get('msg') or body.get('code')}")

            data = body.get("data") or {}
            total_pages = int(data.get("totalPage") or 1)
            data_list = data.get("dataList") or []
            if not data_list:
                break

            all_older_than_start = True
            for item in data_list:
                trans_time_str = str(item.get("transTime") or "").strip()
                order_dt: Optional[date] = None
                if trans_time_str:
                    try:
                        order_dt = datetime.strptime(trans_time_str[:10], "%Y-%m-%d").date()
                    except ValueError:
                        order_dt = None

                if order_dt is not None:
                    if order_dt >= start_date:
                        all_older_than_start = False
                    if order_dt > end_date or order_dt < start_date:
                        continue
                else:
                    all_older_than_start = False

                barcode = str(item.get("barcode") or "").strip()
                if not barcode or barcode in seen_barcodes:
                    continue
                seen_barcodes.add(barcode)

                invoice_url = str(item.get("invoiceUrl") or "").strip()
                at_val, cr_val = "1", ""
                if invoice_url:
                    qs = parse_qs(urlparse(invoice_url).query)
                    at_val = (qs.get("at") or ["1"])[0]
                    cr_val = (qs.get("cr") or [""])[0]

                results.append(
                    OrderRecord(
                        barcode=barcode,
                        trans_time=trans_time_str,
                        trans_amount=float(item.get("transAmount") or 0.0),
                        warehouse_name=str(item.get("warehouseName") or ""),
                        channel=str(item.get("channel") or ""),
                        order_channel=str(item.get("orderChannel") or ""),
                        site_code=str(item.get("siteCode") or ""),
                        member_card_no=str(item.get("memberCardNo") or ""),
                        invoice_url=invoice_url,
                        trans_type_code=str(item.get("transTypeCode") or ""),
                        at=at_val,
                        cr=cr_val,
                        org_code=str(item.get("siteCode") or ""),
                        mbr=str(item.get("memberCardNo") or ""),
                    )
                )

            # 订单按交易时间倒序排列，当整页订单都早于开始日期时提前结束分页
            if all_older_than_start:
                break

            page += 1
            time.sleep(0.12)

        return results

    def query_order_invoice_status(self, order: OrderRecord) -> OrderRecord:
        """查询单笔订单的开票状态与可开票金额"""
        if order.trans_amount <= 0 or order.trans_type_code == "1007":
            order.inv_status = "REFUND"
            order.invoiceable_amount = 0.0
            order.inv_status_text = "退货单(不单独开票)"
            order.query_error = ""
            return order

        if not order.cr:
            order.inv_status = "NO_URL"
            order.inv_status_text = "无开票链接"
            order.query_error = "订单缺少 invoiceUrl/cr 参数"
            return order

        resp = self.session.post(
            f"{BASE_URL}/api/ims/api/v1/scanInvoicing/queryOrder",
            headers=self._ims_headers(referer=order.invoice_url),
            json={"at": order.at, "cr": order.cr},
            timeout=self.timeout,
        )
        resp.raise_for_status()
        body = resp.json()
        if body.get("resCode") != "000000":
            order.inv_status = "ERR"
            order.query_error = str(body.get("resMsg") or body.get("resCode"))
            order.inv_status_text = f"不可开({order.query_error})"
            return order

        data = body.get("data") or {}
        status = str(data.get("status") or "")
        inv_amt = float(data.get("invoiceAmount") or 0.0)
        order.inv_status = status
        order.invoiceable_amount = inv_amt
        order.org_code = str(data.get("orgCode") or order.site_code or "")
        order.mbr = str(data.get("mbr") or order.member_card_no or "")
        order.seller_name = str(data.get("name") or "")
        order.query_error = ""

        if status == "0" and inv_amt > 0:
            if order.trans_amount > 0 and abs(inv_amt - order.trans_amount) > 0.005:
                order.inv_status_text = f"未开票(含部分退货,可开¥{inv_amt:.2f})"
            else:
                order.inv_status_text = "未开票"
        elif status == "2":
            order.inv_status_text = "已开票"
            # 加油站订单默认自动开具个人发票，顺带查一次当前抬头以便识别是否需要换开为公司发票
            if order.channel == "FUELSTATION":
                try:
                    invs = self.get_invoice_info(order.barcode, referer=order.invoice_url)
                    if invs:
                        title = str(invs[-1].get("invoiceTitle") or "").strip()
                        order.invoice_title = title
                        if title == "个人":
                            order.inv_status_text = "已开票(个人·可换开)"
                        elif title:
                            order.inv_status_text = f"已开票({title})"
                except Exception:
                    pass
        elif status == "0" and inv_amt <= 0:
            order.inv_status_text = "可开金额为0"
        else:
            order.inv_status_text = f"需服务台处理(status={status})"
        return order

    def search_company_info(self, keyword: str) -> List[Dict[str, Any]]:
        """调用开市客企业抬头检索接口，用于快速填充与校验企业税号"""
        kw = keyword.strip()
        if not kw:
            return []
        url = f"{BASE_URL}/api/ims/api/v1/specialTicket/getInfoByCompanyName/{quote(kw, safe='')}"
        resp = self.session.get(url, headers=self._ims_headers(), timeout=self.timeout)
        resp.raise_for_status()
        body = resp.json()
        if body.get("resCode") != "000000":
            raise RuntimeError(str(body.get("resMsg") or body.get("resCode")))
        return body.get("data") or []

    def check_replacement_eligible(self, transaction_no: str, referer: str = "") -> Tuple[bool, str]:
        """校验已开票订单是否支持自助换开（每人每单最多 3 次）"""
        resp = self.session.get(
            f"{BASE_URL}/api/ims/api/v1/scanInvoicing/applyReplacement/{transaction_no}",
            headers=self._ims_headers(referer=referer),
            timeout=self.timeout,
        )
        resp.raise_for_status()
        body = resp.json()
        res_code = str(body.get("resCode") or "")
        if res_code == "000000" and body.get("data") is True:
            return True, "允许自助换开"
        if res_code == "102106":
            return False, "已超过自助换开次数(3次)，无法自助换开，请前往开票台处理"
        return False, f"{body.get('resMsg') or '不允许换开'} (resCode={res_code})"

    def issue_invoice(
        self, order: OrderRecord, profile: InvoiceProfile, re_invoicing: bool = False
    ) -> Tuple[bool, str]:
        """为单笔订单申请开票（re_invoicing=False 为首次开票，True 为申请换开）"""
        is_personal = profile.title_type == "1"
        flag = "1" if re_invoicing else "2"
        payload = {
            "invoiceInfoReq": {
                "invoiceType": profile.invoice_type,
                "invoiceContent": 1,
                "titleType": profile.title_type,
                "invoiceTitleName": "",
                "invoiceCode": "",
                "sourceType": "4",
                "reInvoicingFlag": flag,
                "remake": profile.remake.strip(),
                "buyerTaxNo": "" if is_personal else profile.buyer_tax_no.strip().upper(),
                "invoiceTitle": profile.invoice_title.strip(),
                "mail": profile.mail.strip(),
                "bankName": "" if is_personal else profile.bank_name.strip(),
                "bankAccount": "" if is_personal else profile.bank_account.strip().replace(" ", ""),
                "contactsMobile": profile.contacts_mobile.strip(),
                "detailedAddress": "" if is_personal else profile.detailed_address.strip(),
                "personalInvoice": "",
                "idType": "1",
                "orgCode": order.org_code or order.site_code,
                "specificElement": None,
            },
            "invoiceWay": "2",
            "reInvoicingFlag": flag,
            "posOrderReqList": [
                {
                    "transactionBarcode": order.barcode,
                    "menberNo": order.mbr or order.member_card_no,
                    "invoiceAbleAmountWithTax": round(order.invoiceable_amount, 2),
                    "bnorderCode": "",
                    "posOrderDetailReqList": [],
                }
            ],
        }

        resp = self.session.post(
            f"{BASE_URL}/api/ims/api/v1/invoicingPlatform/batchInvoicing",
            headers=self._ims_headers(referer=order.invoice_url),
            json=payload,
            timeout=max(self.timeout, 30),
        )
        resp.raise_for_status()
        body = resp.json()
        if body.get("resCode") != "000000":
            return False, f"{body.get('resMsg') or '接口异常'} (resCode={body.get('resCode')})"

        data_list = body.get("data") or []
        if not data_list:
            return False, "接口返回空结果"

        first = data_list[0]
        if str(first.get("code")) == "000000":
            return True, str(first.get("message") or first.get("serialNo") or "开票成功")
        return False, f"{first.get('message') or '开票失败'} (code={first.get('code')})"

    def get_invoice_info(self, transaction_no: str, referer: str = "") -> List[Dict[str, Any]]:
        """查询已开发票的详细信息与下载链接"""
        resp = self.session.get(
            f"{BASE_URL}/api/ims/api/v1/scanInvoicing/getInvoiceInfo/{transaction_no}",
            headers=self._ims_headers(referer=referer),
            timeout=self.timeout,
        )
        resp.raise_for_status()
        body = resp.json()
        if body.get("resCode") != "000000":
            raise RuntimeError(str(body.get("resMsg") or body.get("resCode")))
        return body.get("data") or []

    def download_invoice_pdf(self, invoice_item: Dict[str, Any], referer: str = "") -> Tuple[Optional[bytes], str]:
        """
        下载发票 PDF 字节流。
        优先使用百望直链 (item['url'])，若为空或失败则回退到开市客代理接口 viewInvoicePdf/{id}。
        """
        direct_url = str(invoice_item.get("url") or "").strip()
        inv_id = str(invoice_item.get("id") or "").strip()
        last_err = "无可用下载链接"

        if direct_url:
            try:
                r = self.session.get(
                    direct_url,
                    headers={
                        "user-agent": DEFAULT_USER_AGENT,
                        "origin": BASE_URL,
                        "referer": f"{BASE_URL}/",
                    },
                    timeout=max(self.timeout, 30),
                )
                if r.status_code == 200 and r.content.startswith(b"%PDF"):
                    return r.content, direct_url
                last_err = f"直链返回非 PDF (HTTP {r.status_code})"
            except Exception as exc:
                last_err = f"直链下载失败: {exc}"

        if inv_id:
            fallback_url = f"{BASE_URL}/api/ims/api/v1/scanInvoicing/viewInvoicePdf/{inv_id}"
            try:
                r = self.session.get(
                    fallback_url,
                    headers=self._ims_headers(referer=referer),
                    timeout=max(self.timeout, 30),
                )
                if r.status_code == 200 and r.content.startswith(b"%PDF"):
                    return r.content, fallback_url
                last_err = f"代理接口返回非 PDF (HTTP {r.status_code})"
            except Exception as exc:
                last_err = f"代理接口下载失败: {exc}"

        return None, last_err


class CostcoInvoiceApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("开市客 (Costco) 批量开票与发票导出工具")
        self.root.geometry("1080x780")
        self.root.minsize(920, 680)

        self.orders: List[OrderRecord] = []
        self.stop_event = threading.Event()
        self.busy = False

        self._init_vars()
        self._build_ui()
        self._load_config()
        self._on_title_type_change()

    def _init_vars(self):
        today = date.today()
        first_day = today.replace(day=1)

        self.token_var = tk.StringVar()
        self.device_token_var = tk.StringVar()
        self.login_mobile_var = tk.StringVar()

        self.start_date_var = tk.StringVar(value=first_day.strftime("%Y-%m-%d"))
        self.end_date_var = tk.StringVar(value=today.strftime("%Y-%m-%d"))
        self.channel_filter_var = tk.StringVar(value="全部")

        self.title_type_var = tk.StringVar(value="2")
        self.invoice_type_var = tk.StringVar(value="02")
        self.invoice_title_var = tk.StringVar()
        self.buyer_tax_no_var = tk.StringVar()
        self.mail_var = tk.StringVar()
        self.bank_name_var = tk.StringVar()
        self.bank_account_var = tk.StringVar()
        self.address_var = tk.StringVar()
        self.mobile_var = tk.StringVar()
        self.remake_var = tk.StringVar()

        self.export_dir_var = tk.StringVar(
            value=os.path.join(os.path.dirname(os.path.abspath(__file__)), "costco_invoices")
        )
        self.summary_var = tk.StringVar(value="就绪：请先设置或导入 Token，选择时间段后点击「拉取订单」。")
        self.progress_var = tk.DoubleVar(value=0.0)

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill=tk.BOTH, expand=True)

        # 1. 认证设置
        auth_frame = ttk.LabelFrame(main, text="1. 认证凭据 (costco-authorization)", padding=8)
        auth_frame.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(auth_frame, text="Token:").grid(row=0, column=0, sticky=tk.W, padx=(0, 6))
        ttk.Entry(auth_frame, textvariable=self.token_var, show="*").grid(
            row=0, column=1, sticky=tk.EW, padx=(0, 6)
        )
        ttk.Button(auth_frame, text="短信登录", command=self.open_sms_login_dialog).grid(
            row=0, column=2, padx=3
        )
        ttk.Button(auth_frame, text="从 HAR 导入", command=self.import_har_token).grid(
            row=0, column=3, padx=3
        )
        ttk.Button(auth_frame, text="验证 Token", command=self.verify_token_async).grid(
            row=0, column=4, padx=3
        )
        ttk.Button(auth_frame, text="保存配置", command=self.save_config_clicked).grid(
            row=0, column=5, padx=(3, 0)
        )
        auth_frame.columnconfigure(1, weight=1)

        # 2. 发票信息设置与校验
        info_frame = ttk.LabelFrame(main, text="2. 发票信息设置与校验", padding=8)
        info_frame.pack(fill=tk.X, pady=(0, 8))

        # 第 0 行：抬头类型 + 发票类型 + 校验/检索按钮
        row0 = ttk.Frame(info_frame)
        row0.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(row0, text="抬头类型:").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Radiobutton(
            row0, text="企业/单位", variable=self.title_type_var, value="2", command=self._on_title_type_change
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Radiobutton(
            row0, text="个人", variable=self.title_type_var, value="1", command=self._on_title_type_change
        ).pack(side=tk.LEFT, padx=(0, 18))

        ttk.Label(row0, text="发票类型:").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Radiobutton(row0, text="数电票(普票)", variable=self.invoice_type_var, value="02").pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Radiobutton(row0, text="数电票(专票)", variable=self.invoice_type_var, value="01").pack(
            side=tk.LEFT, padx=(0, 18)
        )

        ttk.Button(row0, text="联网检索/校验企业抬头", command=self.search_company_async).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(row0, text="校验发票信息", command=self.validate_info_clicked).pack(side=tk.RIGHT)

        # 第 1~3 行：具体字段
        grid = ttk.Frame(info_frame)
        grid.pack(fill=tk.X)

        ttk.Label(grid, text="发票抬头*:").grid(row=0, column=0, sticky=tk.W, pady=2, padx=(0, 4))
        ttk.Entry(grid, textvariable=self.invoice_title_var).grid(
            row=0, column=1, sticky=tk.EW, pady=2, padx=(0, 12)
        )
        ttk.Label(grid, text="纳税人识别号:").grid(row=0, column=2, sticky=tk.W, pady=2, padx=(0, 4))
        self.tax_entry = ttk.Entry(grid, textvariable=self.buyer_tax_no_var)
        self.tax_entry.grid(row=0, column=3, sticky=tk.EW, pady=2, padx=(0, 12))
        ttk.Label(grid, text="接收邮箱:").grid(row=0, column=4, sticky=tk.W, pady=2, padx=(0, 4))
        ttk.Entry(grid, textvariable=self.mail_var).grid(row=0, column=5, sticky=tk.EW, pady=2)

        ttk.Label(grid, text="开户银行:").grid(row=1, column=0, sticky=tk.W, pady=2, padx=(0, 4))
        self.bank_name_entry = ttk.Entry(grid, textvariable=self.bank_name_var)
        self.bank_name_entry.grid(row=1, column=1, sticky=tk.EW, pady=2, padx=(0, 12))
        ttk.Label(grid, text="银行账号:").grid(row=1, column=2, sticky=tk.W, pady=2, padx=(0, 4))
        self.bank_account_entry = ttk.Entry(grid, textvariable=self.bank_account_var)
        self.bank_account_entry.grid(row=1, column=3, sticky=tk.EW, pady=2, padx=(0, 12))
        ttk.Label(grid, text="联系电话:").grid(row=1, column=4, sticky=tk.W, pady=2, padx=(0, 4))
        ttk.Entry(grid, textvariable=self.mobile_var).grid(row=1, column=5, sticky=tk.EW, pady=2)

        ttk.Label(grid, text="注册地址:").grid(row=2, column=0, sticky=tk.W, pady=2, padx=(0, 4))
        self.address_entry = ttk.Entry(grid, textvariable=self.address_var)
        self.address_entry.grid(row=2, column=1, columnspan=3, sticky=tk.EW, pady=2, padx=(0, 12))
        ttk.Label(grid, text="发票备注:").grid(row=2, column=4, sticky=tk.W, pady=2, padx=(0, 4))
        ttk.Entry(grid, textvariable=self.remake_var).grid(row=2, column=5, sticky=tk.EW, pady=2)

        for col in (1, 3, 5):
            grid.columnconfigure(col, weight=1)

        # 3. 时间段筛选与操作栏
        filter_frame = ttk.LabelFrame(main, text="3. 时间段与批量操作", padding=8)
        filter_frame.pack(fill=tk.X, pady=(0, 8))

        date_row = ttk.Frame(filter_frame)
        date_row.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(date_row, text="开始日期:").pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(date_row, textvariable=self.start_date_var, width=12).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(date_row, text="结束日期:").pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(date_row, textvariable=self.end_date_var, width=12).pack(side=tk.LEFT, padx=(0, 12))

        for label, preset in [
            ("本月", "this_month"),
            ("上月", "last_month"),
            ("近30天", "30d"),
            ("近90天", "90d"),
            ("本年", "this_year"),
        ]:
            ttk.Button(
                date_row, text=label, width=6, command=lambda p=preset: self._apply_date_preset(p)
            ).pack(side=tk.LEFT, padx=2)

        ttk.Label(date_row, text="  渠道:").pack(side=tk.LEFT, padx=(8, 4))
        ttk.Combobox(
            date_row,
            textvariable=self.channel_filter_var,
            values=["全部", "门店(WH)", "电商(EC)"],
            state="readonly",
            width=10,
        ).pack(side=tk.LEFT)

        action_row = ttk.Frame(filter_frame)
        action_row.pack(fill=tk.X)

        self.btn_fetch = ttk.Button(action_row, text="拉取订单并查状态", command=self.fetch_orders_async)
        self.btn_fetch.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_issue = ttk.Button(
            action_row, text="一键为所有未开票订单开发票", command=self.batch_issue_async
        )
        self.btn_issue.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_reissue_fuel = ttk.Button(
            action_row, text="加油个人票批量换开", command=self.batch_reissue_fuel_async
        )
        self.btn_reissue_fuel.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_export = ttk.Button(
            action_row, text="导出所有已开发票 (PDF+Excel)", command=self.export_invoices_async
        )
        self.btn_export.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_stop = ttk.Button(action_row, text="停止任务", command=self.stop_task, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(action_row, text="导出目录:").pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(action_row, textvariable=self.export_dir_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4)
        )
        ttk.Button(action_row, text="浏览...", command=self.browse_export_dir).pack(side=tk.LEFT)

        # 4. 订单列表 + 进度
        table_frame = ttk.LabelFrame(main, text="4. 订单列表", padding=6)
        table_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        cols = ("trans_time", "barcode", "warehouse", "channel", "amount", "invoiceable", "status")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=10)
        headers = [
            ("trans_time", "交易时间", 145),
            ("barcode", "交易号", 230),
            ("warehouse", "门店", 70),
            ("channel", "渠道", 80),
            ("amount", "订单金额", 85),
            ("invoiceable", "可开金额", 85),
            ("status", "开票状态", 180),
        ]
        for col_id, text, width in headers:
            self.tree.heading(col_id, text=text)
            anchor = tk.E if col_id in ("amount", "invoiceable") else tk.W
            self.tree.column(col_id, width=width, anchor=anchor)

        vsb = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        # 进度条与汇总
        status_row = ttk.Frame(main)
        status_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(status_row, textvariable=self.summary_var).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Progressbar(status_row, variable=self.progress_var, maximum=100, length=240).pack(
            side=tk.RIGHT
        )

        # 5. 运行日志
        log_frame = ttk.LabelFrame(main, text="运行日志", padding=4)
        log_frame.pack(fill=tk.BOTH, expand=False)
        self.log_text = scrolledtext.ScrolledText(log_frame, height=8, state="disabled", font=("Consolas", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

    # ---------- UI 辅助 ----------
    def log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}\n"

        def _append():
            self.log_text.config(state="normal")
            self.log_text.insert(tk.END, line)
            self.log_text.see(tk.END)
            self.log_text.config(state="disabled")

        self.root.after(0, _append)

    def set_busy(self, busy: bool):
        self.busy = busy

        def _update():
            state = tk.DISABLED if busy else tk.NORMAL
            self.btn_fetch.config(state=state)
            self.btn_issue.config(state=state)
            self.btn_reissue_fuel.config(state=state)
            self.btn_export.config(state=state)
            self.btn_stop.config(state=tk.NORMAL if busy else tk.DISABLED)

        self.root.after(0, _update)

    def stop_task(self):
        self.stop_event.set()
        self.log("已发送停止信号，等待当前请求结束...")

    def _on_title_type_change(self):
        is_personal = self.title_type_var.get() == "1"
        state = tk.DISABLED if is_personal else tk.NORMAL
        for widget in (self.tax_entry, self.bank_name_entry, self.bank_account_entry, self.address_entry):
            widget.config(state=state)
        if is_personal and not self.invoice_title_var.get().strip():
            self.invoice_title_var.set("个人")

    def _apply_date_preset(self, preset: str):
        today = date.today()
        if preset == "this_month":
            start = today.replace(day=1)
            end = today
        elif preset == "last_month":
            first_this = today.replace(day=1)
            end = first_this - timedelta(days=1)
            start = end.replace(day=1)
        elif preset == "30d":
            start = today - timedelta(days=29)
            end = today
        elif preset == "90d":
            start = today - timedelta(days=89)
            end = today
        elif preset == "this_year":
            start = today.replace(month=1, day=1)
            end = today
        else:
            return
        self.start_date_var.set(start.strftime("%Y-%m-%d"))
        self.end_date_var.set(end.strftime("%Y-%m-%d"))

    def browse_export_dir(self):
        d = filedialog.askdirectory(title="选择发票导出目录")
        if d:
            self.export_dir_var.set(d)

    def _get_profile(self) -> InvoiceProfile:
        return InvoiceProfile(
            title_type=self.title_type_var.get(),
            invoice_type=self.invoice_type_var.get(),
            invoice_title=self.invoice_title_var.get().strip(),
            buyer_tax_no=self.buyer_tax_no_var.get().strip().upper(),
            mail=self.mail_var.get().strip(),
            bank_name=self.bank_name_var.get().strip(),
            bank_account=self.bank_account_var.get().strip(),
            detailed_address=self.address_var.get().strip(),
            contacts_mobile=self.mobile_var.get().strip(),
            remake=self.remake_var.get().strip(),
        )

    def _parse_date_range(self) -> Optional[Tuple[date, date]]:
        try:
            s = datetime.strptime(self.start_date_var.get().strip(), "%Y-%m-%d").date()
            e = datetime.strptime(self.end_date_var.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            messagebox.showerror("日期格式错误", "请按 YYYY-MM-DD 格式输入开始日期和结束日期。")
            return None
        if s > e:
            messagebox.showerror("日期范围错误", "开始日期不能晚于结束日期。")
            return None
        return s, e

    def _get_client(self) -> Optional[CostcoInvoiceClient]:
        token = self.token_var.get().strip()
        if not token:
            messagebox.showwarning("缺少 Token", "请先输入 costco-authorization Token，或点击「从 HAR 导入」。")
            return None
        return CostcoInvoiceClient(token=token, device_token=self.device_token_var.get().strip())

    def _refresh_tree(self):
        def _do():
            self.tree.delete(*self.tree.get_children())
            unissued = 0
            issued = 0
            fuel_personal = 0
            unissued_amt = 0.0
            for o in self.orders:
                ch_label = CHANNEL_NAME_MAP.get(o.channel, o.channel or o.order_channel)
                self.tree.insert(
                    "",
                    tk.END,
                    values=(
                        o.trans_time,
                        o.barcode,
                        o.warehouse_name,
                        ch_label,
                        f"{o.trans_amount:.2f}",
                        f"{o.invoiceable_amount:.2f}",
                        o.inv_status_text,
                    ),
                )
                if o.inv_status == "0" and o.invoiceable_amount > 0:
                    unissued += 1
                    unissued_amt += o.invoiceable_amount
                elif o.inv_status == "2":
                    issued += 1
                    if o.channel == "FUELSTATION" and o.invoice_title == "个人":
                        fuel_personal += 1
            self.summary_var.set(
                f"共 {len(self.orders)} 笔订单 | 未开票: {unissued} 笔 (¥{unissued_amt:.2f}) | "
                f"已开票: {issued} 笔（含加油个人票可换开: {fuel_personal} 笔）"
            )

        self.root.after(0, _do)

    # ---------- 配置持久化 ----------
    def _load_config(self):
        if not os.path.exists(CONFIG_FILE):
            return
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            self.token_var.set(cfg.get("token", ""))
            self.device_token_var.set(cfg.get("device_token", ""))
            self.login_mobile_var.set(cfg.get("login_mobile", ""))
            self.export_dir_var.set(cfg.get("export_dir", self.export_dir_var.get()))
            p = cfg.get("profile", {})
            self.title_type_var.set(p.get("title_type", "2"))
            self.invoice_type_var.set(p.get("invoice_type", "02"))
            self.invoice_title_var.set(p.get("invoice_title", ""))
            self.buyer_tax_no_var.set(p.get("buyer_tax_no", ""))
            self.mail_var.set(p.get("mail", ""))
            self.bank_name_var.set(p.get("bank_name", ""))
            self.bank_account_var.set(p.get("bank_account", ""))
            self.address_var.set(p.get("detailed_address", ""))
            self.mobile_var.set(p.get("contacts_mobile", ""))
            self.remake_var.set(p.get("remake", ""))
            self.log(f"已加载本地配置：{os.path.basename(CONFIG_FILE)}")
        except Exception as exc:
            self.log(f"加载配置失败（已忽略）：{exc}")

    def _save_config(self):
        cfg = {
            "token": self.token_var.get().strip(),
            "device_token": self.device_token_var.get().strip(),
            "login_mobile": self.login_mobile_var.get().strip(),
            "export_dir": self.export_dir_var.get().strip(),
            "profile": asdict(self._get_profile()),
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)

    def save_config_clicked(self):
        try:
            self._save_config()
            self.log(f"配置已保存到 {CONFIG_FILE}")
            messagebox.showinfo("保存成功", "认证与发票信息配置已保存到本机。")
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))

    # ---------- 电脑端手动短信登录 ----------
    def open_sms_login_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("开市客短信验证码登录")
        win.geometry("460x245")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()

        frame = ttk.Frame(win, padding=14)
        frame.pack(fill=tk.BOTH, expand=True)

        country_var = tk.StringVar(value="86")
        mobile_var = tk.StringVar(value=self.login_mobile_var.get().strip())
        code_var = tk.StringVar()
        status_var = tk.StringVar(
            value="提示：点击发送验证码后将打开浏览器，请手动完成滑块验证。"
        )
        captcha_server_holder: List[Optional[LocalCaptchaServer]] = [None]

        ttk.Label(frame, text="手机号:").grid(row=0, column=0, sticky=tk.W, pady=6)
        mob_row = ttk.Frame(frame)
        mob_row.grid(row=0, column=1, sticky=tk.EW, pady=6)
        ttk.Label(mob_row, text="+").pack(side=tk.LEFT)
        ttk.Entry(mob_row, textvariable=country_var, width=4).pack(side=tk.LEFT, padx=(2, 6))
        ttk.Entry(mob_row, textvariable=mobile_var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Label(frame, text="验证码:").grid(row=1, column=0, sticky=tk.W, pady=6)
        code_row = ttk.Frame(frame)
        code_row.grid(row=1, column=1, sticky=tk.EW, pady=6)
        ttk.Entry(code_row, textvariable=code_var, width=14).pack(side=tk.LEFT, padx=(0, 8))
        send_btn = ttk.Button(code_row, text="滑块验证并发送短信")
        send_btn.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Label(frame, textvariable=status_var, wraplength=420, foreground="#555").grid(
            row=2, column=0, columnspan=2, sticky=tk.W, pady=(8, 12)
        )

        btn_row = ttk.Frame(frame)
        btn_row.grid(row=3, column=0, columnspan=2, sticky=tk.E)
        login_btn = ttk.Button(btn_row, text="登录并获取 Token")
        login_btn.pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_row, text="关闭", command=lambda: _on_close()).pack(side=tk.RIGHT)
        frame.columnconfigure(1, weight=1)

        def _cleanup_server():
            srv = captcha_server_holder[0]
            if srv is not None:
                srv.close()
                captcha_server_holder[0] = None

        def _on_close():
            _cleanup_server()
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", _on_close)

        def _ensure_device_token() -> str:
            dt = self.device_token_var.get().strip()
            if not dt:
                dt = secrets.token_hex(32)
                self.device_token_var.set(dt)
            return dt

        def _start_countdown(sec: int):
            if not win.winfo_exists():
                return
            if sec > 0:
                send_btn.config(text=f"重新发送 ({sec}s)", state=tk.DISABLED)
                win.after(1000, lambda: _start_countdown(sec - 1))
            else:
                send_btn.config(text="滑块验证并发送短信", state=tk.NORMAL)

        def _on_send():
            mobile = mobile_var.get().strip()
            country = country_var.get().strip() or "86"
            if not re.fullmatch(r"\d{6,15}", mobile):
                messagebox.showwarning("手机号格式错误", "请输入正确的手机号。", parent=win)
                return

            send_btn.config(state=tk.DISABLED, text="等待滑块验证...")
            status_var.set("正在打开默认浏览器，请在网页中手动完成腾讯滑块验证...")

            def _work():
                _cleanup_server()
                srv = LocalCaptchaServer()
                captcha_server_holder[0] = srv
                try:
                    url = srv.start()
                    webbrowser.open(url)
                    res = srv.wait(timeout=180.0)
                    if not res or not res.get("ok"):
                        if win.winfo_exists():
                            win.after(0, lambda: status_var.set("滑块验证超时或已取消，可点击按钮重试。"))
                            win.after(0, lambda: send_btn.config(state=tk.NORMAL, text="滑块验证并发送短信"))
                        return

                    if win.winfo_exists():
                        win.after(0, lambda: status_var.set("滑块通过，正在请求发送短信验证码..."))
                    client = CostcoInvoiceClient(token="", device_token=_ensure_device_token())
                    ok, msg = client.send_verify_code(
                        mobile=mobile,
                        ticket=res.get("ticket", ""),
                        randstr=res.get("randstr", ""),
                        country_code=country,
                    )
                    self.log(f"发送短信验证码 ({mobile}): {msg}")
                    if win.winfo_exists():
                        win.after(0, lambda: status_var.set(msg))
                        if ok:
                            win.after(0, lambda: _start_countdown(60))
                        else:
                            win.after(0, lambda: send_btn.config(state=tk.NORMAL, text="滑块验证并发送短信"))
                except Exception as exc:
                    self.log(f"发送短信验证码异常：{exc}")
                    if win.winfo_exists():
                        win.after(0, lambda: status_var.set(f"发送失败：{exc}"))
                        win.after(0, lambda: send_btn.config(state=tk.NORMAL, text="滑块验证并发送短信"))
                finally:
                    _cleanup_server()

            threading.Thread(target=_work, daemon=True).start()

        def _on_login():
            mobile = mobile_var.get().strip()
            country = country_var.get().strip() or "86"
            sms_code = code_var.get().strip()
            if not re.fullmatch(r"\d{6,15}", mobile):
                messagebox.showwarning("手机号格式错误", "请输入正确的手机号。", parent=win)
                return
            if not re.fullmatch(r"\d{4,8}", sms_code):
                messagebox.showwarning("验证码格式错误", "请输入手机收到的短信验证码。", parent=win)
                return

            login_btn.config(state=tk.DISABLED)
            status_var.set("正在提交短信登录...")

            def _work():
                try:
                    client = CostcoInvoiceClient(token="", device_token=_ensure_device_token())
                    ok, token, msg = client.login_with_sms(
                        mobile=mobile, sms_code=sms_code, country_code=country
                    )
                    self.log(f"短信登录 ({mobile}): {msg}")
                    if ok:
                        def _finish():
                            self.token_var.set(token)
                            self.login_mobile_var.set(mobile)
                            self._save_config()
                            messagebox.showinfo("登录成功", f"{msg}\nToken 已自动填入并保存。", parent=win)
                            _on_close()
                        win.after(0, _finish)
                    else:
                        if win.winfo_exists():
                            win.after(0, lambda: status_var.set(f"登录失败：{msg}"))
                            win.after(0, lambda: login_btn.config(state=tk.NORMAL))
                except Exception as exc:
                    self.log(f"短信登录异常：{exc}")
                    if win.winfo_exists():
                        win.after(0, lambda: status_var.set(f"登录异常：{exc}"))
                        win.after(0, lambda: login_btn.config(state=tk.NORMAL))

            threading.Thread(target=_work, daemon=True).start()

        send_btn.config(command=_on_send)
        login_btn.config(command=_on_login)

    # ---------- HAR 导入与校验 ----------
    def import_har_token(self):
        path = filedialog.askopenfilename(
            title="选择抓包 HAR 文件",
            filetypes=[("HAR 抓包文件", "*.har"), ("所有文件", "*.*")],
        )
        if not path:
            return
        try:
            token, dev_token = extract_token_from_har(path)
            if not token:
                messagebox.showwarning("未找到 Token", "该 HAR 文件中未找到 costco-authorization 凭据。")
                return
            self.token_var.set(token)
            if dev_token:
                self.device_token_var.set(dev_token)
            self._save_config()
            self.log(f"已从 {os.path.basename(path)} 导入 Token（长度 {len(token)}）。")
            messagebox.showinfo("导入成功", "已提取并保存 costco-authorization Token，可点击「验证 Token」测试。")
        except Exception as exc:
            messagebox.showerror("导入失败", f"解析 HAR 文件失败：{exc}")

    def verify_token_async(self):
        client = self._get_client()
        if not client:
            return

        def _work():
            self.log("正在验证 Token...")
            ok, msg = client.verify_token()
            self.log(f"Token 验证结果：{msg}")
            if ok:
                self.root.after(0, lambda: messagebox.showinfo("验证通过", msg))
            else:
                self.root.after(0, lambda: messagebox.showerror("验证失败", msg))

        threading.Thread(target=_work, daemon=True).start()

    def validate_info_clicked(self):
        profile = self._get_profile()
        errors, warnings = validate_invoice_profile(profile)
        if errors:
            detail = "\n".join(f"• {e}" for e in errors)
            if warnings:
                detail += "\n\n提示：\n" + "\n".join(f"• {w}" for w in warnings)
            messagebox.showerror("发票信息校验未通过", detail)
        elif warnings:
            detail = "基础校验通过，但有以下建议：\n" + "\n".join(f"• {w}" for w in warnings)
            messagebox.showwarning("发票信息校验通过（有提示）", detail)
        else:
            messagebox.showinfo("校验通过", "所有发票抬头信息格式及税号校验位均正确！")

    def search_company_async(self):
        if self.title_type_var.get() == "1":
            messagebox.showinfo("提示", "当前为个人抬头，无需联网检索企业信息。")
            return
        keyword = self.invoice_title_var.get().strip()
        if len(keyword) < 2:
            messagebox.showwarning("关键词过短", "请在「发票抬头」中输入至少 2 个字的公司名称后再检索。")
            return
        client = self._get_client()
        if not client:
            return

        def _work():
            self.log(f"正在联网检索企业抬头：{keyword}")
            try:
                items = client.search_company_info(keyword)
            except Exception as exc:
                self.log(f"企业抬头检索失败：{exc}")
                self.root.after(0, lambda: messagebox.showerror("检索失败", str(exc)))
                return
            if not items:
                self.log("未检索到匹配企业。")
                self.root.after(0, lambda: messagebox.showinfo("无结果", "未检索到匹配的企业抬头。"))
                return
            self.log(f"检索到 {len(items)} 家匹配企业。")
            self.root.after(0, lambda: self._show_company_picker(items))

        threading.Thread(target=_work, daemon=True).start()

    def _show_company_picker(self, items: List[Dict[str, Any]]):
        win = tk.Toplevel(self.root)
        win.title("选择企业发票信息（点击选中后自动填充）")
        win.geometry("760x360")
        win.transient(self.root)
        win.grab_set()

        cols = ("name", "tax", "bank", "account", "addr")
        tree = ttk.Treeview(win, columns=cols, show="headings")
        for cid, text, w in [
            ("name", "企业名称", 200),
            ("tax", "税号", 160),
            ("bank", "开户行", 150),
            ("account", "银行账号", 130),
            ("addr", "注册地址", 160),
        ]:
            tree.heading(cid, text=text)
            tree.column(cid, width=w)
        tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        for idx, it in enumerate(items):
            tree.insert(
                "",
                tk.END,
                iid=str(idx),
                values=(
                    it.get("companyName", ""),
                    it.get("taxpayerIdentificationCode", ""),
                    it.get("bankName", ""),
                    it.get("accountNumber", ""),
                    it.get("registerAddress", ""),
                ),
            )

        def _apply():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("提示", "请先选择一家企业。", parent=win)
                return
            chosen = items[int(sel[0])]
            self.invoice_title_var.set(chosen.get("companyName") or "")
            self.buyer_tax_no_var.set(chosen.get("taxpayerIdentificationCode") or "")
            if chosen.get("bankName"):
                self.bank_name_var.set(chosen.get("bankName"))
            if chosen.get("accountNumber"):
                self.bank_account_var.set(chosen.get("accountNumber"))
            if chosen.get("registerAddress"):
                self.address_var.set(chosen.get("registerAddress"))
            if chosen.get("mobile"):
                self.mobile_var.set(chosen.get("mobile"))
            self.log(f"已填充企业抬头：{chosen.get('companyName')} ({chosen.get('taxpayerIdentificationCode')})")
            win.destroy()

        tree.bind("<Double-1>", lambda _e: _apply())
        btn_row = ttk.Frame(win, padding=(8, 0, 8, 8))
        btn_row.pack(fill=tk.X)
        ttk.Button(btn_row, text="填充所选企业", command=_apply).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_row, text="取消", command=win.destroy).pack(side=tk.RIGHT)

    # ---------- 核心功能 1：拉取订单并查询开票状态 ----------
    def fetch_orders_async(self):
        if self.busy:
            return
        dr = self._parse_date_range()
        if not dr:
            return
        client = self._get_client()
        if not client:
            return

        start_d, end_d = dr
        ch_sel = self.channel_filter_var.get()
        order_channel = "WH" if "WH" in ch_sel else ("EC" if "EC" in ch_sel else None)

        self.stop_event.clear()
        self.set_busy(True)
        self.progress_var.set(0)

        def _work():
            try:
                self.log(f"开始拉取 {start_d} ~ {end_d} 期间的订单（渠道={ch_sel}）...")
                orders = client.fetch_orders_in_range(
                    start_date=start_d,
                    end_date=end_d,
                    order_channel=order_channel,
                    stop_event=self.stop_event,
                    progress_cb=self.log,
                )
                self.orders = orders
                self._refresh_tree()
                self.log(f"共拉取到 {len(orders)} 笔订单，开始逐笔查询开票状态...")

                total = len(orders)
                for idx, order in enumerate(orders, start=1):
                    if self.stop_event.is_set():
                        self.log("查询已手动停止。")
                        break
                    try:
                        client.query_order_invoice_status(order)
                    except Exception as exc:
                        order.inv_status = "ERR"
                        order.inv_status_text = f"查询失败({exc})"
                        self.log(f"订单 {order.barcode} 查询失败：{exc}")
                    self.root.after(0, lambda v=(idx / max(total, 1)) * 100: self.progress_var.set(v))
                    if idx % 5 == 0 or idx == total:
                        self._refresh_tree()
                    time.sleep(0.1)

                self._refresh_tree()
                self.log("订单状态查询完成。")
            except Exception as exc:
                self.log(f"拉取订单出错：{exc}")
                self.root.after(0, lambda: messagebox.showerror("拉取失败", str(exc)))
            finally:
                self.set_busy(False)

        threading.Thread(target=_work, daemon=True).start()

    # ---------- 核心功能 2：为所有未开票订单批量开发票 ----------
    def batch_issue_async(self):
        if self.busy:
            return
        client = self._get_client()
        if not client:
            return

        profile = self._get_profile()
        errors, warnings = validate_invoice_profile(profile)
        if errors:
            messagebox.showerror(
                "发票信息校验未通过",
                "请先修正以下问题再开票：\n" + "\n".join(f"• {e}" for e in errors),
            )
            return

        targets = [o for o in self.orders if o.inv_status == "0" and o.invoiceable_amount > 0]
        if not targets:
            messagebox.showinfo("无需开票", "当前列表中没有可开票的未开票订单（请先点击「拉取订单并查状态」）。")
            return

        total_amt = sum(o.invoiceable_amount for o in targets)
        inv_type_name = INVOICE_TYPE_MAP.get(profile.invoice_type, profile.invoice_type)
        warn_text = ("\n\n注意：\n" + "\n".join(f"• {w}" for w in warnings)) if warnings else ""
        confirm_msg = (
            f"即将为 {len(targets)} 笔未开票订单批量申请开具发票：\n\n"
            f"• 合计金额：¥{total_amt:.2f}\n"
            f"• 发票类型：{inv_type_name}\n"
            f"• 发票抬头：{profile.invoice_title}\n"
            f"• 纳税人识别号：{profile.buyer_tax_no or '(个人无税号)'}\n"
            f"• 接收邮箱：{profile.mail or '(未填)'}"
            f"{warn_text}\n\n确认提交开票吗？"
        )
        if not messagebox.askyesno("确认批量开票", confirm_msg):
            return

        self._save_config()
        self.stop_event.clear()
        self.set_busy(True)
        self.progress_var.set(0)

        def _work():
            ok_cnt = 0
            fail_cnt = 0
            total = len(targets)
            try:
                self.log(f"开始批量开票，共 {total} 笔...")
                for idx, order in enumerate(targets, start=1):
                    if self.stop_event.is_set():
                        self.log("批量开票已手动停止。")
                        break
                    try:
                        ok, msg = client.issue_invoice(order, profile)
                        if ok:
                            ok_cnt += 1
                            order.inv_status = "2"
                            order.invoiceable_amount = 0.0
                            order.inv_status_text = "已开票(本次开具)"
                            self.log(f"[{idx}/{total}] 成功 {order.barcode} (¥{order.trans_amount:.2f}) -> {msg}")
                        else:
                            fail_cnt += 1
                            order.inv_status_text = f"开票失败({msg})"
                            self.log(f"[{idx}/{total}] 失败 {order.barcode} -> {msg}")
                    except Exception as exc:
                        fail_cnt += 1
                        order.inv_status_text = f"开票异常({exc})"
                        self.log(f"[{idx}/{total}] 异常 {order.barcode} -> {exc}")

                    self.root.after(0, lambda v=(idx / max(total, 1)) * 100: self.progress_var.set(v))
                    self._refresh_tree()
                    time.sleep(0.5)

                summary = f"批量开票完成：成功 {ok_cnt} 笔，失败 {fail_cnt} 笔。"
                self.log(summary)
                self.root.after(0, lambda: messagebox.showinfo("批量开票完成", summary))
            finally:
                self.set_busy(False)

        threading.Thread(target=_work, daemon=True).start()

    # ---------- 核心功能 2B：加油站个人发票批量换开为公司发票 ----------
    def batch_reissue_fuel_async(self):
        if self.busy:
            return
        client = self._get_client()
        if not client:
            return

        profile = self._get_profile()
        if profile.title_type != "2":
            messagebox.showwarning("请先选择企业抬头", "加油单换开为公司发票时，请将「抬头类型」设为「企业/单位」。")
            return

        errors, warnings = validate_invoice_profile(profile)
        if errors:
            messagebox.showerror(
                "发票信息校验未通过",
                "请先修正以下问题再换开：\n" + "\n".join(f"• {e}" for e in errors),
            )
            return

        targets = [
            o
            for o in self.orders
            if o.channel == "FUELSTATION" and o.inv_status == "2" and o.invoice_title == "个人"
        ]
        if not targets:
            messagebox.showinfo(
                "无可换开加油单",
                "当前列表中没有「已开票且抬头为个人」的加油站订单（请先点击「拉取订单并查状态」）。",
            )
            return

        total_amt = sum(o.trans_amount for o in targets)
        inv_type_name = INVOICE_TYPE_MAP.get(profile.invoice_type, profile.invoice_type)
        warn_text = ("\n\n注意：\n" + "\n".join(f"• {w}" for w in warnings)) if warnings else ""
        confirm_msg = (
            f"即将为 {len(targets)} 笔加油站「个人」发票批量申请换开为公司发票：\n\n"
            f"• 合计金额：¥{total_amt:.2f}\n"
            f"• 发票类型：{inv_type_name}\n"
            f"• 目标抬头：{profile.invoice_title}\n"
            f"• 纳税人识别号：{profile.buyer_tax_no}\n"
            f"• 接收邮箱：{profile.mail or '(未填)'}\n"
            f"• 说明：每笔订单最多支持自助换开 3 次。"
            f"{warn_text}\n\n确认提交批量换开吗？"
        )
        if not messagebox.askyesno("确认加油票批量换开", confirm_msg):
            return

        self._save_config()
        self.stop_event.clear()
        self.set_busy(True)
        self.progress_var.set(0)

        def _work():
            ok_cnt = 0
            fail_cnt = 0
            total = len(targets)
            try:
                self.log(f"开始批量换开加油站个人发票，共 {total} 笔...")
                for idx, order in enumerate(targets, start=1):
                    if self.stop_event.is_set():
                        self.log("批量换开已手动停止。")
                        break
                    try:
                        eligible, reason = client.check_replacement_eligible(
                            order.barcode, referer=order.invoice_url
                        )
                        if not eligible:
                            fail_cnt += 1
                            order.inv_status_text = f"不可换开({reason})"
                            self.log(f"[{idx}/{total}] 跳过 {order.barcode} -> {reason}")
                        else:
                            ok, msg = client.issue_invoice(order, profile, re_invoicing=True)
                            if ok:
                                ok_cnt += 1
                                order.invoice_title = profile.invoice_title
                                order.inv_status_text = f"已换开({profile.invoice_title})"
                                self.log(
                                    f"[{idx}/{total}] 换开成功 {order.barcode} (¥{order.trans_amount:.2f}) -> {msg}"
                                )
                            else:
                                fail_cnt += 1
                                order.inv_status_text = f"换开失败({msg})"
                                self.log(f"[{idx}/{total}] 换开失败 {order.barcode} -> {msg}")
                    except Exception as exc:
                        fail_cnt += 1
                        order.inv_status_text = f"换开异常({exc})"
                        self.log(f"[{idx}/{total}] 换开异常 {order.barcode} -> {exc}")

                    self.root.after(0, lambda v=(idx / max(total, 1)) * 100: self.progress_var.set(v))
                    self._refresh_tree()
                    time.sleep(0.5)

                summary = f"加油票批量换开完成：成功 {ok_cnt} 笔，失败 {fail_cnt} 笔。"
                self.log(summary)
                self.root.after(0, lambda: messagebox.showinfo("批量换开完成", summary))
            finally:
                self.set_busy(False)

        threading.Thread(target=_work, daemon=True).start()

    # ---------- 核心功能 3：导出所有已开发票 PDF + Excel 汇总 ----------
    def export_invoices_async(self):
        if self.busy:
            return
        client = self._get_client()
        if not client:
            return

        targets = [o for o in self.orders if o.inv_status == "2"]
        if not targets:
            messagebox.showinfo("无已开发票", "当前列表中没有已开票订单（请先拉取订单或完成开票）。")
            return

        out_dir = self.export_dir_var.get().strip()
        if not out_dir:
            messagebox.showwarning("缺少导出目录", "请先选择导出目录。")
            return
        os.makedirs(out_dir, exist_ok=True)
        self._save_config()

        self.stop_event.clear()
        self.set_busy(True)
        self.progress_var.set(0)

        start_s = self.start_date_var.get().strip()
        end_s = self.end_date_var.get().strip()

        def _work():
            downloaded = 0
            skipped = 0
            failed = 0
            excel_rows: List[List[Any]] = []
            total = len(targets)

            try:
                self.log(f"开始导出 {total} 笔已开票订单的 PDF 到 {out_dir} ...")
                for idx, order in enumerate(targets, start=1):
                    if self.stop_event.is_set():
                        self.log("导出已手动停止。")
                        break
                    try:
                        inv_list = client.get_invoice_info(order.barcode, referer=order.invoice_url)
                    except Exception as exc:
                        failed += 1
                        self.log(f"[{idx}/{total}] 获取发票详情失败 {order.barcode}: {exc}")
                        excel_rows.append([
                            order.trans_time, order.barcode, order.warehouse_name,
                            CHANNEL_NAME_MAP.get(order.channel, order.channel),
                            order.trans_amount, "", "", "", "", "", f"获取详情失败: {exc}", "",
                        ])
                        continue

                    if not inv_list:
                        failed += 1
                        self.log(f"[{idx}/{total}] {order.barcode} 暂无发票记录（刚开票可能需要等待几秒重试）。")
                        excel_rows.append([
                            order.trans_time, order.barcode, order.warehouse_name,
                            CHANNEL_NAME_MAP.get(order.channel, order.channel),
                            order.trans_amount, "", "", "", "", "", "暂无发票记录", "",
                        ])
                        continue

                    for inv in inv_list:
                        inv_id = str(inv.get("id") or "")
                        inv_title = str(inv.get("invoiceTitle") or "")
                        inv_amt = float(inv.get("invoiceAmount") or 0.0)
                        inv_time = str(inv.get("transactionTime") or "")
                        inv_type = INVOICE_TYPE_MAP.get(str(inv.get("invoiceType") or ""), str(inv.get("invoiceType") or ""))
                        date_part = (order.trans_time[:10] or "unknown").replace("-", "")
                        fname = sanitize_filename(
                            f"{date_part}_{order.warehouse_name}_{inv_amt:.2f}_{order.barcode}_{inv_id}.pdf"
                        )
                        fpath = os.path.join(out_dir, fname)

                        if os.path.exists(fpath) and os.path.getsize(fpath) > 1024:
                            skipped += 1
                            status_note = "已存在跳过"
                            used_url = str(inv.get("url") or "")
                            self.log(f"[{idx}/{total}] 已存在跳过：{fname}")
                        else:
                            pdf_bytes, info_url = client.download_invoice_pdf(inv, referer=order.invoice_url)
                            if pdf_bytes:
                                with open(fpath, "wb") as f:
                                    f.write(pdf_bytes)
                                downloaded += 1
                                status_note = "下载成功"
                                used_url = info_url
                                self.log(f"[{idx}/{total}] 已保存：{fname} ({len(pdf_bytes)} B)")
                            else:
                                failed += 1
                                status_note = f"下载失败: {info_url}"
                                used_url = str(inv.get("url") or "")
                                fname = ""
                                self.log(f"[{idx}/{total}] 下载失败 {order.barcode} (id={inv_id}): {info_url}")

                        excel_rows.append([
                            order.trans_time,
                            order.barcode,
                            order.warehouse_name,
                            CHANNEL_NAME_MAP.get(order.channel, order.channel),
                            order.trans_amount,
                            inv_title,
                            inv_type,
                            inv_amt,
                            inv_time,
                            fname,
                            status_note,
                            used_url,
                        ])

                    self.root.after(0, lambda v=(idx / max(total, 1)) * 100: self.progress_var.set(v))
                    time.sleep(0.15)

                # 导出 Excel 汇总表
                xlsx_name = sanitize_filename(f"开市客发票汇总_{start_s}_{end_s}.xlsx")
                xlsx_path = os.path.join(out_dir, xlsx_name)
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "开市客发票汇总"
                ws.append([
                    "交易时间", "交易号", "门店", "渠道", "订单金额",
                    "发票抬头", "发票类型", "开票金额", "开票时间",
                    "PDF文件名", "导出状态", "下载链接",
                ])
                for r in excel_rows:
                    ws.append(r)
                wb.save(xlsx_path)

                summary = (
                    f"导出完成！\n"
                    f"新下载 PDF：{downloaded} 个\n"
                    f"已存在跳过：{skipped} 个\n"
                    f"失败：{failed} 个\n"
                    f"汇总表：{xlsx_path}"
                )
                self.log(summary.replace("\n", " | "))
                self.root.after(0, lambda: messagebox.showinfo("导出完成", summary))
            except Exception as exc:
                self.log(f"导出过程异常：{exc}")
                self.root.after(0, lambda: messagebox.showerror("导出失败", str(exc)))
            finally:
                self.set_busy(False)

        threading.Thread(target=_work, daemon=True).start()


def main():
    root = tk.Tk()
    CostcoInvoiceApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
