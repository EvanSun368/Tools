#!/usr/bin/env python3
"""从 SpeedCat 加密的 Clash/mihomo 配置提取明文。

用法:
    python speedcat_clash.py
    python speedcat_clash.py <加密文件> <明文输出>

默认读取 %APPDATA%\\SpeedCat\\SpeedCat 下的 config.yaml 和 profiles\\*.yaml，
在本脚本同目录写出 speedcat.*.decrypted.yaml。
输出文件含节点密码，不要外传或提交到仓库。

磁盘格式来自 SpeedCatCore：重复 XOR，再标准 Base64，再 AES-256-GCM
（前 12 字节是 nonce，其余是密文和 tag）。密钥是该客户端里固定的。
"""

from __future__ import annotations

import base64
import hashlib
import os
import re
import sys
from pathlib import Path

from cryptography.hazmat.primitives.ciphers.aead import AESGCM

XOR_KEY = b"K9#mP2$vLq8@nR5!wX3^tY7&hZ4*uB6%eC0"
AES_KEY = hashlib.sha256(b"7c94f2199560dbabf0aae89ebbf5f900").digest()
_NONCE_LEN = 12


def extract_clash_config(data: bytes) -> bytes:
    if not data:
        raise ValueError("加密文件是空的")
    xored = bytes(b ^ XOR_KEY[i % len(XOR_KEY)] for i, b in enumerate(data))
    compact = re.sub(rb"\s+", b"", xored)
    try:
        raw = base64.b64decode(compact, validate=True)
    except Exception as exc:
        raise ValueError("XOR 之后不是合法的 Base64") from exc
    if len(raw) < _NONCE_LEN + 16:
        raise ValueError("AES-GCM 数据太短")
    try:
        plain = AESGCM(AES_KEY).decrypt(raw[:_NONCE_LEN], raw[_NONCE_LEN:], None)
    except Exception as exc:
        raise ValueError("AES-GCM 解密失败") from exc
    if not any(marker in plain for marker in (b"proxies:", b"proxy-groups:", b"mixed-port:", b"rules:")):
        raise ValueError("解密结果里没有 Clash 配置段")
    return plain


def _default_data_dir() -> Path:
    appdata = os.environ.get("APPDATA")
    if not appdata:
        raise FileNotFoundError("没有 APPDATA，请改用「加密文件 明文输出」两个参数")
    return Path(appdata) / "SpeedCat" / "SpeedCat"


def _output_name(src: Path, data_dir: Path) -> str:
    if src.name.lower() == "config.yaml" and src.parent == data_dir:
        return "speedcat.config.decrypted.yaml"
    return f"speedcat.{src.stem}.decrypted.yaml"


def _summarize(path: Path, text: str) -> None:
    types: dict[str, int] = {}
    for kind in re.findall(r'(?:"type"|type)\s*:\s*"?([A-Za-z0-9_+-]+)', text):
        types[kind] = types.get(kind, 0) + 1
    kind_text = ", ".join(f"{name} {count}" for name, count in sorted(types.items())) or "none"
    print(f"wrote {path}")
    print(f"bytes {path.stat().st_size}")
    print(f"types {kind_text}")


def _write_one(src: Path, dest: Path) -> None:
    plain = extract_clash_config(src.read_bytes())
    dest.write_bytes(plain)
    _summarize(dest, plain.decode("utf-8"))


def main() -> None:
    script_dir = Path(__file__).resolve().parent
    if len(sys.argv) > 2:
        _write_one(Path(sys.argv[1]), Path(sys.argv[2]))
        return
    if len(sys.argv) == 2:
        raise SystemExit("用法: python speedcat_clash.py [<加密文件> <明文输出>]")

    data_dir = _default_data_dir()
    sources = []
    config = data_dir / "config.yaml"
    if config.is_file():
        sources.append(config)
    profiles = data_dir / "profiles"
    if profiles.is_dir():
        sources.extend(sorted(p for p in profiles.glob("*.yaml") if p.is_file()))
    if not sources:
        raise SystemExit(f"没有找到配置: {data_dir}")
    for src in sources:
        _write_one(src, script_dir / _output_name(src, data_dir))


if __name__ == "__main__":
    main()
