# -*- coding: utf-8 -*-
"""
miaonav 图标批量下载脚本（headless 版，无需 GUI）
- 数据源：json/pintree.json（全量，1211 个链接）
- 输出：assets/logo/{域名}.png（已存在则跳过）
- 多 API 兜底：google -> yandex -> duckduckgo -> icon.horse
  （已剔除失效的 faviconkit；≤70 字节占位图自动跳过继续下一个 API）
用法：python download_icons.py [--force] [--limit N]
      --force  忽略已存在，强制重下
      --limit  只处理前 N 个域名（调试用）
"""
import argparse
import io
import json
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

import requests

ROOT = Path(__file__).resolve().parent
LOGO_DIR = ROOT / "assets" / "logo"
JSON_PATH = ROOT / "json" / "pintree.json"
ICON_EXTS = (".png", ".jpg", ".gif", ".webp", ".ico")

API_ENDPOINTS = [
    # 国内可用优先（favicon.im 对 .cn 域名效果好，yandex / icon.horse 国内直连通）
    "https://favicon.im/{}",
    "https://favicon.yandex.net/favicon/{}/256",
    "https://icon.horse/icon/{}",
    # 国外源放后面（国内可能被墙，超时短、快速跳过）
    "https://icons.duckduckgo.com/ip3/{}.ico",
    "https://www.google.com/s2/favicons?domain={}&sz=256",
]
DOMESTIC_COUNT = 3       # 前 N 个为国内可用源（超时 10s），其余国外源超时 5s
MIN_SIZE = 70          # ≤70 字节视为占位图（1x1 透明像素），跳过
SLEEP_SEC = 0.3       # 礼貌限速

session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
})


def logo_key(url):
    """从链接提取图标文件名 key：保留 www、去端口、转小写。"""
    if not url:
        return ""
    try:
        netloc = urlparse(url).netloc
        return netloc.split(":")[0].lower() if netloc else ""
    except Exception:
        return ""


def is_image_bytes(content):
    if content[:4] == b"\x89PNG" or content[:3] == b"\xff\xd8\xff":
        return True
    if content[:6] in (b"GIF87a", b"GIF89a"):
        return True
    if content[:4] in (b"\x00\x00\x01\x00", b"\x00\x00\x02\x00"):
        return True
    if content[:4] == b"RIFF" and content[8:12] == b"WEBP":
        return True
    head = content[:256].lstrip().lower()
    return head.startswith(b"<?xml") or head.startswith(b"<svg") or b"<svg" in head


def get_favicon_url(domain):
    """依次尝试各 API，返回 (url, content)；占位图/非图片自动跳过。
    国内源超时 10s，国外源超时 5s（被墙时快速跳过）。"""
    for i, api_url in enumerate(API_ENDPOINTS):
        try:
            timeout = 10 if i < DOMESTIC_COUNT else 5
            resp = session.get(api_url.format(domain), timeout=timeout)
            if resp.status_code != 200 or not resp.content:
                continue
            content = resp.content
            ctype = resp.headers.get("content-type", "").lower()
            if len(content) <= MIN_SIZE:
                print(f"    占位图跳过 {domain} ({len(content)}B, {api_url.split('/')[2]})")
                continue
            if "image" in ctype or "octet-stream" in ctype or is_image_bytes(content):
                return api_url.format(domain), content
        except Exception:
            continue
    return None, None


def save_as_png(key, content):
    """统一转 PNG；Pillow 缺失或 SVG 等无法转换时按原始格式回退。"""
    LOGO_DIR.mkdir(parents=True, exist_ok=True)
    if content[:4] == b"\x89PNG":
        path = LOGO_DIR / f"{key}.png"
        path.write_bytes(content)
        return path
    try:
        from PIL import Image as PILImage
        img = PILImage.open(io.BytesIO(content))
        if img.mode not in ("RGBA", "RGB"):
            img = img.convert("RGBA")
        path = LOGO_DIR / f"{key}.png"
        img.save(path, "PNG")
        return path
    except Exception:
        ext = ".png"
        if content[:4] in (b"\x00\x00\x01\x00", b"\x00\x00\x02\x00"):
            ext = ".ico"
        elif content[:4] == b"RIFF" and content[8:12] == b"WEBP":
            ext = ".webp"
        path = LOGO_DIR / f"{key}{ext}"
        path.write_bytes(content)
        return path


def existing_icon(key):
    for ext in ICON_EXTS:
        p = LOGO_DIR / f"{key}{ext}"
        if p.is_file():
            return p
    return None


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--force", action="store_true", help="忽略已存在，强制重下")
    parser.add_argument("--limit", type=int, default=0, help="只处理前 N 个域名")
    args = parser.parse_args()

    data = json.loads(JSON_PATH.read_text(encoding="utf-8"))

    def walk(ns):
        for x in ns:
            if x.get("type") == "link":
                yield x.get("url", "")
            else:
                yield from walk(x.get("children", []))

    keys, seen = [], set()
    for url in walk(data):
        k = logo_key(url)
        if k and k not in seen:
            seen.add(k)
            keys.append(k)

    if args.limit > 0:
        keys = keys[: args.limit]

    todo = [k for k in keys if args.force or not existing_icon(k)]
    skipped = len(keys) - len(todo)
    print(f"共 {len(keys)} 个唯一域名；已有 {skipped} 个跳过，待下载 {len(todo)} 个")

    ok = fail = 0
    failed = []
    for n, key in enumerate(todo, 1):
        url, content = get_favicon_url(key)
        if not content:
            fail += 1
            failed.append(key)
            print(f"[{n}/{len(todo)}] FAIL {key}")
        else:
            try:
                path = save_as_png(key, content)
                size = path.stat().st_size
                if size <= MIN_SIZE:
                    path.unlink(missing_ok=True)
                    fail += 1
                    failed.append(key)
                    print(f"[{n}/{len(todo)}] FAIL {key} (转换后过小 {size}B)")
                else:
                    ok += 1
                    print(f"[{n}/{len(todo)}] OK   {key} -> {path.name} ({size}B)")
            except Exception as e:
                fail += 1
                failed.append(key)
                print(f"[{n}/{len(todo)}] FAIL {key}: {e}")
        time.sleep(SLEEP_SEC)

    print(f"\n完成：成功 {ok} / 失败 {fail} / 跳过 {skipped}（共 {len(keys)}）")
    if failed:
        out = LOGO_DIR / "failed_downloads.txt"
        out.write_text("域名/key\n" + "\n".join(failed) + "\n", encoding="utf-8")
        print(f"失败清单：{out}")


if __name__ == "__main__":
    main()
