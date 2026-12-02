#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_listing.py - 亚马逊 Listing 字段自动化硬校验（2026 规范，全平台通用）

零第三方依赖，兼容 Windows / macOS / Linux（Python 3.8+）。
与 check-listing.ps1 保持 100% 规则一致，且彻底规避 PowerShell 数组传参坑。

用法示例：
  python scripts/check_listing.py --path listing-fields.json \
      --brand-terms "Square D" QO Homeline \
      --forbidden-brands Siemens Eaton Murray GE

退出码：0 = 通过（允许 WARN），1 = 存在至少 1 项 FAIL。
"""
import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import List


def parse_list_args(values: List[str]) -> List[str]:
    """同时支持空格分隔多参数与逗号分隔字符串。"""
    items: List[str] = []
    for raw in values or []:
        for part in raw.split(","):
            s = part.strip()
            if s:
                items.append(s)
    return items


def get_words(text: str) -> List[str]:
    return re.findall(r"[a-z0-9]+", text.lower())


def has_unicode_so(text: str) -> bool:
    return any(unicodedata.category(ch) == "So" for ch in text)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Amazon Listing 字段硬校验脚本（2026 规范，跨平台通用）"
    )
    parser.add_argument(
        "--path", "-Path", dest="path", default="listing-fields.json",
        help="待校验的 listing-fields.json 路径"
    )
    parser.add_argument(
        "--brand-terms", "-BrandTerms", dest="brand_terms", nargs="*", default=[],
        help="允许出现但前面必须紧接 'compatible with' / 'replacement for' 的第三方品牌词"
    )
    parser.add_argument(
        "--forbidden-brands", "-ForbiddenBrands", dest="forbidden_brands", nargs="*", default=[],
        help="不适配/禁用的第三方品牌词（前端文案出现即 FAIL）"
    )
    parser.add_argument("--max-title", "-MaxTitle", type=int, default=75, help="标题字符上限（默认 75）")
    parser.add_argument("--max-highlight", "-MaxHighlight", type=int, default=125, help="商品亮点字符上限（默认 125）")
    parser.add_argument("--max-bullet", "-MaxBullet", type=int, default=500, help="单条五点字符上限（默认 500）")
    parser.add_argument("--max-st-bytes", "-MaxSearchTermsBytes", type=int, default=250, help="后台 ST UTF-8 字节上限（默认 250）")
    parser.add_argument(
        "--extra-banned-words", "-ExtraBannedWords", dest="extra_banned_words", nargs="*", default=[],
        help="额外自定义禁用词"
    )
    args = parser.parse_args()

    json_path = Path(args.path)
    if not json_path.is_file():
        print(f"[FAIL] file not found: {json_path}")
        return 1

    try:
        # 使用 utf-8-sig 自动兼容 Windows 记事本可能写入的 UTF-8 BOM
        data = json.loads(json_path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        print(f"[FAIL] invalid JSON in {json_path}: {exc}")
        return 1

    brand_terms = parse_list_args(args.brand_terms)
    forbidden_brands = parse_list_args(args.forbidden_brands)
    extra_banned = parse_list_args(args.extra_banned_words)

    fail_count = 0
    warn_count = 0

    def fail(msg: str) -> None:
        nonlocal fail_count
        print(f"[FAIL] {msg}")
        fail_count += 1

    def warn(msg: str) -> None:
        nonlocal warn_count
        print(f"[WARN] {msg}")
        warn_count += 1

    def ok(msg: str) -> None:
        print(f"[PASS] {msg}")

    # ---------- 1. Title ----------
    title = str(data.get("title") or "")
    if not title.strip():
        fail("Title: empty")
    else:
        if len(title) > args.max_title:
            fail(f"Title: {len(title)} chars (> {args.max_title})")
        else:
            ok(f"Title: {len(title)} chars (<= {args.max_title})")

        if re.search(r"[!\$\?_\{\}\^\u00AC\u00A6]", title):
            fail("Title: forbidden character")
        else:
            ok("Title: no forbidden characters (! $ ? _ { } ^)")

        if re.search(r"[\.\,\;\:\-]$", title.rstrip()):
            fail("Title: ends with punctuation")

        caps = re.findall(r"\b[A-Z]{4,}\b", title)
        if caps:
            fail("Title: all-caps word(s): " + ", ".join(caps))

        word_counts = {}
        for w in get_words(title):
            word_counts[w] = word_counts.get(w, 0) + 1
        for k, v in word_counts.items():
            if v > 2:
                fail(f"Title: word '{k}' repeated {v} times (> 2)")
        ok("Title: word repetition checked")

        nums = re.findall(r'\b[1-9]\b(?![\s\-/]*(?:in|ft|mm|cm|amp|a|v|w|x|"|#|/))', title, flags=re.I)
        if nums:
            warn("Title: digit(s) 1-9 should usually be spelled out unless a measurement: " + ", ".join(nums))

    # ---------- 2. Highlights ----------
    highlights = [str(x) for x in (data.get("highlights") or [])]
    if len(highlights) < 1:
        warn("Highlights: none")
    if len(highlights) > 3:
        warn(f"Highlights: {len(highlights)} groups (2 is recommended)")
    for idx, h in enumerate(highlights, start=1):
        if len(h) > args.max_highlight:
            fail(f"Highlight {idx}: {len(h)} chars (> {args.max_highlight})")
        else:
            ok(f"Highlight {idx}: {len(h)} chars (<= {args.max_highlight})")
        if re.search(r"[\.\!\?]$", h.rstrip()):
            fail(f"Highlight {idx}: ends with punctuation")
        if re.search(r",.*,.*,", h):
            ok(f"Highlight {idx}: comma-separated phrases")
        else:
            warn(f"Highlight {idx}: expected comma-separated phrases (at least 3)")

    # ---------- 3. Bullets ----------
    bullets = [str(x) for x in (data.get("bullets") or [])]
    if len(bullets) != 5:
        warn(f"Bullets: {len(bullets)} (expected 5)")
    labels = {}
    for idx, b in enumerate(bullets, start=1):
        m = re.match(r"^([A-Za-z][A-Za-z0-9 /&\'\-]{0,30}):\s*(\S)", b)
        if m:
            label, first = m.group(1), m.group(2)
            labels[label.lower()] = labels.get(label.lower(), 0) + 1
            if re.match(r"^[A-Z]$", first):
                ok(f"Bullet {idx}: label '{label}' -> uppercase first letter")
            else:
                fail(f"Bullet {idx}: first letter after '{label}:' must be uppercase (got '{first}')")
            if re.match(r"^[a-z]", label):
                warn(f"Bullet {idx}: label '{label}' starts lowercase")
        else:
            fail(f"Bullet {idx}: missing 'Label: ' prefix")

        if len(b) < 10:
            fail(f"Bullet {idx}: {len(b)} chars (< 10)")
        elif len(b) > args.max_bullet:
            fail(f"Bullet {idx}: {len(b)} chars (> {args.max_bullet})")
        else:
            ok(f"Bullet {idx}: {len(b)} chars (10-{args.max_bullet})")

        if re.search(r"[\.\!\?]$", b.rstrip()):
            fail(f"Bullet {idx}: ends with punctuation")
        if re.search(r"\.\s+[A-Z]", b):
            warn(f"Bullet {idx}: period followed by capital; use semicolon for multiple sentences")

    for k, v in labels.items():
        if v > 1:
            fail(f"Bullet: label '{k}' reused {v} times")

    # ---------- 4. Global text checks ----------
    front_parts = [title] + highlights + bullets
    text_all = "\n".join(front_parts)
    description = str(data.get("description") or "")

    literal_banned = [
        "free shipping", "best seller", "hot item", "100% quality",
        "money back", "lifetime warranty", "best quality",
    ] + extra_banned
    for w in literal_banned:
        if re.search(re.escape(w), text_all, flags=re.I):
            fail(f"Banned text: '{w}'")

    regex_banned = [
        r"\bguarantee[ds]?\b", r"\bwarrant(?:y|ies)\b", r"\brefund\b",
        r"\breplacement\b(?!\s+for\b)",
        r"\bUL\b", r"\bETL\b", r"\bCSA\b", r"\bFCC\b", r"\bcertified\b", r"\blisted\b",
        r"\bcode compliant\b", r"\binspector approved\b",
        r"\bbetter than\b", r"\bunlike other", r"\bmost kits\b", r"#1",
        r"\bNA\b", r"\bn/a\b", r"\bTBD\b",
    ]
    for pat in regex_banned:
        for m in re.finditer(pat, text_all, flags=re.I):
            warn(f"Risky phrase: '{m.group(0)}'")

    if re.search(r"[\u2122\u00AE\u00A9\u00B1\u007E]", text_all):
        fail("Trademark/special symbol found (TM, (R), (C), +/-, ~)")
    if has_unicode_so(text_all):
        warn("Symbol/emoji character found")

    full_front_and_desc = text_all + "\n" + description
    if re.search(r"(?i)(?<!not a )transfer switch", full_front_and_desc):
        warn("Positive 'transfer switch' found; only 'not a transfer switch' is safe")

    for bad in forbidden_brands:
        pat = r"(?<![A-Za-z0-9])" + re.escape(bad) + r"(?![A-Za-z0-9])"
        flags = 0 if re.fullmatch(r"[A-Z]{1,4}", bad) else re.I
        if re.search(pat, full_front_and_desc, flags=flags):
            fail(f"Forbidden brand '{bad}' appears in front-end copy")

    # ---------- 5. Brand prefix: only 'compatible with' / 'replacement for' ----------
    if brand_terms:
        sorted_brands = sorted(brand_terms, key=len, reverse=True)
        brand_alt = "|".join(re.escape(b) for b in sorted_brands)
        # 剔除描述中含 trademark 的免责声明句
        desc_sentences = re.split(r"(?<=[\.\n])", description)
        desc_body = "".join(s for s in desc_sentences if not re.search(r"trademark", s, flags=re.I))

        fields = (
            [("Title", title)]
            + [("Highlight", h) for h in highlights]
            + [("Bullet", b) for b in bullets]
            + [("Description", desc_body)]
        )
        bad_prefix = 0
        brand_regex = re.compile(rf"\b(?:{brand_alt})\b", flags=re.I)
        # 允许同组品牌之间用空格、and、or、/、, 连接（如 Compatible with Square D QO and Homeline）
        strip_tail_brand_group = re.compile(
            rf"(?:{brand_alt})(?:\s*(?:\band\b|\bor\b|/|,)\s*|\s*)$", flags=re.I
        )

        for field_name, txt in fields:
            for m in brand_regex.finditer(txt):
                pre = txt[: m.start()].rstrip()
                # 逐层向前剥离紧邻的同组品牌词及连接词，定位到品牌组最前面的引导词
                while True:
                    old = pre
                    pre = strip_tail_brand_group.sub("", pre).rstrip()
                    if pre == old:
                        break
                if not re.search(r"(?:compatible with|replacement for)$", pre, flags=re.I):
                    s0 = max(0, m.start() - 30)
                    snippet = txt[s0 : min(len(txt), s0 + 60)]
                    fail(
                        f"{field_name}: brand '{m.group(0)}' must follow 'compatible with' "
                        f"or 'replacement for': ...{snippet}..."
                    )
                    bad_prefix += 1

        if bad_prefix == 0:
            ok("Brand prefix: every brand mention follows 'compatible with' / 'replacement for'")

    # ---------- 6. Description ----------
    if description:
        if len(description) > 2000:
            fail(f"Description: {len(description)} chars (> 2000)")
        else:
            ok(f"Description: {len(description)} chars (<= 2000)")
        if brand_terms and not re.search(r"trademark", description, flags=re.I):
            warn("Description: no trademark disclaimer sentence")

    # ---------- 7. Search Terms ----------
    st = str(data.get("searchTerms") or "")
    if st:
        byte_len = len(st.encode("utf-8"))
        if byte_len > args.max_st_bytes:
            fail(f"SearchTerms: {byte_len} bytes (> {args.max_st_bytes})")
        else:
            ok(f"SearchTerms: {byte_len} bytes (<= {args.max_st_bytes})")
        if "," in st:
            warn("SearchTerms: contains comma; use spaces")
        if re.search(r"[^\x20-\x7E]", st):
            warn("SearchTerms: non-ASCII characters found")
        title_words = set(get_words(title))
        dup = sorted({w for w in get_words(st) if w in title_words})
        if dup:
            warn("SearchTerms: words already in title (no extra weight): " + ", ".join(dup))

    print()
    print(f"Result: {fail_count} fail, {warn_count} warn")
    return 1 if fail_count > 0 else 0


if __name__ == "__main__":
    sys.exit(main())
