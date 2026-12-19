"""《统计研究》适配课程论文自动化格式与数据规范质检脚本。

扫描 paper/draft.md 与 outputs/tables/*.csv，检查：
1. 中文摘要字数（300～500 字）及是否误用 ①②③；
2. 整数位超过 5 位或小数位超过 4 位的数值；
3. 年份区间误用 '-'/'～'，或非年份范围误用 '-'/'、'；
4. 表头或表格标题误写“单位”二字；
5. 正文夹注与文后参考文献严格一一对应，且总数 <= 30 条；
6. 全文总字数（<= 18000 字）及课程论文禁用项（JEL/中图分类号/基金星号）。
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path
from typing import List, Set, Tuple

CIRCLED_NUMS = "①②③④⑤⑥⑦⑧⑨⑩"


def count_effective_chars(text: str) -> int:
    """统计中文文章有效字符数（去除空白与 Markdown 标记符号）。"""
    cleaned = re.sub(r"[#>*`|\-\s]", "", text)
    return len(cleaned)


def extract_abstract_zh(text: str) -> str | None:
    """提取中文内容提要/摘要段落文本。"""
    m = re.search(
        r"(?:^|\n)(?:\*\*|#+)?\s*(?:内容提要|摘\s*要)\s*[：:]?(?:\*\*)?\s*(.+?)(?=\n\s*(?:\*\*|#+)?\s*关键词|\n\s*Abstract|\n\s*#|\Z)",
        text,
        flags=re.DOTALL,
    )
    if not m:
        return None
    return m.group(1).strip()


def extract_references_section(text: str) -> Tuple[str, List[str]]:
    """分离正文与文后参考文献列表。"""
    m = re.search(r"(?:^|\n)#+\s*参考文献\s*\n(.*)$", text, flags=re.DOTALL)
    if not m:
        m = re.search(r"(?:^|\n)\*\*参考文献\*\*\s*\n(.*)$", text, flags=re.DOTALL)
    if not m:
        return text, []
    body = text[: m.start()]
    ref_block = m.group(1).strip()
    entries = [
        line.strip()
        for line in ref_block.splitlines()
        if line.strip() and not line.strip().startswith("<!--")
    ]
    return body, entries


def parse_ref_key(entry: str) -> Tuple[str, str] | None:
    """从文后参考文献条目中提取 (第一作者姓/名, 年份)。"""
    cleaned = re.sub(r"^\[\d+\]\s*", "", entry).strip()
    year_m = re.search(r"[,，.\s]((?:19|20)\d{2}[a-z]?)(?:[:：\.,\s]|$|\()", cleaned)
    if not year_m:
        return None
    year = year_m.group(1)

    # 第一作者：取第一个逗号或句点前内容
    first_part = re.split(r"[，,．.]", cleaned, maxsplit=1)[0].strip()
    # 英文如 "Zhang J" -> 取姓 "Zhang"
    if re.match(r"^[A-Za-z][A-Za-z\-]+(\s+[A-Za-z]{1,3})+$", first_part):
        author_key = first_part.split()[0]
    else:
        author_key = first_part
    return author_key, year


def extract_intext_citations(body: str) -> Set[Tuple[str, str]]:
    """提取正文中的作者-年份夹注，如 张三（2021）、（张三，2021）、Zhang和Li（2020）。"""
    citations: Set[Tuple[str, str]] = set()
    # 模式 1: 作者（年份） / 甲和乙（年份） / 甲等（年份）
    p1 = re.finditer(
        r"([A-Za-z\u4e00-\u9fff·\-]{1,20}?)(?:等|和[A-Za-z\u4e00-\u9fff·\-]{1,15})?[（(]((?:19|20)\d{2}[a-z]?)[)）]",
        body,
    )
    skip_words = {"式", "表", "图", "见", "第", "注", "即", "年"}
    for m in p1:
        author = m.group(1).strip()
        year = m.group(2)
        if not author or author[-1] in skip_words or re.fullmatch(r"\d+", author):
            continue
        # 剔除前缀常见连接词
        author = re.sub(r"^(?:见|如|据|参考|参见|根据|由|与|及|和)", "", author).strip()
        if author:
            citations.add((author, year))

    # 模式 2: （作者，年份；作者2，年份2）
    p2 = re.finditer(r"[（(]([^()（）]{3,120})[)）]", body)
    for m in p2:
        inner = m.group(1)
        if not re.search(r"(?:19|20)\d{2}", inner):
            continue
        for seg in re.split(r"[;；]", inner):
            seg = seg.strip()
            cm = re.match(
                r"^([A-Za-z\u4e00-\u9fff·\-]{1,20}?)(?:等|和[A-Za-z\u4e00-\u9fff·\-]{1,15})?\s*[,，]\s*((?:19|20)\d{2}[a-z]?)$",
                seg,
            )
            if cm:
                citations.add((cm.group(1).strip(), cm.group(2)))
    return citations


def check_numbers(text: str, source_name: str, errors: List[str], warnings: List[str]) -> None:
    """检查超 5 位整数与超 4 位小数。"""
    # 移除 URL 与 DOI 避免误报
    scrubbed = re.sub(r"https?://\S+", "", text)
    for lineno, line in enumerate(scrubbed.splitlines(), start=1):
        # 跳过公式/YAML/Bib/Markdown 链接
        if line.strip().startswith("http"):
            continue
        for m in re.finditer(r"(?<![\d.])(\d{6,})(?![\d.])", line):
            errors.append(
                f"[{source_name}:{lineno}] 整数超过 5 位 ({m.group(1)})，请按规范改写计量单位（如万元）"
            )
        for m in re.finditer(r"\b\d+\.(\d{5,})\b", line):
            errors.append(
                f"[{source_name}:{lineno}] 小数超过 4 位 ({m.group(0)})，规范要求最多保留 4 位小数"
            )


def check_draft(
    draft_path: Path, max_chars: int = 18000, max_refs: int = 30
) -> Tuple[List[str], List[str]]:
    """校验 paper/draft.md 文本规范。"""
    errors: List[str] = []
    warnings: List[str] = []

    text = draft_path.read_text(encoding="utf-8")

    # 1. 全文总字数（max_chars <= 0 时跳过上限校验）
    total_chars = count_effective_chars(text)
    if max_chars > 0 and total_chars > max_chars:
        errors.append(f"[draft.md] 全文约 {total_chars} 字，超过 {max_chars} 字上限")

    # 2. 禁用适配项检查
    for forbidden in ("中图分类号", "文献标识码", "JEL"):
        if forbidden in text:
            errors.append(f"[draft.md] 出现课程论文省略项关键词: '{forbidden}'")

    # 3. 中文摘要检查
    abstract_zh = extract_abstract_zh(text)
    if abstract_zh is None:
        errors.append("[draft.md] 未检测到中文“内容提要/摘要”段落")
    else:
        abs_len = count_effective_chars(abstract_zh)
        if not (300 <= abs_len <= 500):
            errors.append(f"[draft.md] 中文摘要有效字数为 {abs_len} 字，须在 300～500 字之间")
        found_circled = [ch for ch in CIRCLED_NUMS if ch in abstract_zh]
        if found_circled:
            errors.append(f"[draft.md] 中文摘要内严禁使用带圈序号: {''.join(found_circled)}")

    # 4. 连接号与范围符号检查
    for lineno, line in enumerate(text.splitlines(), start=1):
        # 年份区间误用 '-' 或 '～'
        for m in re.finditer(r"(?:19|20)\d{2}\s*[-~～]\s*(?:19|20)\d{2}", line):
            errors.append(
                f"[draft.md:{lineno}] 年份区间 '{m.group(0)}' 必须使用一字线 '—'（如 2020—2024年）"
            )
        # 百分比或括号列范围误用 '-' 或 '、'
        for m in re.finditer(r"\d+(?:\.\d+)?%\s*[-－]\s*\d+(?:\.\d+)?%", line):
            errors.append(
                f"[draft.md:{lineno}] 百分比范围 '{m.group(0)}' 必须使用波浪线 '～'"
            )
        for m in re.finditer(r"[（(]\d+[)）]\s*[-、]\s*[（(]\d+[)）]", line):
            errors.append(
                f"[draft.md:{lineno}] 序号范围 '{m.group(0)}' 请核查是否应使用波浪线 '～'"
            )

    # 5. 表头“单位”字样检查
    for lineno, line in enumerate(text.splitlines(), start=1):
        if re.search(r"表\s*\d+.*单位\s*[：:]", line) or re.search(r"\|\s*单位\s*[：:]", line):
            errors.append(
                f"[draft.md:{lineno}] 表头右上角括号内禁止出现“单位”二字，应直接写如（%）"
            )

    # 6. 数值位数检查
    check_numbers(text, "draft.md", errors, warnings)

    # 7. 参考文献实引与数量校验
    body, ref_entries = extract_references_section(text)
    if max_refs > 0 and len(ref_entries) > max_refs:
        errors.append(f"[draft.md] 文后参考文献共 {len(ref_entries)} 条，超过 {max_refs} 条上限")

    ref_keys: Set[Tuple[str, str]] = set()
    for idx, entry in enumerate(ref_entries, start=1):
        num_m = re.match(r"^\[(\d+)\]\s+", entry)
        if not num_m:
            errors.append(
                f"[draft.md] 第 {idx} 条参考文献缺少方括号编号 '[{idx}] '（规范要求必须带 [1] 编号）: {entry[:40]}"
            )
        elif int(num_m.group(1)) != idx:
            errors.append(
                f"[draft.md] 第 {idx} 条参考文献编号为 '[{num_m.group(1)}]'，应按顺序连续编号为 '[{idx}]'"
            )
        parsed = parse_ref_key(entry)
        if parsed is None:
            warnings.append(f"[draft.md] 第 {idx} 条参考文献未能自动识别作者与年份: {entry[:40]}")
        else:
            ref_keys.add(parsed)

    cited_keys = extract_intext_citations(body)
    missing_in_refs = cited_keys - ref_keys
    uncited_in_body = ref_keys - cited_keys
    for author, year in sorted(missing_in_refs):
        errors.append(f"[draft.md] 正文引用 '{author}（{year}）' 未在文后参考文献中列出")
    for author, year in sorted(uncited_in_body):
        errors.append(f"[draft.md] 文后参考文献 '{author} ({year})' 未在正文中实引")

    return errors, warnings


def check_csv_tables(tables_dir: Path) -> Tuple[List[str], List[str]]:
    """校验 outputs/tables/*.csv 表头及数值位数规范。"""
    errors: List[str] = []
    warnings: List[str] = []
    if not tables_dir.exists():
        return errors, warnings

    for csv_path in sorted(tables_dir.glob("*.csv")):
        with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = list(csv.reader(f))
        if not reader:
            warnings.append(f"[{csv_path.name}] CSV 文件为空")
            continue
        header = reader[0]
        for col in header:
            if re.search(r"单位\s*[：:]", col):
                errors.append(
                    f"[{csv_path.name}] 表头 '{col}' 含“单位：”字样，违背不出现“单位”二字规范"
                )
        for r_idx, row in enumerate(reader[1:], start=2):
            for cell in row:
                check_numbers(cell, f"{csv_path.name}:{r_idx}", errors, warnings)
    return errors, warnings


def main() -> int:
    parser = argparse.ArgumentParser(description="课程论文格式与数据规范自动化质检")
    parser.add_argument("--draft", default="paper/draft.md", help="论文 Markdown 路径")
    parser.add_argument("--tables-dir", default="outputs/tables", help="结果 CSV 目录")
    parser.add_argument(
        "--max-chars",
        type=int,
        default=18000,
        help="全文最大有效字符数，设为 0 则不限制字数",
    )
    parser.add_argument(
        "--max-refs",
        type=int,
        default=30,
        help="文后参考文献最大条数，设为 0 则不限制条数",
    )
    args = parser.parse_args()

    all_errors: List[str] = []
    all_warnings: List[str] = []

    draft_path = Path(args.draft)
    if draft_path.exists():
        errs, warns = check_draft(
            draft_path, max_chars=args.max_chars, max_refs=args.max_refs
        )
        all_errors.extend(errs)
        all_warnings.extend(warns)
    else:
        all_warnings.append(f"未找到论文草稿 {draft_path}（初始化阶段可忽略，撰写后必检）")

    t_errs, t_warns = check_csv_tables(Path(args.tables_dir))
    all_errors.extend(t_errs)
    all_warnings.extend(t_warns)

    for w in all_warnings:
        print(f"WARN: {w}")
    for e in all_errors:
        print(f"ERROR: {e}")

    if all_errors:
        print(f"\n质检未通过：发现 {len(all_errors)} 项错误，{len(all_warnings)} 项提示。")
        return 1
    print(f"\n质检通过：0 项错误，{len(all_warnings)} 项提示。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
