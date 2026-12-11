"""Verify that every organisation and person name in the deck is fictional.

Strategy: mask every whitelisted (fictional) name, then look at what is left.

1. company check  - any remaining CJK run ending in a company suffix
                    (精工/医疗/智造/新材/生物/数据/科技/集团/...) is suspicious;
2. person check   - any remaining CJK run of 2-3 characters that directly follows
                    a person title (导师/复核人/认证官/负责人/...) is suspicious;
3. label check    - values behind 企业：/公司：/姓名： labels are suspicious.
Everything found must be in the whitelist built from deck_content.ROSTER.

Usage:  python scripts/check_fiction.py [--pptx PATH]
Final line:
  RESULT: PASS names=NN outside_whitelist=0
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import _blocklist as B  # noqa: E402
import deck_content as C  # noqa: E402

DEFAULT_PPTX = ROOT / "deck" / "member-manager-training-deck.pptx"

MASK = "\u25cf"  # a non-CJK placeholder that cannot join a CJK run

COMPANY_RE = re.compile(
    r"[\u4e00-\u9fa5]{2,6}(?:精工|医疗|智造|新材|生物|数据|科技|集团|实业|"
    r"制造|药业|电子|能源|软件|物流|传媒|保险|银行|地产|食品|股份)"
)
TITLE = (r"(?:会员成功经理|会员经理|导师|主管|总监|复核人|审核人|认证官|发起人|"
         r"跟进人|负责人|联系人|签字人|商务负责人|项目经理)")
# A name is normally delimited by punctuation, but it can also be followed
# directly by the verb describing what the person does.
VERB_TAIL = r"(?:负责|跟进|提交|发起|所在|名下|对接|处理|加入|入职|兼任|分管)"
BOUNDARY = r"(?=[\s，。、；：（）()「」/]|$|" + VERB_TAIL + r")"
PERSON_RE = re.compile(TITLE + r"[：:\s]{0,2}([\u4e00-\u9fa5]{2,3})" + BOUNDARY)
LABEL_RE = re.compile(
    r"(?:企业|公司|姓名|真实姓名)(?:名称|全称)?\s*[：:]\s*([\u4e00-\u9fa5]{2,8})" + BOUNDARY
)

# Common business words that can follow a title without being a person name.
NON_NAME_WORDS = {
    "签字", "确认", "复核", "审核", "出具", "出单", "动作", "方式", "条款", "变动",
    "复述", "名单", "视角", "口径", "判断", "记录", "信息", "数据", "字段", "页面",
    "工具", "助手", "流程", "节点", "计划", "方案", "规则", "边界", "权限", "队列",
    "可见", "负责", "跟进", "联系", "提交", "通过", "拒绝", "撤回", "指派",
}

# Head words that turn a suffix match into an ordinary noun, not a company.
HEAD_STOPWORDS = {
    "经营", "示例", "真实", "业务", "交易", "销售", "财务", "会员", "客户", "企业",
    "行业", "供应", "合作", "目标", "同业", "所有", "各项", "核心", "基础", "历史",
}


def deck_text(path: Path) -> str:
    from pptx import Presentation

    prs = Presentation(str(path))
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                parts.append(shape.text_frame.text)
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            parts.append(cell.text)
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                parts.append(notes)
    return "\n".join(parts)


def mask_names(text: str, names) -> str:
    masked = text
    for name in sorted(names, key=len, reverse=True):
        masked = masked.replace(name, MASK * len(name))
    return masked


def extract_names(text: str, whitelist: set[str]) -> set[str]:
    found: set[str] = set(whitelist & set(re.findall("|".join(map(re.escape, whitelist)), text)))
    # A known real organisation or person anywhere in the text is a finding.
    found |= {e for e in B.REAL_ENTITIES if e in text}
    leftover = mask_names(text, whitelist)

    for m in COMPANY_RE.finditer(leftover):
        token = m.group(0)
        head = token[:-2]
        if head in HEAD_STOPWORDS or any(head.endswith(w) for w in HEAD_STOPWORDS):
            continue
        found.add(token)
    for m in PERSON_RE.finditer(leftover):
        token = m.group(1)
        if token in NON_NAME_WORDS or token in {n[-2:] for n in whitelist}:
            continue
        found.add(token)
    for m in LABEL_RE.finditer(leftover):
        token = m.group(1)
        if token not in NON_NAME_WORDS:
            found.add(token)
    return found


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", default=str(DEFAULT_PPTX))
    ap.add_argument("--text-file", default=None,
                    help="scan this plain-text file instead of the PPTX (used by tests)")
    args = ap.parse_args(argv)

    whitelist = set(C.ROSTER["companies"]) | set(C.ROSTER["people"])
    if args.text_file:
        text = Path(args.text_file).read_text(encoding="utf-8")
    else:
        text = deck_text(Path(args.pptx))
    found = extract_names(text, whitelist)
    outside = sorted(n for n in found if n not in whitelist)

    for n in sorted(found):
        print(f"  {'ok ' if n in whitelist else 'BAD'} {n}")
    for n in outside:
        print(f"  outside: {n}")
    real = [n for n in found if n in B.REAL_ENTITIES]
    if real:
        print(f"  real entity hit: {real}")

    total = len(found)
    print(f"names={total} outside_whitelist={len(outside)}")
    if outside:
        print(f"RESULT: FAIL names={total} outside_whitelist={len(outside)}")
        return 1
    print(f"RESULT: PASS names={total} outside_whitelist=0")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
