#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_resume.py — 简历双格式生成器（HTML + DOCX）

输入：一个简历 JSON 文件（结构见 README 与 SKILL.md）
输出：与输入同目录下的同名 .html（A4 可打印）和 .docx（Word/WPS 可编辑）

用法：
    python build_resume.py <resume.json> [--out-dir <dir>] [--accent <color>]

JSON 结构（所有字段均可选，缺省字段自动跳过）：
{
  "name": "张三",                       # 姓名（缺少则输出警告）
  "job_target": "高级后端工程师",        # 求职方向
  "city": "深圳", "phone": "138...", "email": "a@b.com", "website": "github.com/x",
  "summary": "6 年后端开发经验，主导过……",
  "skills": [{"category": "编程语言", "items": "Python / Go / Java"}, ...],
  "experience": [
    {"company": "某公司", "title": "高级工程师", "period": "2020.06 - 至今",
     "points": ["**系统架构设计：**主导高并发支付系统，日均 100万+ 交易", "..."]},
    ...
  ],
  "projects": [
    {"name": "某项目", "role": "负责人", "period": "2021-2022",
     "points": ["**结果：**..."]},
    ...
  ],
  "education": [{"school": "某大学", "degree": "硕士", "major": "计算机", "period": "2014-2017"}],
  "certifications": ["PMP", "CET-6"]
}

分点支持 **加粗：** 语法：开头的「**加粗概括：**」会被渲染为粗体，其余为普通文本。
"""

import argparse
import html
import json
import os
import re
import subprocess
import sys

# 默认配色（与参考规范一致：主文本深灰 / 辅助灰 / 重点深蓝）
DEFAULT_ACCENT = "#003366"
BOLD_PATTERN = re.compile(r"\*\*(.+?)\*\*", re.S)


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------

def ensure_docx_dependency():
    """确保 python-docx 可用，缺失时自动安装。"""
    try:
        import docx  # noqa: F401
        return
    except ImportError:
        pass
    print("[build_resume] 正在安装 python-docx ...")
    py = sys.executable
    subprocess.check_call([py, "-m", "pip", "install", "--quiet", "python-docx"])
    import docx  # noqa: F401


def parse_bold(text: str):
    """把 '**加粗：**普通内容' 解析为 [(bold, segment), ...] 片段列表。"""
    parts = []
    last = 0
    for m in BOLD_PATTERN.finditer(text):
        if m.start() > last:
            parts.append((False, text[last:m.start()]))
        parts.append((True, m.group(1)))
        last = m.end()
    if last < len(text):
        parts.append((False, text[last:]))
    return parts if parts else [(False, text)]


def safe_json_load(path: str) -> dict:
    """读取并校验 JSON，支持 UTF-8（含 BOM）。"""
    with open(path, "r", encoding="utf-8-sig") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("JSON 根节点必须是对象")
    return data


def resolve_out_dir(json_path: str, out_dir: str | None) -> str:
    base = os.path.dirname(os.path.abspath(json_path)) if not out_dir else out_dir
    os.makedirs(base, exist_ok=True)
    return base


def slugify(name: str, fallback: str = "resume") -> str:
    name = re.sub(r"[\\/:*?\"<>|\s]+", "_", name or "").strip("_")
    return name or fallback


def find_value(d: dict, *keys) -> str:
    for k in keys:
        v = d.get(k)
        if isinstance(v, str) and v.strip():
            return v.strip()
    return ""


# ---------------------------------------------------------------------------
# HTML 渲染
# ---------------------------------------------------------------------------

def render_html(data: dict, accent: str) -> str:
    e = html.escape
    accent_css = e(accent)
    lines = []

    # 头部
    name = e(find_value(data, "name") or "[姓名]")
    head_parts = []
    for k in ("job_target", "city", "phone", "email", "website"):
        v = find_value(data, k)
        if v:
            head_parts.append(e(v))
    head_line = "  |  ".join(head_parts)

    summary = find_value(data, "summary")
    summary_html = f'<p class="summary">{e(summary)}</p>' if summary else ""

    lines.append(f"""
<div class="resume">
  <header class="head">
    <h1>{name}</h1>
    <div class="meta">{head_line}</div>
    {summary_html}
  </header>
""")

    # 专业技能
    skills = data.get("skills") or []
    if skills:
        lines.append('<section class="sec"><h2>专业技能</h2><div class="skills">')
        for s in skills:
            cat = find_value(s, "category")
            items = find_value(s, "items", "content")
            if not items:
                continue
            label = f"<span class='cat'>{e(cat)}</span>：" if cat else ""
            lines.append(f'<p>{label}{e(items)}</p>')
        lines.append("</div></section>")

    # 工作经历
    exp = data.get("experience") or []
    if exp:
        lines.append('<section class="sec"><h2>工作经历</h2>')
        for job in exp:
            company = find_value(job, "company")
            title = find_value(job, "title", "position")
            period = find_value(job, "period", "time")
            head = " · ".join(x for x in (e(company), e(title)) if x)
            lines.append(
                f'<div class="item"><div class="row"><span class="name">{head}</span>'
                f'<span class="period">{e(period)}</span></div>'
            )
            lines.append('<ul class="pts">')
            for p in (job.get("points") or []):
                if not isinstance(p, str) or not p.strip():
                    continue
                line_html = ""
                for bold, seg in parse_bold(p):
                    line_html += f"<b>{e(seg)}</b>" if bold else e(seg)
                lines.append(f"<li>{line_html}</li>")
            lines.append("</ul></div>")
        lines.append("</section>")

    # 项目经验
    projects = data.get("projects") or []
    if projects:
        lines.append('<section class="sec"><h2>项目经验</h2>')
        for prj in projects:
            nm = find_value(prj, "name")
            role = find_value(prj, "role")
            period = find_value(prj, "period")
            head = " · ".join(x for x in (e(nm), e(role)) if x)
            lines.append(
                f'<div class="item"><div class="row"><span class="name">{head}</span>'
                f'<span class="period">{e(period)}</span></div>'
            )
            lines.append('<ul class="pts">')
            for p in (prj.get("points") or []):
                if not isinstance(p, str) or not p.strip():
                    continue
                line_html = ""
                for bold, seg in parse_bold(p):
                    line_html += f"<b>{e(seg)}</b>" if bold else e(seg)
                lines.append(f"<li>{line_html}</li>")
            lines.append("</ul></div>")
        lines.append("</section>")

    # 教育背景
    edu = data.get("education") or []
    if edu:
        lines.append('<section class="sec"><h2>教育背景</h2>')
        for s in edu:
            school = find_value(s, "school")
            degree = find_value(s, "degree")
            major = find_value(s, "major")
            period = find_value(s, "period")
            left = " · ".join(x for x in (e(school), e(degree), e(major)) if x)
            lines.append(
                f'<div class="item"><div class="row"><span class="name">{left}</span>'
                f'<span class="period">{e(period)}</span></div></div>'
            )
        lines.append("</section>")

    # 认证 / 荣誉
    certs = data.get("certifications") or []
    certs = [c for c in certs if isinstance(c, str) and c.strip()]
    if certs:
        lines.append('<section class="sec"><h2>证书与荣誉</h2><p class="certs">')
        lines.append("  ·  ".join(e(c) for c in certs))
        lines.append("</p></section>")

    lines.append("</div>")

    css = f"""
    * {{ margin: 0; padding: 0; box-sizing: border-box; }}
    body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", "PingFang SC", sans-serif;
            color: #333333; background: #f5f5f5; line-height: 1.55; font-size: 13px; }}
    .resume {{ max-width: 820px; margin: 24px auto; background: #FFFFFF; padding: 42px 50px;
               box-shadow: 0 2px 12px rgba(0,0,0,.08); }}
    .head h1 {{ font-size: 26px; color: #111111; letter-spacing: 1px; margin-bottom: 6px; }}
    .head .meta {{ color: #666666; font-size: 13px; margin-bottom: 12px; }}
    .summary {{ color: #444444; font-size: 13.5px; margin-top: 4px; }}
    .sec {{ margin-top: 22px; }}
    .sec h2 {{ font-size: 15px; color: {accent_css}; border-bottom: 2px solid {accent_css};
              padding-bottom: 4px; margin-bottom: 12px; letter-spacing: 1px; }}
    .skills p {{ margin: 3px 0; }}
    .skills .cat {{ font-weight: 600; color: #111111; }}
    .item {{ margin-bottom: 14px; }}
    .item .row {{ display: flex; justify-content: space-between; align-items: baseline; }}
    .item .name {{ font-weight: 600; color: #111111; font-size: 13.5px; }}
    .item .period {{ color: #666666; font-size: 12px; white-space: nowrap; }}
    .pts {{ margin: 6px 0 0 18px; }}
    .pts li {{ margin: 3px 0; }}
    .certs {{ color: #444444; }}
    @media print {{
      body {{ background: #fff; }}
      .resume {{ box-shadow: none; margin: 0; max-width: none; padding: 20mm 18mm; }}
      @page {{ size: A4; margin: 0; }}
    }}
    @media (max-width: 640px) {{
      .resume {{ padding: 22px 18px; }}
      .item .row {{ flex-direction: column; }}
    }}
    """

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{e(find_value(data, "name") or "简历")} - 个人简历</title>
<style>{css}</style>
</head>
<body>
{''.join(lines)}
</body>
</html>"""


# ---------------------------------------------------------------------------
# DOCX 渲染（python-docx）
# ---------------------------------------------------------------------------

def set_cn_font(run, name="Microsoft YaHei", size=None, bold=None, color=None):
    """统一设置中英文字体（东亚字体需设置 eastAsia）。"""
    from docx.shared import Pt, RGBColor
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts")
    if rfonts is None:
        from docx.oxml.ns import qn
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color:
        if isinstance(color, str):
            run.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
        else:
            run.font.color.rgb = color


def render_docx(data: dict, out_path: str, accent: str):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_LINE_SPACING

    doc = Document()
    # A4 页面
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)

    # 默认样式
    style = doc.styles["Normal"]
    style.font.name = "Microsoft YaHei"
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", "Microsoft YaHei"
    )

    accent_rgb = RGBColor.from_string(accent.lstrip("#"))

    # 名称 + 求职方向
    name = find_value(data, "name") or "[姓名]"
    p = doc.add_paragraph()
    set_cn_font(p.add_run(name), size=22, bold=True, color="#111111")
    p.paragraph_format.space_after = Pt(2)

    job_target = find_value(data, "job_target")
    if job_target:
        p = doc.add_paragraph()
        set_cn_font(p.add_run(job_target), size=12, bold=True, color=accent_rgb)
        p.paragraph_format.space_after = Pt(2)

    # 联系方式一行
    contacts = [find_value(data, k) for k in ("city", "phone", "email", "website")]
    contacts = [c for c in contacts if c]
    if contacts:
        p = doc.add_paragraph()
        set_cn_font(p.add_run("  |  ".join(contacts)), size=9.5, color="#666666")
        p.paragraph_format.space_after = Pt(6)

    # 职业总结
    summary = find_value(data, "summary")
    if summary:
        p = doc.add_paragraph()
        set_cn_font(p.add_run(summary), size=10.5, color="#444444")
        p.paragraph_format.space_after = Pt(8)

    def add_section_title(text):
        p = doc.add_paragraph()
        r = p.add_run(text)
        set_cn_font(r, size=13, bold=True, color=accent_rgb)
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        # 下边框
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        ppr = p._p.get_or_add_pPr()
        pbdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "2")
        bottom.set(qn("w:color"), accent.lstrip("#"))
        pbdr.append(bottom)
        ppr.append(pbdr)

    def add_heading_line(left: str, right: str = ""):
        p = doc.add_paragraph()
        if left:
            set_cn_font(p.add_run(left), size=11, bold=True, color="#111111")
        if right:
            p.add_run("\t")
            set_cn_font(p.add_run(right), size=10, color="#666666")
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        return p

    def add_bullet_points(points, size=10.5):
        for pt in points:
            if not isinstance(pt, str) or not pt.strip():
                continue
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.space_after = Pt(1)
            # 手工圆点（避免依赖 numbering 定义）
            set_cn_font(p.add_run("•  "), size=size, color="#333333")
            for bold, seg in parse_bold(pt):
                set_cn_font(p.add_run(seg), size=size, bold=bold, color="#333333")

    # 专业技能
    skills = data.get("skills") or []
    if skills:
        add_section_title("专业技能")
        for s in skills:
            cat = find_value(s, "category")
            items = find_value(s, "items", "content")
            if not items:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1)
            if cat:
                set_cn_font(p.add_run(cat + "："), size=10.5, bold=True, color="#111111")
            set_cn_font(p.add_run(items), size=10.5, color="#333333")

    # 工作经历
    exp = data.get("experience") or []
    if exp:
        add_section_title("工作经历")
        for job in exp:
            left = " · ".join(x for x in (
                find_value(job, "company"), find_value(job, "title", "position")) if x)
            add_heading_line(left, find_value(job, "period", "time"))
            add_bullet_points(job.get("points") or [])

    # 项目经验
    projects = data.get("projects") or []
    if projects:
        add_section_title("项目经验")
        for prj in projects:
            left = " · ".join(x for x in (
                find_value(prj, "name"), find_value(prj, "role")) if x)
            add_heading_line(left, find_value(prj, "period"))
            add_bullet_points(prj.get("points") or [])

    # 教育背景
    edu = data.get("education") or []
    if edu:
        add_section_title("教育背景")
        for s in edu:
            left = " · ".join(x for x in (
                find_value(s, "school"), find_value(s, "degree"), find_value(s, "major")) if x)
            add_heading_line(left, find_value(s, "period"))

    # 证书荣誉
    certs = [c for c in (data.get("certifications") or []) if isinstance(c, str) and c.strip()]
    if certs:
        add_section_title("证书与荣誉")
        p = doc.add_paragraph()
        set_cn_font(p.add_run("  ·  ".join(certs)), size=10.5, color="#333333")

    doc.save(out_path)


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="简历双格式生成器（HTML + DOCX）")
    ap.add_argument("json_path", help="简历 JSON 文件路径")
    ap.add_argument("--out-dir", default=None, help="输出目录（默认与 JSON 同目录）")
    ap.add_argument("--accent", default=None, help="主题强调色，如 #003366")
    args = ap.parse_args()

    if not os.path.isfile(args.json_path):
        sys.exit(f"[build_resume] 找不到 JSON 文件: {args.json_path}")

    data = safe_json_load(args.json_path)
    theme = data.get("theme") or {}
    accent = args.accent or theme.get("accent") or DEFAULT_ACCENT

    base = slugify(find_value(data, "name") or "resume", "resume")
    out_dir = resolve_out_dir(args.json_path, args.out_dir)
    html_path = os.path.join(out_dir, base + ".html")
    docx_path = os.path.join(out_dir, base + ".docx")

    with open(html_path, "w", encoding="utf-8") as f:
        f.write(render_html(data, accent))
    print(f"[build_resume] HTML 已生成: {html_path}")

    ensure_docx_dependency()
    render_docx(data, docx_path, accent)
    print(f"[build_resume] DOCX 已生成: {docx_path}")

    missing = []
    if not find_value(data, "name"):
        missing.append("姓名")
    if not data.get("experience"):
        missing.append("工作经历")
    if not data.get("education"):
        missing.append("教育背景")
    if missing:
        print(f"[build_resume] 提示：缺少必填字段：{', '.join(missing)}（已用占位符生成，建议补充）")
    print(f"[build_resume] 完成。共生成 2 个文件。")


if __name__ == "__main__":
    main()
