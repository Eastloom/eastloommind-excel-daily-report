"""东织AI / Eastloommind — https://eastloommind.com/.

Self-contained, escaped draft reports and explicit human review records.
"""

import csv
from datetime import datetime, timezone
from decimal import Decimal
import hashlib
import html
import io
import json
import os
from pathlib import Path
import tempfile

from . import __version__
from .core import build_summary
from .xlsx import InputError


NOTICE = "人工复核责任留痕；不是数字签名或身份验证。哈希用于绑定版本及防止误用过期材料，不提供抗恶意篡改保证。"


def json_bytes(value: dict) -> bytes:
    return (json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + "\n").encode("utf-8")


def _margin(value: str | None) -> str:
    return "不可计算（销售额为零）" if value is None else f"{Decimal(value) * 100:.2f}%"


def _escape(value) -> str:
    return html.escape(str(value), quote=True)


def _md(value) -> str:
    return _escape(value).replace("\\", "\\\\").replace("|", "\\|").replace("`", "\\`").replace("\r", " ").replace("\n", "<br>")


def render_html(summary: dict) -> str:
    esc = _escape
    totals, counts, brand = summary["totals"], summary["counts"], summary["brand"]
    warning = summary["result_status"] == "needs_attention"
    cards = "".join(f'<div class="metric"><span>{label}</span><strong>{esc(value)}</strong><small>{unit}</small></div>' for label, value, unit in [
        ("完成订单", counts["completed_orders"], "单"), ("销售额", totals["sales"], "元"), ("成本", totals["cost"], "元"),
        ("毛利", totals["gross_profit"], "元"), ("毛利率", _margin(totals["gross_margin"]), "毛利 / 销售额"),
    ])
    channels = "".join(f'<tr><th scope="row">{esc(row["channel"])}</th><td>{row["completed_orders"]}</td><td>{row["sales"]}</td><td>{row["cost"]}</td><td>{row["gross_profit"]}</td><td>{esc(_margin(row["gross_margin"]))}</td></tr>' for row in summary["channels"])
    if not channels:
        channels = '<tr><td colspan="6">本次无符合口径的完成订单</td></tr>'
    issue_rows = []
    for issue in summary["issues"]:
        reasons = "".join(f'<div>{esc(reason)}</div>' for reason in issue["reasons"])
        issue_rows.append(f'<tr><td>{issue["excel_row"]}</td><td>{esc(issue["order_id"])}</td><td class="issue-reasons">{reasons}</td></tr>')
    table_hint = '<p class="table-hint">宽表可横向滚动查看，亦可聚焦后使用方向键。</p>'
    issues = f'{table_hint}<div class="table-scroll" tabindex="0" role="region" aria-label="异常明细，可横向滚动"><table class="issues-table"><thead><tr><th scope="col">Excel行号</th><th scope="col">订单号原值</th><th scope="col">整行排除原因</th></tr></thead><tbody>{"".join(issue_rows)}</tbody></table></div>' if issue_rows else '<p class="muted">未发现数据异常。仍需人工核对来源、业务口径与异常处理。</p>'
    rules = "".join(f'<li>{esc(rule)}</li>' for rule in summary["rules"])
    return f'''<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light"><title>{esc(summary["target_date"])} 经营日报 · 东织AI</title>
<style>
:root{{--ink:#162b35;--muted:#526671;--teal:#136c64;--line:#d6e2e4;--paper:#fff;--soft:#f0f6f5;--warning:#8b380c;--warning-bg:#fff0e0;--pending:#fff6d8}}
*{{box-sizing:border-box}}body{{margin:0;background:#eaf0f2;color:var(--ink);font:16px/1.65 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif}}main{{max-width:1180px;margin:32px auto;background:var(--paper);border:1px solid var(--line);border-radius:20px;overflow:hidden;box-shadow:0 14px 40px #16323b12}}header{{padding:34px 40px;background:#173d43;color:white}}.brand{{font-size:14px;letter-spacing:.08em;color:#bde4d9}}h1{{margin:10px 0 6px;font-size:32px;line-height:1.3}}header p{{margin:0;color:#d3e5e5}}article{{padding:28px 40px 38px}}h2{{margin:30px 0 12px;font-size:21px}}.status{{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:20px}}.badge{{display:inline-block;background:var(--pending);color:#71520d;border:1px solid #e7cd79;padding:7px 13px;border-radius:9px;font-weight:650}}.quality{{background:{'var(--warning-bg)' if warning else 'var(--soft)'};color:{'var(--warning)' if warning else 'var(--teal)'};border:1px solid {'#edbc90' if warning else '#bfddd5'};border-radius:9px;padding:10px 14px;font-weight:650;margin-bottom:22px}}.metrics{{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px}}.metric{{border:1px solid var(--line);border-radius:12px;padding:18px 15px;background:#fbfdfd}}.metric span,.metric small{{display:block;color:var(--muted)}}.metric strong{{display:block;font-size:25px;line-height:1.3;margin:8px 0;overflow-wrap:anywhere;font-variant-numeric:tabular-nums}}.metric small{{font-size:12px}}.audit{{margin:17px 0;color:var(--muted);font-size:14px}}.table-scroll{{overflow-x:auto}}table{{width:100%;border-collapse:collapse;font-size:14px}}th,td{{padding:12px 14px;border-bottom:1px solid var(--line);text-align:right;vertical-align:top;overflow-wrap:anywhere}}thead{{background:var(--soft)}}th:first-child,td:first-child{{text-align:left}}th{{font-weight:600}}li{{margin:7px 0}}ol{{padding-left:24px}}.muted{{color:var(--muted)}}.source{{background:var(--soft);padding:18px 20px;border-radius:10px;font-size:14px;overflow-wrap:anywhere}}.hash{{font-family:ui-monospace,SFMono-Regular,Consolas,monospace;font-size:12px}}footer{{padding:22px 40px;border-top:1px solid var(--line);font-size:13px;color:var(--muted)}}a{{color:var(--teal)}}@media(max-width:850px){{main{{margin:12px;border-radius:14px}}header,article,footer{{padding:24px}}.metrics{{grid-template-columns:repeat(2,minmax(0,1fr))}}h1{{font-size:27px}}}}@media print{{body{{background:white}}main{{margin:0;border:0;box-shadow:none;max-width:none}}header{{background:white;color:var(--ink);border-bottom:2px solid var(--teal)}}header p,.brand{{color:var(--muted)}}.metrics{{grid-template-columns:repeat(5,minmax(0,1fr))}}.metric{{break-inside:avoid}}thead{{display:table-header-group}}tr{{break-inside:avoid}}}}
.table-hint{{font-size:13px;color:var(--muted);margin:0 0 8px}}.table-scroll{{max-width:100%;overscroll-behavior-x:contain}}.table-scroll:focus-visible{{outline:3px solid var(--teal);outline-offset:3px}}.channels-table{{min-width:650px}}.issues-table{{min-width:650px}}.channels-table td{{white-space:nowrap;overflow-wrap:normal;font-variant-numeric:tabular-nums}}.issues-table td:first-child{{width:100px;white-space:nowrap;overflow-wrap:normal}}.issues-table td:nth-child(2){{width:150px;white-space:nowrap;overflow-wrap:normal;text-align:left}}.issues-table td:nth-child(3){{text-align:left;white-space:normal;overflow-wrap:break-word}}.issues-table th{{text-align:left}}.issue-reasons>div+div{{margin-top:6px}}@media print{{.table-hint{{display:none}}.table-scroll{{overflow:visible}}}}
</style></head><body><main><header><div class="brand">东织AI · Eastloommind / 经营数据示例</div><h1>{esc(summary["target_date"])} 经营日报</h1><p>AI业务工作流智能体的确定性取数、校验与复核基础模块 · v{esc(summary["generator_version"])}</p></header>
<article><div class="status"><span class="badge">待人工复核</span><span class="badge">{'数据需处理' if warning else '数据校验通过'}</span></div>
<div class="quality">{esc(summary["result_label"])}</div><section aria-label="经营指标"><div class="metrics">{cards}</div></section>
<p class="audit">输入 {counts["input_rows"]} 行 · 校验通过 {counts["valid_rows"]} 行 · 异常排除 {counts["invalid_rows"]} 行 · 目标日已取消 {counts["cancelled_rows"]} 行 · 其他日期 {counts["other_date_rows"]} 行。金额单位：人民币元。</p>
<h2>按渠道汇总</h2>{table_hint}<div class="table-scroll" tabindex="0" role="region" aria-label="渠道汇总，可横向滚动"><table class="channels-table"><thead><tr><th scope="col">渠道</th><th scope="col">完成订单</th><th scope="col">销售额</th><th scope="col">成本</th><th scope="col">毛利</th><th scope="col">毛利率</th></tr></thead><tbody>{channels}</tbody></table></div>
<h2>异常与Excel行号</h2>{issues}<h2>统计口径</h2><ol>{rules}</ol>
<h2>来源与复核</h2><div class="source">输入文件：{esc(summary["source"]["filename"])}<br>SHA256：<span class="hash">{esc(summary["source"]["sha256"])}</span><br>生成程序：东织AI / Eastloommind v{esc(summary["generator_version"])}<br>请填写review.json，再运行check-review；零异常且人工核对完整后才生成review-record.json。<br>{esc(NOTICE)}</div>
<p class="muted">本示例离线运行，无大模型调用；不是完整自主智能体。模拟示例不代表客户交付或实际节时证明。</p></article>
<footer>{esc(brand["company"])} · {esc(brand["name"])} / {esc(brand["en"])} · <a href="https://eastloommind.com/">https://eastloommind.com/</a><br>本文件自包含，可离线阅读；官网链接仅在主动点击时访问。</footer></main></body></html>
'''


def render_markdown(summary: dict) -> str:
    totals, counts = summary["totals"], summary["counts"]
    lines = [f'# {summary["target_date"]} 经营日报', '', '**东织AI / Eastloommind · 待人工复核**', '',
             f'**{summary["result_label"]}**', '',
             '| 完成订单 | 销售额（元） | 成本（元） | 毛利（元） | 毛利率 |', '| ---: | ---: | ---: | ---: | ---: |',
             f'| {counts["completed_orders"]} | {totals["sales"]} | {totals["cost"]} | {totals["gross_profit"]} | {_margin(totals["gross_margin"])} |', '',
             f'输入{counts["input_rows"]}行；校验通过{counts["valid_rows"]}行；异常排除{counts["invalid_rows"]}行；目标日已取消{counts["cancelled_rows"]}行；其他日期{counts["other_date_rows"]}行。', '',
             '## 按渠道汇总', '', '| 渠道 | 完成订单 | 销售额 | 成本 | 毛利 | 毛利率 |', '| --- | ---: | ---: | ---: | ---: | ---: |']
    for row in summary["channels"]:
        lines.append(f'| {_md(row["channel"])} | {row["completed_orders"]} | {row["sales"]} | {row["cost"]} | {row["gross_profit"]} | {_margin(row["gross_margin"])} |')
    if not summary["channels"]:
        lines.extend(['', '本次无符合口径的完成订单。'])
    lines.extend(['', '## 异常与Excel行号', ''])
    if summary["issues"]:
        lines.extend(['| Excel行号 | 订单号原值 | 整行排除原因 |', '| ---: | --- | --- |'])
        for issue in summary["issues"]:
            lines.append(f'| {issue["excel_row"]} | {_md(issue["order_id"])} | {_md("；".join(issue["reasons"]))} |')
    else:
        lines.append('未发现数据异常。仍需人工核对来源、业务口径与异常处理。')
    lines.extend(['', '## 统计口径', ''])
    lines.extend(f'{index}. {rule}' for index, rule in enumerate(summary["rules"], 1))
    lines.extend(['', '## 来源与复核', '', f'- 输入文件：{_md(summary["source"]["filename"])}',
                  f'- SHA256：`{summary["source"]["sha256"]}`', f'- 生成程序：东织AI / Eastloommind v{summary["generator_version"]}',
                  '- 请填写review.json，再运行check-review；零异常且人工核对完整后才生成review-record.json。', f'- {NOTICE}', '',
                  '本示例离线运行，无大模型调用；不是完整自主智能体。模拟示例不代表客户交付或实际节时证明。', '',
                  '广州东织彤雅网络科技有限责任公司 · 东织AI / Eastloommind · [官网](https://eastloommind.com/)', ''])
    return '\n'.join(lines)


def _csv_safe(value) -> str:
    text = str(value)
    if text.lstrip(" \t\r\n").startswith(("=", "+", "-", "@")) or text.startswith(("\t", "\r", "\n")):
        return "'" + text
    return text


def _issues_csv(summary: dict) -> bytes:
    stream = io.StringIO(newline="")
    writer = csv.writer(stream)
    writer.writerow(["excel_row", "order_id", "reasons"])
    for issue in summary["issues"]:
        writer.writerow([_csv_safe(issue["excel_row"]), _csv_safe(issue["order_id"]), _csv_safe("；".join(issue["reasons"]))])
    return stream.getvalue().encode("utf-8-sig")


def write_reports(summary: dict, output_dir: Path) -> None:
    data = json_bytes(summary)
    review = {"reviewer": "", "decision": "pending", "checks": {"source": False, "rules": False, "exceptions": False},
              "note": "", "source_sha256": summary["source"]["sha256"], "summary_sha256": hashlib.sha256(data).hexdigest()}
    files = {"summary.json": data, "report.html": render_html(summary).encode("utf-8"),
             "report.md": render_markdown(summary).encode("utf-8"), "issues.csv": _issues_csv(summary), "review.json": json_bytes(review)}
    output_dir.mkdir(parents=True, exist_ok=True)
    # Stage complete files, then replace targets; do not follow existing file symlinks.
    with tempfile.TemporaryDirectory(prefix=".eastloom-", dir=output_dir) as staging:
        for filename, content in files.items():
            Path(staging, filename).write_bytes(content)
        (output_dir / "review-record.json").unlink(missing_ok=True)
        for filename in files:
            os.replace(Path(staging, filename), output_dir / filename)


class ReviewError(ValueError):
    """A review was not complete or no longer matched its source."""


def _reject_constant(value: str):
    raise ValueError("JSON不支持NaN或Infinity")


def _load_json(path: Path, limit: int) -> tuple[dict, bytes]:
    try:
        with path.open("rb") as stream:
            raw = stream.read(limit + 1)
        if len(raw) > limit:
            raise ReviewError("复核材料超过资源上限")
        value = json.loads(raw, parse_constant=_reject_constant)
        # Reject unpaired surrogate escapes before any later UTF-8 output.
        json_bytes(value)
    except (OSError, UnicodeError, ValueError, RecursionError):
        raise ReviewError("无法读取有效的summary.json或复核JSON，请先生成草稿并填写复核文件") from None
    if not isinstance(value, dict):
        raise ReviewError("复核JSON必须是对象")
    return value, raw


def check_review(input_path: Path, report_dir: Path, review_file: Path | None = None) -> None:
    record_path = report_dir / "review-record.json"
    # A failed check must not leave an older success record looking current.
    record_path.unlink(missing_ok=True)
    summary, saved_bytes = _load_json(report_dir / "summary.json", 30 * 1024 * 1024)
    review, _ = _load_json(review_file or report_dir / "review.json", 64 * 1024)
    if not isinstance(summary.get("target_date"), str):
        raise ReviewError("summary缺少有效目标日期")
    current = build_summary(input_path, summary["target_date"])
    # Recompute all statistics/rules/source metadata, not just a caller-supplied hash.
    if json_bytes(summary) != json_bytes(current):
        raise ReviewError("来源或summary已变化；请重新生成草稿并重新复核")
    summary_hash = hashlib.sha256(saved_bytes).hexdigest()
    if review.get("source_sha256") != current["source"]["sha256"] or review.get("summary_sha256") != summary_hash:
        raise ReviewError("复核指纹与当前来源或summary不一致；请重新生成并复核")
    if current["issues"]:
        raise ReviewError("存在数据异常，不能通过复核；请先处理来源并重新生成")
    if not isinstance(review.get("reviewer"), str) or not review["reviewer"].strip():
        raise ReviewError("审核人不能为空")
    if review.get("decision") != "approve":
        raise ReviewError("人工决定须明确为approve；pending或reject不能通过")
    checks = review.get("checks")
    if not isinstance(checks, dict) or any(checks.get(field) is not True for field in ("source", "rules", "exceptions")):
        raise ReviewError("来源、统计口径与异常三项核对必须全部为true")
    if not isinstance(review.get("note"), str):
        raise ReviewError("复核备注note必须为文本，可留空")
    record = {"schema_version": 1, "generator_version": __version__, "brand": current["brand"],
              "reviewer": review["reviewer"].strip(), "decision": "approve", "checks": dict(checks), "note": review["note"],
              "source_filename": current["source"]["filename"], "source_sha256": current["source"]["sha256"],
              "summary_sha256": summary_hash, "target_date": current["target_date"],
              "recorded_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"), "notice": NOTICE}
    with tempfile.NamedTemporaryFile(prefix=".review-", dir=report_dir, delete=False) as stream:
        temporary = Path(stream.name)
        try:
            stream.write(json_bytes(record))
        except BaseException:
            temporary.unlink(missing_ok=True)
            raise
    try:
        os.replace(temporary, record_path)
    finally:
        temporary.unlink(missing_ok=True)
