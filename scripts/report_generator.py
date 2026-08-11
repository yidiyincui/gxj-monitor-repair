"""
GXJ监控维修结算单审核 - HTML报告生成器
v1.1 — 增加元数据显示、业务类型标识、完工照片检查
"""
import os, json, datetime
from audit_monitor_repair import STATUS_ICONS

def _status_icon(status):
    return STATUS_ICONS.get(status, '?')

def _status_color(status):
    return {'pass': '#27ae60', 'fail': '#e74c3c', 'warn': '#f39c12',
            'error': '#95a5a6', 'skip': '#bdc3c7', 'drm_blocked': '#8e44ad'}.get(status, '#95a5a6')

def _status_label(status):
    return {'pass': '通过', 'fail': '不通过', 'warn': '需核实',
            'error': '异常', 'skip': '跳过', 'drm_blocked': 'DRM加密'}.get(status, status)

def _escape_html(text):
    return str(text).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')

_CHECK_NAMES = {
    'attachments': '附件齐全性', 'signatures': '签字检查', 'quantity': '数量一致性',
    'clock_time': '打卡时间', 'labor_fee': '人工费', 'transport_fee': '交通费',
    'shipping_fee': '运费', 'non_standard': '非常规项目', 'management_fee': '管理费',
}

def _format_details(details):
    """格式化details字典为HTML"""
    if not details: return ''
    items = []
    for k, v in details.items():
        if k in ('ocr_results',): continue
        vk = _escape_html(k)
        vv = _escape_html(v)
        items.append(f'<span class="dk">{vk}</span>: <span class="dv">{vv}</span>')
    return '<div class="details">' + ', '.join(items) + '</div>' if items else ''

def generate_folder_detail(folder_result):
    """生成单个目录的详细检查HTML"""
    checks = folder_result.get('checks', {})
    if not checks: return '<p class="no-data">无检查数据</p>'
    rows = []
    for check_key, check_result in checks.items():
        name = _CHECK_NAMES.get(check_key, check_key)
        status = check_result.get('status', 'skip')
        icon = _status_icon(status)
        color = _status_color(status)
        label = _status_label(status)
        issues = check_result.get('issues', [])
        issues_html = ''
        if issues:
            issues_html = '<ul class="issues">' + ''.join(
                f'<li>{_escape_html(i)}</li>' for i in issues) + '</ul>'
        details_html = _format_details(check_result.get('details', {}))
        rows.append(f'''<tr>
            <td class="check-name">{name}</td>
            <td class="check-status" style="color:{color}">{icon} {label}</td>
            <td class="check-issues">{issues_html}{details_html}</td>
        </tr>''')
    return '<table class="detail-table"><thead><tr><th>检查维度</th><th>状态</th><th>详情</th></tr></thead><tbody>' + ''.join(rows) + '</tbody></table>'

def generate_merged_html(results, output_path=None, title='GXJ监控维修结算单审核报告'):
    """
    生成合并HTML报告
    results: audit_all()返回的结果列表
    output_path: 输出文件路径
    """
    if output_path is None:
        output_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'audit_reports')
        os.makedirs(output_dir, exist_ok=True)
        timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        output_path = os.path.join(output_dir, f'monitor_repair_audit_{timestamp}.html')
    # 统计摘要
    summary = {'total': len(results), 'pass': 0, 'fail': 0, 'warn': 0, 'drm_blocked': 0, 'error': 0, 'skip': 0}
    for r in results:
        s = r.get('overall_status', 'error')
        summary[s] = summary.get(s, 0) + 1
    # 摘要卡片
    summary_cards = ''
    for key, label in [('pass', '通过'), ('fail', '不通过'), ('warn', '需核实'), ('drm_blocked', 'DRM加密'), ('error', '异常'), ('skip', '跳过')]:
        count = summary.get(key, 0)
        if count > 0:
            color = _status_color(key)
            icon = _status_icon(key)
            summary_cards += f'<div class="summary-card" style="border-left:4px solid {color}"><div class="card-count" style="color:{color}">{icon} {count}</div><div class="card-label">{label}</div></div>'
    # 目录状态表
    table_rows = ''
    for i, r in enumerate(results):
        folder = r.get('folder', '')
        status = r.get('overall_status', 'error')
        icon = _status_icon(status)
        color = _status_color(status)
        label = _status_label(status)
        issues_count = len(r.get('all_issues', []))
        timestamp = r.get('timestamp', '')
        detail_id = f'detail-{i}'
        # 元数据行
        metadata = r.get('metadata', {})
        meta_parts = []
        if metadata.get('supplier_name'): meta_parts.append(f'供应商: {_escape_html(metadata["supplier_name"])}')
        if metadata.get('department'): meta_parts.append(f'部门: {_escape_html(metadata["department"])}')
        if metadata.get('business_type'): meta_parts.append(f'业务类型: {_escape_html(metadata["business_type"])}')
        if metadata.get('construction_days') is not None: meta_parts.append(f'施工天数: {metadata["construction_days"]}')
        if metadata.get('is_monitor_repair') is False: meta_parts.append(f'<span class="not-mr">非监控维修</span>')
        meta_html = '<div class="meta">' + ' | '.join(meta_parts) + '</div>' if meta_parts else ''
        table_rows += f'''<tr class="folder-row" onclick="toggleDetail('{detail_id}')">
            <td class="folder-name">{_escape_html(folder)}{meta_html}</td>
            <td class="folder-status" style="color:{color};font-weight:bold">{icon} {label}</td>
            <td class="folder-issues">{issues_count}项</td>
            <td class="folder-time">{timestamp}</td>
        </tr>
        <tr class="detail-row" id="{detail_id}" style="display:none">
            <td colspan="4">{generate_folder_detail(r)}</td>
        </tr>'''
    # 完整HTML
    html = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{_escape_html(title)}</title>
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
body {{ font-family: "Microsoft YaHei", "PingFang SC", sans-serif; background: #f5f6fa; color: #2c3e50; padding: 20px; }}
.container {{ max-width: 1200px; margin: 0 auto; }}
h1 {{ text-align: center; color: #2c3e50; margin-bottom: 8px; font-size: 24px; }}
.subtitle {{ text-align: center; color: #7f8c8d; margin-bottom: 24px; font-size: 14px; }}
.summary-section {{ display: flex; gap: 12px; margin-bottom: 24px; flex-wrap: wrap; }}
.summary-card {{ background: #fff; border-radius: 8px; padding: 16px 24px; flex: 1; min-width: 100px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }}
.card-count {{ font-size: 28px; font-weight: bold; }}
.card-label {{ font-size: 13px; color: #7f8c8d; margin-top: 4px; }}
.total-card {{ background: #fff; border-radius: 8px; padding: 16px 24px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); border-left: 4px solid #3498db; }}
.total-card .card-count {{ color: #3498db; }}
table {{ width: 100%; border-collapse: collapse; background: #fff; border-radius: 8px; overflow: hidden; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }}
thead th {{ background: #34495e; color: #fff; padding: 12px 16px; text-align: left; font-size: 14px; }}
tbody td {{ padding: 10px 16px; border-bottom: 1px solid #ecf0f1; font-size: 13px; }}
.folder-row {{ cursor: pointer; transition: background 0.2s; }}
.folder-row:hover {{ background: #f8f9fa; }}
.folder-name {{ font-weight: 500; color: #2c3e50; }}
.meta {{ font-size: 11px; color: #7f8c8d; margin-top: 4px; }}
.not-mr {{ color: #e74c3c; font-weight: bold; }}
.detail-row {{ background: #f8f9fa; }}
.detail-row td {{ padding: 16px; }}
.detail-table {{ width: 100%; border-collapse: collapse; margin-top: 8px; }}
.detail-table th {{ background: #ecf0f1; color: #2c3e50; padding: 8px 12px; font-size: 12px; }}
.detail-table td {{ padding: 8px 12px; border-bottom: 1px solid #ecf0f1; font-size: 12px; vertical-align: top; }}
.check-name {{ font-weight: 500; white-space: nowrap; width: 120px; }}
.check-status {{ white-space: nowrap; width: 100px; }}
.issues {{ margin: 0; padding-left: 16px; color: #e74c3c; font-size: 12px; }}
.issues li {{ margin-bottom: 2px; }}
.details {{ margin-top: 4px; color: #7f8c8d; font-size: 11px; }}
.dk {{ font-weight: 500; }}
.no-data {{ color: #95a5a6; font-style: italic; }}
.footer {{ text-align: center; color: #bdc3c7; margin-top: 24px; font-size: 12px; }}
.legend {{ margin-bottom: 16px; padding: 12px 16px; background: #fff; border-radius: 8px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); font-size: 12px; color: #7f8c8d; }}
.legend b {{ color: #2c3e50; }}
</style>
</head>
<body>
<div class="container">
<h1>{_escape_html(title)}</h1>
<p class="subtitle">生成时间: {datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")} | 审核目录数: {summary["total"]}</p>
<div class="summary-section">
<div class="total-card"><div class="card-count">{summary["total"]}</div><div class="card-label">总计</div></div>
{summary_cards}
</div>
<div class="legend">
<b>状态说明</b>：
✓ 通过 — 所有检查通过；
✗ 不通过 — 存在明确问题；
⚠ 需核实 — 需人工确认；
🔒 DRM加密 — 无法自动检查；
○ 跳过 — 数据不足或非监控维修
</div>
<table>
<thead><tr><th>目录名称</th><th>审核状态</th><th>问题数</th><th>审核时间</th></tr></thead>
<tbody>
{table_rows}
</tbody>
</table>
<p class="footer">GXJ监控维修结算单审核系统 v1.1 — 自动生成报告</p>
</div>
<script>
function toggleDetail(id) {{
    var el = document.getElementById(id);
    if (el) el.style.display = el.style.display === 'none' ? 'table-row' : 'none';
}}
</script>
</body>
</html>'''
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html)
    return output_path

if __name__ == '__main__':
    import sys, logging
    logging.basicConfig(level=logging.INFO)
    from audit_monitor_repair import MonitorRepairAuditor
    source_dir = sys.argv[1] if len(sys.argv) > 1 else None
    limit = int(sys.argv[2]) if len(sys.argv) > 2 else 10
    auditor = MonitorRepairAuditor(source_dir=source_dir)
    results = auditor.audit_all(limit=limit)
    if results:
        report_path = generate_merged_html(results)
        print(f'报告已生成: {report_path}')
    else:
        print('无审核结果')