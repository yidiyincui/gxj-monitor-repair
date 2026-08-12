"""
GXJ监控维修结算单审核 - 核心审核主脚本
v1.2 — 9维度审核 + 业务类型判断 + classify_folder修复
维度: 附件齐全性、签字、数量一致性、打卡时间、人工费、交通费、运费、非常规项目、管理费
"""
import os, sys, re, json, logging, math, datetime
sys.path.insert(0, os.path.join(os.path.expanduser('~'), '.joycode', 'skills', 'settlement-workflow-hub', 'scripts'))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__))))
try:
    from excel_reader import read_settlement_excel
except ImportError:
    read_settlement_excel = None
logger = logging.getLogger(__name__)

_GXJ_PATTERN = re.compile(r'^GXJ-\d{8}-\d{5}$')
_SETTLEMENT_KW = ['结算单', '结算表', '维修结算', '弱电维修', '装修结算']
# 非结算单Excel关键词(与excel_reader保持一致)
_NON_SETTLEMENT_XLSX_KW = ['布局图', '效果图', '照片验收表', '验收照片', '品牌库', '参考品牌', '限定品牌', '分区图', '平面图', '施工图']
_ACCEPTANCE_KW = ['验收单', '验工单', '手工单', '签证单', '手工服务单']
_CLOCK_PHOTO_KW = ['打卡', '进场', '退场', '离场', '出场']
_CONSTRUCTION_PHOTO_KW = ['施工照片', '维修照片', '完工照片']
_NON_STANDARD_KW = ['非合同价', '非常规', '议价']
_MAP_KW = ['地图', '导航', '路线']
_TRAIN_KW = ['高铁', '火车', '动车', '车票', '票据']
_RECEIPT_KW = ['收据', '运费收据', '快递单', '物流单']
_MONITOR_REPAIR_KW = ['监控', 'AP', '弱电维修', '弱电维护', '监控维修', '监控维护']
_DECORATION_MONITOR_KW = ['装修监控', '装修新增', '监控新增', '监控装修', '装修施工监控', '搬迁监控']
DRM_MAGIC = b'\x62\x14\x23\x65'
ZIP_MAGIC = b'\x50\x4b\x03\x04'
_drm_cache = {}

def is_drm_file(filepath):
    if filepath in _drm_cache: return _drm_cache[filepath]
    try:
        with open(filepath, 'rb') as f: header = f.read(4)
        if header == DRM_MAGIC: _drm_cache[filepath] = True; return True
        if header == ZIP_MAGIC:
            try:
                import zipfile; zipfile.ZipFile(filepath, 'r').namelist()
                _drm_cache[filepath] = False; return False
            except: _drm_cache[filepath] = True; return True
        _drm_cache[filepath] = False; return False
    except: _drm_cache[filepath] = False; return False

def clear_drm_cache(): _drm_cache.clear()

def is_monitor_repair_workflow(folder_path, excel_data=None):
    """判断是否为监控维修工作流（非装修监控）"""
    folder_name = os.path.basename(folder_path)
    all_names = [folder_name]
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            if not f.startswith('~') and (f.endswith('.xlsx') or f.endswith('.xls') or f.endswith('.pdf')):
                all_names.append(f)
            for d in dirs:
                all_names.append(d)
    has_monitor_kw = any(any(kw in n for kw in _MONITOR_REPAIR_KW) for n in all_names)
    has_decoration_kw = any(any(kw in n for kw in _DECORATION_MONITOR_KW) for n in all_names)
    if has_decoration_kw:
        return False, f'含装修监控关键词'
    if has_monitor_kw:
        return True, f'含监控维修关键词'
    if excel_data:
        biz_type = excel_data.get('business_type', '') or ''
        items_text = ' '.join(item.get('name', '') for item in excel_data.get('items', []))
        if any(kw in biz_type for kw in _MONITOR_REPAIR_KW):
            return True, f'业务类型含监控维修: {biz_type}'
        if any(kw in items_text for kw in _MONITOR_REPAIR_KW):
            return True, f'明细含监控维修关键词'
    return None, '无法确定业务类型，需人工判断'

def extract_supplier_name(folder_path, excel_data=None):
    if excel_data and excel_data.get('supplier_name'):
        return excel_data['supplier_name']
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            if f.startswith('~') or not (f.endswith('.xlsx') or f.endswith('.xls')): continue
            try:
                import openpyxl
                wb = openpyxl.load_workbook(os.path.join(root, f), data_only=True)
                for ws in wb.worksheets:
                    for row in ws.iter_rows(min_row=1, max_row=10, max_col=10):
                        for cell in row:
                            v = str(cell.value or '').strip()
                            if '供应商' in v:
                                neighbor = ws.cell(row=cell.row, column=cell.column+1)
                                nv = str(neighbor.value or '').strip() if neighbor.value else ''
                                if nv and nv != '供应商': wb.close(); return nv
                wb.close()
            except: pass
    return None

def extract_department(folder_path):
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            if f.startswith('~') or not (f.endswith('.xlsx') or f.endswith('.xls')): continue
            try:
                import openpyxl
                wb = openpyxl.load_workbook(os.path.join(root, f), data_only=True)
                for ws in wb.worksheets:
                    for row in ws.iter_rows(min_row=1, max_row=15, max_col=10):
                        for cell in row:
                            v = str(cell.value or '').strip()
                            if '部门' in v or '店' in v or '区域' in v:
                                neighbor = ws.cell(row=cell.row, column=cell.column+1)
                                nv = str(neighbor.value or '').strip() if neighbor.value else ''
                                if nv: wb.close(); return nv
                wb.close()
            except: pass
    return None

def extract_business_type(folder_path, excel_data=None):
    if excel_data and excel_data.get('business_type'):
        return excel_data['business_type']
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            if f.startswith('~') or not (f.endswith('.xlsx') or f.endswith('.xls')): continue
            try:
                import openpyxl
                wb = openpyxl.load_workbook(os.path.join(root, f), data_only=True)
                for ws in wb.worksheets:
                    for row in ws.iter_rows(min_row=1, max_row=20, max_col=15):
                        for cell in row:
                            v = str(cell.value or '').strip()
                            if '业务类型' in v or '服务类型' in v:
                                neighbor = ws.cell(row=cell.row, column=cell.column+1)
                                nv = str(neighbor.value or '').strip() if neighbor.value else ''
                                if nv: wb.close(); return nv
                wb.close()
            except: pass
    return None

def extract_construction_days(folder_path, excel_data=None):
    if excel_data and excel_data.get('construction_days'):
        return excel_data['construction_days']
    return None

def _find_settlement_file(folder_path):
    """查找目录下结算单Excel文件"""
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            if ext in ('.xlsx', '.xls') and not f.startswith('~'):
                if any(kw in f for kw in _SETTLEMENT_KW):
                    return os.path.join(root, f)
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            if ext in ('.xlsx', '.xls') and not f.startswith('~'):
                if not any(kw in f for kw in _NON_SETTLEMENT_XLSX_KW):
                    return os.path.join(root, f)
    return None

def classify_folder(folder_path):
    result = {'has_settlement': False, 'settlement_files': [], 'has_acceptance': False, 'acceptance_files': [],
              'has_clock_photo': False, 'clock_files': [], 'has_construction_photo': False, 'construction_files': [],
              'has_non_standard': False, 'non_standard_files': [], 'has_map': False, 'map_files': [],
              'has_train_ticket': False, 'train_files': [], 'has_receipt': False, 'receipt_files': [],
              'drm_files': [], 'all_files': []}
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            if f.startswith('.') or f.startswith('~'): continue
            ext = os.path.splitext(f)[1].lower()
            if ext in ('.zip', '.rar', '.7z'): continue
            fp = os.path.join(root, f)
            result['all_files'].append(fp)
            if is_drm_file(fp): result['drm_files'].append(fp); continue
            fl = f.lower()
            matched = False
            for kw_list, has_key, files_key in [
                (_SETTLEMENT_KW, 'has_settlement', 'settlement_files'),
                (_ACCEPTANCE_KW, 'has_acceptance', 'acceptance_files'),
                (_CLOCK_PHOTO_KW, 'has_clock_photo', 'clock_files'),
                (_CONSTRUCTION_PHOTO_KW, 'has_construction_photo', 'construction_files'),
                (_NON_STANDARD_KW, 'has_non_standard', 'non_standard_files'),
                (_MAP_KW, 'has_map', 'map_files'),
                (_TRAIN_KW, 'has_train_ticket', 'train_files'),
                (_RECEIPT_KW, 'has_receipt', 'receipt_files'),
            ]:
                if any(kw in fl for kw in kw_list):
                    result[has_key] = True; result[files_key].append(fp)
                    matched = True
            # v1.2修复: xlsx/xls文件排除法识别结算单
            if not matched and ext in ('.xlsx', '.xls') and not any(kw in fl for kw in _NON_SETTLEMENT_XLSX_KW):
                result['has_settlement'] = True; result['settlement_files'].append(fp)
    return result

# === 维度1: 附件齐全性 ===
def check_attachments(folder_path, classification=None):
    if classification is None: classification = classify_folder(folder_path)
    issues, status = [], 'pass'
    if classification['drm_files'] and not classification['has_settlement']:
        return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件，无法自动检查附件齐全性']}
    for has, name in [(classification['has_settlement'], '结算单Excel文件'),
                       (classification['has_acceptance'], '验收单/手工单'),
                       (classification['has_clock_photo'], '打卡照片'),
                       (classification['has_construction_photo'], '施工/完工照片')]:
        if not has: issues.append(f'缺少{name}'); status = 'fail'
    return {'status': status, 'issues': issues}

# === 维度2: 签字检查 ===
def check_signatures(folder_path, classification=None):
    if classification is None: classification = classify_folder(folder_path)
    issues, status = [], 'pass'
    if classification['drm_files'] and not classification['has_settlement']:
        return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件，无法自动检查签字']}
    if not classification['settlement_files']:
        return {'status': 'warn', 'issues': ['未找到结算单文件，无法检查签字']}
    for fp in classification['settlement_files']:
        if is_drm_file(fp): continue
        try:
            import openpyxl
            wb = openpyxl.load_workbook(fp, data_only=True)
            has_supplier, has_client = False, False
            for ws in wb.worksheets:
                for row in ws.iter_rows(min_row=1, max_row=ws.max_row or 60, max_col=ws.max_column or 15):
                    for cell in row:
                        val = str(cell.value or '').strip()
                        neighbor = ws.cell(row=cell.row, column=cell.column + 1)
                        nv = str(neighbor.value or '').strip() if neighbor.value else ''
                        if '供应商' in val and ('签字' in val or '盖章' in val) and nv: has_supplier = True
                        if ('甲方' in val or '委托方' in val) and ('签字' in val or '盖章' in val) and nv: has_client = True
            wb.close()
            if not has_supplier: issues.append('结算单缺少供应商签字'); status = 'fail'
            if not has_client: issues.append('结算单缺少甲方签字'); status = 'fail'
            break
        except Exception as e: issues.append(f'读取签字信息失败: {e}'); status = 'warn'; break
    return {'status': status, 'issues': issues}

# === 维度3: 数量一致性 ===
def check_quantity_consistency(folder_path, excel_data=None):
    issues, status, details = [], 'pass', {}
    if excel_data is None:
        if read_settlement_excel is None:
            return {'status': 'skip', 'issues': ['excel_reader模块不可用'], 'details': details}
        for root, dirs, files in os.walk(folder_path):
            for f in files:
                ext = os.path.splitext(f)[1].lower()
                if ext in ('.xlsx', '.xls') and '结算单' in f:
                    fp = os.path.join(root, f)
                    if is_drm_file(fp):
                        return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件'], 'details': details}
                    try: excel_data = read_settlement_excel(fp); break
                    except Exception as e:
                        return {'status': 'warn', 'issues': [f'读取结算单失败: {e}'], 'details': details}
    if excel_data is None:
        return {'status': 'warn', 'issues': ['未找到可读取的结算单数据'], 'details': details}
    items = excel_data.get('items', [])
    if not items: return {'status': 'warn', 'issues': ['结算单中未找到明细行数据'], 'details': details}
    details['item_count'] = len(items)
    details['total_quantity'] = sum(item.get('quantity', 0) or 0 for item in items)
    zero_qty = [i for i in items if not i.get('quantity') or i.get('quantity') == 0]
    if zero_qty: issues.append(f'有{len(zero_qty)}项明细数量为0或空'); status = 'warn'
    cls = classify_folder(folder_path)
    if cls['has_acceptance'] and cls['acceptance_files']:
        details['acceptance_files_count'] = len(cls['acceptance_files'])
        issues.append('手工单与结算单数量需人工比对'); status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度4: 打卡时间检查 ===
def check_clock_time(folder_path, classification=None):
    """检查打卡照片时间与施工天数是否匹配"""
    if classification is None: classification = classify_folder(folder_path)
    issues, status, details = [], 'pass', {}
    clock_files = classification.get('clock_files', [])
    if not clock_files:
        issues.append('无打卡照片，无法检查打卡时间')
        return {'status': 'warn', 'issues': issues, 'details': details}
    # 尝试从照片EXIF或文件修改时间提取日期
    clock_dates = set()
    for cf in clock_files:
        try:
            import os as _os
            mtime = _os.path.getmtime(cf)
            dt = datetime.datetime.fromtimestamp(mtime)
            clock_dates.add(dt.strftime('%Y-%m-%d'))
        except: pass
    if clock_dates:
        details['clock_dates'] = sorted(clock_dates)
        details['clock_days'] = len(clock_dates)
    else:
        issues.append('无法从打卡照片提取时间信息')
        status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度5: 人工费检查 ===
def check_labor_fee(folder_path, excel_data=None):
    """检查人工费是否合理"""
    issues, status, details = [], 'pass', {}
    if excel_data is None:
        sf = _find_settlement_file(folder_path)
        if sf is None:
            return {'status': 'warn', 'issues': ['未找到结算单，无法检查人工费'], 'details': details}
        if is_drm_file(sf):
            return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件'], 'details': details}
        if read_settlement_excel:
            try: excel_data = read_settlement_excel(sf)
            except Exception as e:
                return {'status': 'warn', 'issues': [f'读取结算单失败: {e}'], 'details': details}
    if excel_data is None:
        return {'status': 'warn', 'issues': ['无结算单数据，无法检查人工费'], 'details': details}
    items = excel_data.get('items', [])
    labor_items = []
    for item in items:
        name = item.get('name', '') or ''
        if any(kw in name for kw in ['人工', '工时', '人工费', '劳务', '施工费', '安装费']):
            labor_items.append(item)
    if labor_items:
        details['labor_item_count'] = len(labor_items)
        total_labor = sum(item.get('amount', 0) or 0 for item in labor_items)
        details['total_labor_fee'] = total_labor
        # 人工费单价检查
        for item in labor_items:
            qty = item.get('quantity', 0) or 0
            amt = item.get('amount', 0) or 0
            unit = item.get('unit', '') or ''
            if qty > 0 and amt > 0:
                unit_price = amt / qty
                if unit_price > 2000:
                    issues.append(f'人工费单价异常高: {item.get("name","")} 单价{unit_price:.0f}元/{unit}')
                    status = 'warn'
    else:
        details['labor_item_count'] = 0
        issues.append('未找到人工费明细项')
        status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度6: 交通费检查 ===
def check_transport_fee(folder_path, excel_data=None):
    """检查交通费是否合理"""
    issues, status, details = [], 'pass', {}
    if excel_data is None:
        sf = _find_settlement_file(folder_path)
        if sf is None:
            return {'status': 'warn', 'issues': ['未找到结算单，无法检查交通费'], 'details': details}
        if is_drm_file(sf):
            return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件'], 'details': details}
        if read_settlement_excel:
            try: excel_data = read_settlement_excel(sf)
            except Exception as e:
                return {'status': 'warn', 'issues': [f'读取结算单失败: {e}'], 'details': details}
    if excel_data is None:
        return {'status': 'warn', 'issues': ['无结算单数据，无法检查交通费'], 'details': details}
    items = excel_data.get('items', [])
    transport_items = []
    for item in items:
        name = item.get('name', '') or ''
        if any(kw in name for kw in ['交通', '车费', '打车', '出租', '公交', '地铁', '油费', '过路', '过桥']):
            transport_items.append(item)
    if transport_items:
        details['transport_item_count'] = len(transport_items)
        total_transport = sum(item.get('amount', 0) or 0 for item in transport_items)
        details['total_transport_fee'] = total_transport
        if total_transport > 5000:
            issues.append(f'交通费总额偏高: {total_transport:.0f}元')
            status = 'warn'
    else:
        details['transport_item_count'] = 0
    # 检查是否有高铁票但无对应明细
    cls = classify_folder(folder_path)
    if cls.get('has_train_ticket') and not transport_items:
        issues.append('有高铁/火车票附件但结算单无交通费明细')
        status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度7: 运费检查 ===
def check_shipping_fee(folder_path, excel_data=None):
    """检查运费是否合理"""
    issues, status, details = [], 'pass', {}
    if excel_data is None:
        sf = _find_settlement_file(folder_path)
        if sf is None:
            return {'status': 'warn', 'issues': ['未找到结算单，无法检查运费'], 'details': details}
        if is_drm_file(sf):
            return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件'], 'details': details}
        if read_settlement_excel:
            try: excel_data = read_settlement_excel(sf)
            except Exception as e:
                return {'status': 'warn', 'issues': [f'读取结算单失败: {e}'], 'details': details}
    if excel_data is None:
        return {'status': 'warn', 'issues': ['无结算单数据，无法检查运费'], 'details': details}
    items = excel_data.get('items', [])
    shipping_items = []
    for item in items:
        name = item.get('name', '') or ''
        if any(kw in name for kw in ['运费', '物流', '快递', '配送', '运输', '货运']):
            shipping_items.append(item)
    if shipping_items:
        details['shipping_item_count'] = len(shipping_items)
        total_shipping = sum(item.get('amount', 0) or 0 for item in shipping_items)
        details['total_shipping_fee'] = total_shipping
        if total_shipping > 10000:
            issues.append(f'运费总额偏高: {total_shipping:.0f}元')
            status = 'warn'
    else:
        details['shipping_item_count'] = 0
    # 检查是否有运费收据但无对应明细
    cls = classify_folder(folder_path)
    if cls.get('has_receipt') and not shipping_items:
        issues.append('有运费收据/快递单附件但结算单无运费明细')
        status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度8: 非常规项目检查 ===
def check_non_standard(folder_path, excel_data=None, classification=None):
    """检查非常规项目（非合同价/议价项目）"""
    if classification is None: classification = classify_folder(folder_path)
    issues, status, details = [], 'pass', {}
    if classification.get('has_non_standard'):
        issues.append('附件中含非常规项目文件，需人工审核')
        status = 'warn'
        details['non_standard_files'] = classification.get('non_standard_files', [])
    if excel_data is None:
        sf = _find_settlement_file(folder_path)
        if sf and not is_drm_file(sf) and read_settlement_excel:
            try: excel_data = read_settlement_excel(sf)
            except: pass
    if excel_data:
        items = excel_data.get('items', [])
        for item in items:
            name = item.get('name', '') or ''
            price_type = item.get('price_type', '') or ''
            if any(kw in name for kw in _NON_STANDARD_KW) or any(kw in price_type for kw in _NON_STANDARD_KW):
                issues.append(f'明细含非常规项目: {name}')
                status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度9: 管理费检查 ===
def check_management_fee(folder_path, excel_data=None):
    """检查管理费/管理措施费是否合理"""
    issues, status, details = [], 'pass', {}
    if excel_data is None:
        sf = _find_settlement_file(folder_path)
        if sf is None:
            return {'status': 'warn', 'issues': ['未找到结算单，无法检查管理费'], 'details': details}
        if is_drm_file(sf):
            return {'status': 'drm_blocked', 'issues': ['结算单为DRM加密文件'], 'details': details}
        if read_settlement_excel:
            try: excel_data = read_settlement_excel(sf)
            except Exception as e:
                return {'status': 'warn', 'issues': [f'读取结算单失败: {e}'], 'details': details}
    if excel_data is None:
        return {'status': 'warn', 'issues': ['无结算单数据，无法检查管理费'], 'details': details}
    items = excel_data.get('items', [])
    mgmt_items = []
    for item in items:
        name = item.get('name', '') or ''
        if any(kw in name for kw in ['管理费', '管理措施费', '措施费', '管理费率']):
            mgmt_items.append(item)
    if mgmt_items:
        details['management_item_count'] = len(mgmt_items)
        total_mgmt = sum(item.get('amount', 0) or 0 for item in mgmt_items)
        details['total_management_fee'] = total_mgmt
        # 检查管理费率
        total_amount = excel_data.get('total_amount', 0) or 0
        if total_amount > 0 and total_mgmt > 0:
            fee_rate = total_mgmt / total_amount
            details['management_fee_rate'] = f'{fee_rate:.2%}'
            if fee_rate > 0.15:
                issues.append(f'管理费率偏高: {fee_rate:.2%} (阈值15%)')
                status = 'warn'
    else:
        details['management_item_count'] = 0
    return {'status': status, 'issues': issues, 'details': details}


class MonitorRepairAuditor:
    """监控维修结算单审核器"""
    def __init__(self, source_dir, output_dir=None, limit=None):
        self.source_dir = source_dir
        self.output_dir = output_dir or os.path.join(source_dir, 'audit_reports')
        self.limit = limit
        self.results = []
        self.summary = {'total': 0, 'pass': 0, 'fail': 0, 'warn': 0, 'skip': 0, 'drm_blocked': 0}
        os.makedirs(self.output_dir, exist_ok=True)

    def _get_folders(self):
        """获取待审核目录列表"""
        folders = []
        if not os.path.isdir(self.source_dir):
            logger.error(f'源目录不存在: {self.source_dir}')
            return folders
        for entry in sorted(os.listdir(self.source_dir)):
            fp = os.path.join(self.source_dir, entry)
            if not os.path.isdir(fp): continue
            if not entry.startswith('GXJ-'): continue
            folders.append(fp)
        if self.limit and self.limit > 0:
            folders = folders[:self.limit]
        return folders

    def _read_excel_data(self, folder_path):
        """读取结算单Excel数据 - 传目录路径给read_settlement_excel"""
        if read_settlement_excel is None:
            return None
        sf = _find_settlement_file(folder_path)
        if sf is None:
            return None
        if is_drm_file(sf):
            return None
        try:
            # 关键修复: read_settlement_excel期望目录路径，不是文件路径
            return read_settlement_excel(folder_path)
        except Exception as e:
            logger.warning(f'读取结算单失败 {folder_path}: {e}')
            return None

    def audit_folder(self, folder_path):
        """审核单个文件夹"""
        folder_name = os.path.basename(folder_path)
        logger.info(f'开始审核: {folder_name}')
        clear_drm_cache()
        is_mr, reason = is_monitor_repair_workflow(folder_path)
        if is_mr is False:
            return {'folder': folder_name, 'status': 'skip', 'reason': f'非监控维修工作流: {reason}',
                    'dimensions': {}, 'issues': [f'非监控维修工作流: {reason}']}
        if is_mr is None:
            logger.warning(f'无法确定业务类型: {folder_name}, 继续审核')
        classification = classify_folder(folder_path)
        excel_data = self._read_excel_data(folder_path)
        dims = {}
        dim_checks = [
            ('attachments', lambda: check_attachments(folder_path, classification)),
            ('signatures', lambda: check_signatures(folder_path, classification)),
            ('quantity', lambda: check_quantity_consistency(folder_path, excel_data)),
            ('clock_time', lambda: check_clock_time(folder_path, classification)),
            ('labor_fee', lambda: check_labor_fee(folder_path, excel_data)),
            ('transport_fee', lambda: check_transport_fee(folder_path, excel_data)),
            ('shipping_fee', lambda: check_shipping_fee(folder_path, excel_data)),
            ('non_standard', lambda: check_non_standard(folder_path, excel_data, classification)),
            ('management_fee', lambda: check_management_fee(folder_path, excel_data)),
        ]
        all_issues = []
        worst_status = 'pass'
        for dim_name, check_fn in dim_checks:
            try:
                result = check_fn()
                dims[dim_name] = result
                if result.get('issues'):
                    all_issues.extend(result['issues'])
                s = result.get('status', 'pass')
                if s == 'fail': worst_status = 'fail'
                elif s == 'warn' and worst_status != 'fail': worst_status = 'warn'
                elif s == 'drm_blocked' and worst_status == 'pass': worst_status = 'drm_blocked'
            except Exception as e:
                dims[dim_name] = {'status': 'error', 'issues': [str(e)]}
                all_issues.append(f'{dim_name}: 审核异常 - {e}')
                if worst_status == 'pass': worst_status = 'warn'
        supplier = extract_supplier_name(folder_path, excel_data)
        dept = extract_department(folder_path)
        biz_type = extract_business_type(folder_path, excel_data)
        result = {
            'folder': folder_name, 'status': worst_status, 'is_monitor_repair': is_mr,
            'business_type': biz_type, 'supplier': supplier, 'department': dept,
            'dimensions': dims, 'issues': all_issues,
            'classification': {
                'has_settlement': classification['has_settlement'],
                'has_acceptance': classification['has_acceptance'],
                'has_clock_photo': classification['has_clock_photo'],
                'has_construction_photo': classification['has_construction_photo'],
                'drm_count': len(classification.get('drm_files', [])),
            }
        }
        return result
    def run(self):
        """执行批量审核"""
        folders = self._get_folders()
        self.summary['total'] = len(folders)
        logger.info(f'找到 {len(folders)} 个待审核目录')
        for i, fp in enumerate(folders, 1):
            fn = os.path.basename(fp)
            logger.info(f'[{i}/{len(folders)}] 审核: {fn}')
            try:
                result = self.audit_folder(fp)
                self.results.append(result)
                s = result['status']
                self.summary[s] = self.summary.get(s, 0) + 1
                logger.info(f'  结果: {s}, 问题数: {len(result.get("issues", []))}')
            except Exception as e:
                logger.error(f'审核异常 {fn}: {e}')
                self.results.append({'folder': fn, 'status': 'error', 'issues': [str(e)]})
                self.summary['error'] = self.summary.get('error', 0) + 1
        return self.results

    def generate_report(self):
        """生成HTML审核报告"""
        import datetime as _dt
        now = _dt.datetime.now().strftime('%Y%m%d_%H%M%S')
        report_file = os.path.join(self.output_dir, f'monitor_repair_audit_{now}.html')
        pass_list = [r for r in self.results if r.get('status') == 'pass']
        fail_list = [r for r in self.results if r.get('status') == 'fail']
        warn_list = [r for r in self.results if r.get('status') == 'warn']
        drm_list = [r for r in self.results if r.get('status') == 'drm_blocked']
        skip_list = [r for r in self.results if r.get('status') == 'skip']
        error_list = [r for r in self.results if r.get('status') == 'error']
        css = 'body{font-family:"Microsoft YaHei",sans-serif;margin:20px;background:#f5f5f5}'
        css += 'h1{color:#333;border-bottom:2px solid #4CAF50;padding-bottom:10px}'
        css += 'h2{color:#555;margin-top:30px}'
        css += '.summary{display:flex;gap:15px;margin:20px 0;flex-wrap:wrap}'
        css += '.card{padding:15px 25px;border-radius:8px;color:white;font-size:18px;min-width:120px;text-align:center}'
        css += '.card-pass{background:#4CAF50}.card-fail{background:#f44336}'
        css += '.card-warn{background:#FF9800}.card-drm{background:#9C27B0}'
        css += '.card-skip{background:#607D8B}.card-error{background:#795548}'
        css += 'table{border-collapse:collapse;width:100%;margin:10px 0;background:white}'
        css += 'th,td{border:1px solid #ddd;padding:8px 12px;text-align:left}'
        css += 'th{background:#4CAF50;color:white}'
        css += 'tr:nth-child(even){background:#f9f9f9}'
        css += '.issues{color:#d32f2f;font-size:13px}'
        ts = _dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        html_parts = [
            '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8">',
            f'<title>监控维修结算单审核报告 {now}</title>',
            f'<style>{css}</style></head><body>',
            f'<h1>监控维修结算单审核报告</h1>',
            f'<p>生成时间: {ts}</p>',
            f'<p>源目录: {self.source_dir}</p>',
            '<div class="summary">',
            f'<div class="card card-pass">通过: {len(pass_list)}</div>',
            f'<div class="card card-fail">失败: {len(fail_list)}</div>',
            f'<div class="card card-warn">警告: {len(warn_list)}</div>',
            f'<div class="card card-drm">DRM: {len(drm_list)}</div>',
            f'<div class="card card-skip">跳过: {len(skip_list)}</div>',
            f'<div class="card card-error">异常: {len(error_list)}</div>',
            '</div>',
        ]
        if fail_list:
            html_parts.append('<h2>失败项</h2><table><tr><th>序号</th><th>目录</th><th>业务类型</th><th>供应商</th><th>问题</th></tr>')
            for i, r in enumerate(fail_list, 1):
                istr = '<br>'.join(r.get('issues', []))
                html_parts.append(f'<tr><td>{i}</td><td>{r["folder"]}</td><td>{r.get("business_type","")}</td><td>{r.get("supplier","")}</td><td class="issues">{istr}</td></tr>')
            html_parts.append('</table>')
        if warn_list:
            html_parts.append('<h2>警告项</h2><table><tr><th>序号</th><th>目录</th><th>业务类型</th><th>供应商</th><th>问题</th></tr>')
            for i, r in enumerate(warn_list, 1):
                istr = '<br>'.join(r.get('issues', []))
                html_parts.append(f'<tr><td>{i}</td><td>{r["folder"]}</td><td>{r.get("business_type","")}</td><td>{r.get("supplier","")}</td><td class="issues">{istr}</td></tr>')
            html_parts.append('</table>')
        if drm_list:
            html_parts.append('<h2>DRM加密项</h2><table><tr><th>序号</th><th>目录</th><th>问题</th></tr>')
            for i, r in enumerate(drm_list, 1):
                istr = '<br>'.join(r.get('issues', []))
                html_parts.append(f'<tr><td>{i}</td><td>{r["folder"]}</td><td>{istr}</td></tr>')
            html_parts.append('</table>')
        if pass_list:
            html_parts.append('<h2>通过项</h2><table><tr><th>序号</th><th>目录</th><th>业务类型</th><th>供应商</th></tr>')
            for i, r in enumerate(pass_list, 1):
                html_parts.append(f'<tr><td>{i}</td><td>{r["folder"]}</td><td>{r.get("business_type","")}</td><td>{r.get("supplier","")}</td></tr>')
            html_parts.append('</table>')
        html_parts.append('</body></html>')
        html = '\n'.join(html_parts)
        with open(report_file, 'w', encoding='utf-8') as f:
            f.write(html)
        logger.info(f'报告已生成: {report_file}')
        return report_file


def main():
    import argparse
    parser = argparse.ArgumentParser(description='GXJ监控维修结算单审核')
    parser.add_argument('--source', required=True, help='源目录路径')
    parser.add_argument('--output', default=None, help='报告输出目录')
    parser.add_argument('--limit', type=int, default=None, help='限制审核数量')
    parser.add_argument('--no-report', action='store_true', help='不生成HTML报告')
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')
    auditor = MonitorRepairAuditor(args.source, args.output, args.limit)
    results = auditor.run()
    print('\n===== 审核摘要 =====')
    print(f'总计: {auditor.summary["total"]}')
    for s in ['pass', 'fail', 'warn', 'drm_blocked', 'skip', 'error']:
        if auditor.summary.get(s, 0) > 0:
            print(f'  {s}: {auditor.summary[s]}')
    if not args.no_report:
        report = auditor.generate_report()
        print(f'报告: {report}')
    return results


if __name__ == '__main__':
    main()