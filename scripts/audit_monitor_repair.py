"""
GXJ监控维修结算单审核 - 核心审核主脚本
v1.1 — 10维度审核 + 业务类型判断
维度: 附件齐全性、数量一致性、打卡时间、人工费、交通费、运费、非常规项目、签字、管理费、综合判定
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
_SETTLEMENT_KW = ['结算单', '结算表']
_ACCEPTANCE_KW = ['验收单', '验工单', '手工单', '签证单', '手工服务单']
_CLOCK_PHOTO_KW = ['打卡', '进场', '退场', '离场', '出场']
_CONSTRUCTION_PHOTO_KW = ['施工照片', '维修照片', '完工照片']
_NON_STANDARD_KW = ['非合同价', '非常规', '议价']
_MAP_KW = ['地图', '导航', '路线']
_TRAIN_KW = ['高铁', '火车', '动车', '车票', '票据']
_RECEIPT_KW = ['收据', '运费收据', '快递单', '物流单']
_MONITOR_REPAIR_KW = ['监控', 'AP', '弱电维修', '弱电维护', '监控维修', '监控维护']
_DECORATION_MONITOR_KW = ['装修监控', '装修新增', '监控新增', '监控装修', '装修施工监控']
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
            if not f.startswith('.') and not f.startswith('~'): all_names.append(f)
    name_text = ' '.join(all_names)
    has_monitor_kw = any(kw in name_text for kw in _MONITOR_REPAIR_KW)
    is_decoration = any(kw in name_text for kw in _DECORATION_MONITOR_KW)
    if is_decoration:
        return False, '属于装修监控工作流'
    if excel_data:
        metadata = excel_data.get('metadata', {})
        fees = excel_data.get('fees', {})
        biz_type = str(metadata.get('business_type', '') or metadata.get('业务类型', '') or '').strip()
        if biz_type:
            if any(kw in biz_type for kw in _DECORATION_MONITOR_KW): return False, f'业务类型"{biz_type}"属于装修监控'
            if any(kw in biz_type for kw in _MONITOR_REPAIR_KW): return True, f'业务类型"{biz_type}"属于监控维修'
        if fees.get('设备利旧安装费') or fees.get('设备利旧安装'): return False, '存在设备利旧安装费，属于装修监控'
        if fees.get('交通费') or fees.get('交通费合计'): return True, '存在交通费，属于监控维修'
    if has_monitor_kw: return True, '文件名含监控维修关键词'
    return None, '无法确定业务类型，需人工判断'

def load_config():
    config_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'config', 'default.json')
    try:
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f: return json.load(f)
    except Exception as e: logger.warning(f'加载配置失败: {e}')
    return {'source_dir': r'd:\096072\Desktop\工作流审批附件', 'fee_rates_path': 'references/fee_rates.json',
            'test_limit': 10, 'labor_unit_price': 320, 'city_transport_daily_limit': 50,
            'non_standard_threshold': 5000, 'map_screenshot_tolerance': 1.05}

def load_fee_rates():
    rates_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'references', 'fee_rates.json')
    try:
        if os.path.exists(rates_path):
            with open(rates_path, 'r', encoding='utf-8') as f: return json.load(f)
    except Exception as e: logger.warning(f'加载费率表失败: {e}')
    return None

def _match_supplier_name(query_name, json_name):
    if not query_name or not json_name: return False
    if query_name == json_name: return True
    if query_name in json_name or json_name in query_name: return True
    suffixes = ['有限责任公司', '股份有限公司', '有限公司', '责任公司',
                '机电设备工程有限公司', '建设工程有限公司', '智能科技有限公司',
                '网络科技有限公司', '机电设备有限公司', '工程有限公司',
                '科技有限公司', '商行', '经营部', '服务部']
    q_core, j_core = query_name, json_name
    for sfx in sorted(suffixes, key=len, reverse=True):
        q_core = q_core.replace(sfx, ''); j_core = j_core.replace(sfx, '')
    return bool(q_core and j_core and (q_core in j_core or j_core in q_core))

def lookup_weak_current_rate(supplier_name, region=None):
    fee_rates_data = load_fee_rates()
    if not fee_rates_data or not supplier_name: return None, None
    suppliers = fee_rates_data.get('suppliers', [])
    if region:
        for sup in suppliers:
            if _match_supplier_name(supplier_name, sup.get('name', '')) and region == sup.get('region', ''):
                return sup.get('weak_current_repair_rate'), sup
        for sup in suppliers:
            if _match_supplier_name(supplier_name, sup.get('name', '')):
                for kw in sup.get('region_keywords', []):
                    if kw in region: return sup.get('weak_current_repair_rate'), sup
    for sup in suppliers:
        if _match_supplier_name(supplier_name, sup.get('name', '')):
            return sup.get('weak_current_repair_rate'), sup
    return None, None

def _find_settlement_file(folder_path):
    for root, dirs, files in os.walk(folder_path):
        for f in files:
            if f.startswith('.') or f.startswith('~'): continue
            ext = os.path.splitext(f)[1].lower()
            if ext in ('.xlsx', '.xls') and any(kw in f for kw in _SETTLEMENT_KW):
                fp = os.path.join(root, f)
                if not is_drm_file(fp): return fp
    return None

def extract_department(folder_path):
    fp = _find_settlement_file(folder_path)
    if not fp: return None
    try:
        import openpyxl
        wb = openpyxl.load_workbook(fp, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 30, 30), max_col=min(ws.max_column or 15, 15)):
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and '维修接受部门' in cell.value:
                        neighbor = ws.cell(row=cell.row, column=cell.column + 1)
                        if neighbor.value and str(neighbor.value).strip():
                            wb.close(); return str(neighbor.value).strip()
        wb.close()
    except: pass
    return None

def extract_supplier_name(folder_path, excel_data=None):
    if excel_data:
        metadata = excel_data.get('metadata', {})
        for key in ['supplier_name', '供应商名称', '供应商', '施工单位']:
            val = metadata.get(key)
            if val and str(val).strip(): return str(val).strip()
    fp = _find_settlement_file(folder_path)
    if not fp: return None
    try:
        import openpyxl
        wb = openpyxl.load_workbook(fp, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 30, 30), max_col=min(ws.max_column or 15, 15)):
                for cell in row:
                    val = str(cell.value or '').strip()
                    if any(kw in val for kw in ['供应商', '施工单位', '服务方', '承包方']):
                        neighbor = ws.cell(row=cell.row, column=cell.column + 1)
                        if neighbor.value and str(neighbor.value).strip():
                            wb.close(); return str(neighbor.value).strip()
        wb.close()
    except: pass
    return None

def extract_construction_days(folder_path, excel_data=None):
    """提取施工天数"""
    if excel_data:
        metadata = excel_data.get('metadata', {})
        for key in ['construction_days', '施工天数', '工作天数', '维修天数']:
            val = metadata.get(key)
            if val is not None:
                try: return float(val)
                except: pass
    fp = _find_settlement_file(folder_path)
    if not fp: return None
    try:
        import openpyxl
        wb = openpyxl.load_workbook(fp, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 50, 50), max_col=min(ws.max_column or 15, 15)):
                for cell in row:
                    val = str(cell.value or '').strip()
                    if any(kw in val for kw in ['施工天数', '工作天数', '维修天数']):
                        neighbor = ws.cell(row=cell.row, column=cell.column + 1)
                        nv = neighbor.value
                        if nv is not None:
                            try: wb.close(); return float(nv)
                            except: pass
                        nums = re.findall(r'(\d+(?:\.\d+)?)', val)
                        if nums: wb.close(); return float(nums[0])
        wb.close()
    except: pass
    return None

def extract_business_type(folder_path, excel_data=None):
    if excel_data:
        metadata = excel_data.get('metadata', {})
        for key in ['business_type', '业务类型', '工作流类型']:
            val = metadata.get(key)
            if val and str(val).strip(): return str(val).strip()
    fp = _find_settlement_file(folder_path)
    if not fp: return None
    try:
        import openpyxl
        wb = openpyxl.load_workbook(fp, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 30, 30), max_col=min(ws.max_column or 15, 15)):
                for cell in row:
                    val = str(cell.value or '').strip()
                    if any(kw in val for kw in ['业务类型', '工作流类型']):
                        neighbor = ws.cell(row=cell.row, column=cell.column + 1)
                        if neighbor.value and str(neighbor.value).strip():
                            wb.close(); return str(neighbor.value).strip()
        wb.close()
    except: pass
    return None

def match_region(department, fee_rates_data=None):
    if not department: return None
    if not fee_rates_data: fee_rates_data = load_fee_rates()
    if not fee_rates_data: return None
    for sup in fee_rates_data.get('suppliers', []):
        for kw in sup.get('region_keywords', []):
            if kw in department: return sup.get('region')
    return None

# === 文件分类 ===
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

# === 维度4: 打卡时间 ===
def check_clock_time(folder_path, classification=None):
    if classification is None: classification = classify_folder(folder_path)
    issues, status, details = [], 'pass', {}
    if not classification['has_clock_photo']:
        return {'status': 'warn', 'issues': ['无打卡照片，无法检查打卡时间'], 'details': details}
    details['clock_photo_count'] = len(classification['clock_files'])
    ocr_results = []
    try:
        ocr_path = os.path.join(os.path.expanduser('~'), '.joycode', 'skills', 'watermark-ocr-extract', 'scripts')
        if os.path.isdir(ocr_path):
            if ocr_path not in sys.path: sys.path.insert(0, ocr_path)
            try:
                from watermark_ocr import extract_watermarks_from_folder
                ocr_results = extract_watermarks_from_folder(folder_path)
                details['ocr_success'] = True
            except ImportError:
                details['ocr_success'] = False; issues.append('水印OCR模块不可用，打卡时间需人工核实'); status = 'warn'
        else:
            details['ocr_success'] = False; issues.append('水印OCR技能未安装，打卡时间需人工核实'); status = 'warn'
    except Exception as e:
        details['ocr_success'] = False; issues.append(f'水印OCR执行异常: {e}'); status = 'warn'
    if ocr_results:
        details['ocr_results'] = ocr_results
        valid = [r for r in ocr_results if r.get('date') or r.get('time')]
        if not valid: issues.append('打卡照片未提取到有效水印时间'); status = 'warn'
        else: details['valid_time_count'] = len(valid)
    return {'status': status, 'issues': issues, 'details': details}

# === 维度5: 人工费（含夜间加班） ===
def check_labor_fee(excel_data, config=None):
    """
    人工费检查 — 4档系数+夜间加班:
    - ≤4h: 系数0.5 → 160元
    - 4-10h: 系数1.0 → 320元
    - >10h且≤22:00: 每半小时20元
    - >22:00加班: ≤4h系数1.0, >4h系数2.0
    人工单价: 320元
    """
    if config is None: config = load_config()
    issues, status, details = [], 'pass', {}
    unit_price = config.get('labor_unit_price', 320)
    details['unit_price'] = unit_price
    if excel_data is None: return {'status': 'skip', 'issues': ['无结算单数据'], 'details': details}
    items, fees = excel_data.get('items', []), excel_data.get('fees', {})
    labor_item = None
    for item in items:
        if '人工' in str(item.get('name', '') or ''): labor_item = item; break
    if labor_item is None:
        if fees.get('人工费') or fees.get('人工费合计'):
            return {'status': 'pass', 'issues': [], 'details': details}
        return {'status': 'warn', 'issues': ['未找到人工费数据'], 'details': details}
    qty = labor_item.get('quantity', 0) or 0
    unit = str(labor_item.get('unit', '') or '').strip()
    amount = labor_item.get('amount', 0) or 0
    remark = str(labor_item.get('remark', '') or item.get('备注', '') or '').strip()
    details.update({'labor_quantity': qty, 'labor_unit': unit, 'labor_amount': amount})
    if labor_item.get('unit_price') and labor_item['unit_price'] != unit_price:
        issues.append(f'人工单价{labor_item["unit_price"]}元与标准{unit_price}元不一致'); status = 'warn'
    # 判断是否夜间加班
    is_night_overtime = '加班' in remark or '夜间' in remark or '晚上' in remark or '夜班' in remark
    if qty > 0 and unit in ('小时', 'h', 'H', '时', '天', '日', '人天', '人次'):
        # 按小时计算
        hours = qty if unit in ('小时', 'h', 'H', '时') else qty * 8  # 天→小时
        details['hours'] = hours
        if is_night_overtime:
            # 夜间加班: ≤4h系数1.0, >4h系数2.0
            if hours <= 4:
                expected = unit_price * 1.0 * (qty if unit in ('小时', 'h', 'H', '时') else 1)
                details['coefficient'] = '夜间加班≤4h, 系数1.0'
            else:
                expected = unit_price * 2.0 * (qty if unit in ('小时', 'h', 'H', '时') else 1)
                details['coefficient'] = '夜间加班>4h, 系数2.0'
        else:
            # 正常工时
            if hours <= 4:
                expected = unit_price * 0.5
                details['coefficient'] = '≤4h, 系数0.5'
            elif hours <= 10:
                expected = unit_price * 1.0
                details['coefficient'] = '4-10h, 系数1.0'
            else:
                # >10h: 每半小时20元
                hh = math.ceil(hours * 2)
                expected = hh * 20
                details['coefficient'] = f'>10h, 每半小时20元×{hh}次'
        details['expected_amount'] = expected
        if abs(amount - expected) > 1:
            issues.append(f'人工费{amount}元与预期{expected}元不一致（{details["coefficient"]}，{qty}{unit}）')
            status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度6: 交通费（含施工天数精确校验） ===
def check_transport_fee(folder_path, excel_data, classification=None, config=None):
    """
    交通费检查 — 3种规则:
    1. 市内交通: ≤50元/天×2×施工天数
    2. 开车: 需地图截图，≤最小金额×1.05
    3. 高铁: 需票据，≤票面金额
    """
    if config is None: config = load_config()
    if classification is None: classification = classify_folder(folder_path)
    issues, status, details = [], 'pass', {}
    daily_limit = config.get('city_transport_daily_limit', 50)
    if excel_data is None: return {'status': 'skip', 'issues': ['无结算单数据'], 'details': details}
    items, fees = excel_data.get('items', []), excel_data.get('fees', {})
    transport_item = None
    for item in items:
        if '交通' in str(item.get('name', '') or ''): transport_item = item; break
    transport_fee = fees.get('交通费') or fees.get('交通费合计')
    if transport_item: transport_fee = transport_item.get('amount', 0) or 0
    if not transport_fee and not transport_item:
        details['transport_fee'] = 0; return {'status': 'pass', 'issues': [], 'details': details}
    actual = transport_fee if transport_fee else (transport_item.get('amount', 0) or 0)
    details['transport_fee'] = actual
    has_map, has_train = classification.get('has_map', False), classification.get('has_train_ticket', False)
    if has_train:
        details['transport_type'] = '高铁'
        if not classification.get('train_files'): issues.append('高铁交通费缺少票据截图'); status = 'warn'
    elif has_map: details['transport_type'] = '开车'
    else: details['transport_type'] = '市内'
    # 提取施工天数
    construction_days = extract_construction_days(folder_path, excel_data)
    details['construction_days'] = construction_days
    if details.get('transport_type') == '市内' and actual > 0:
        details['daily_limit'] = daily_limit
        if construction_days and construction_days > 0:
            max_fee = daily_limit * 2 * construction_days
            details['max_city_transport'] = max_fee
            if actual > max_fee:
                issues.append(f'市内交通费{actual}元超过上限{max_fee}元（{daily_limit}×2×{construction_days}天）')
                status = 'fail'
            else:
                issues.append(f'市内交通费{actual}元≤上限{max_fee}元（{daily_limit}×2×{construction_days}天）')
        else:
            issues.append(f'市内交通费{actual}元，需核实是否≤{daily_limit}元/天×2×施工天数（未提取到施工天数）')
            status = 'warn'
    elif details.get('transport_type') == '开车' and actual > 0:
        issues.append(f'开车交通费{actual}元，需核实地图截图金额'); status = 'warn'
    elif details.get('transport_type') == '高铁' and actual > 0:
        issues.append(f'高铁交通费{actual}元，需核实票面金额'); status = 'warn'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度7: 运费 ===
def check_shipping_fee(excel_data, classification=None, config=None):
    if config is None: config = load_config()
    if classification is None: classification = {}
    issues, status, details = [], 'pass', {}
    if excel_data is None: return {'status': 'skip', 'issues': ['无结算单数据'], 'details': details}
    items, fees = excel_data.get('items', []), excel_data.get('fees', {})
    shipping_item = None
    for item in items:
        name = str(item.get('name', '') or '')
        if '运费' in name or '快递' in name or '物流' in name: shipping_item = item; break
    shipping_fee = fees.get('运费') or fees.get('运费合计')
    if shipping_item: shipping_fee = shipping_item.get('amount', 0) or 0
    if not shipping_fee and not shipping_item:
        details['shipping_fee'] = 0; return {'status': 'pass', 'issues': [], 'details': details}
    actual = shipping_fee if shipping_fee else (shipping_item.get('amount', 0) or 0)
    details['shipping_fee'] = actual
    if not classification.get('has_receipt', False):
        issues.append(f'运费{actual}元缺少运费收据/快递单'); status = 'fail'
    return {'status': status, 'issues': issues, 'details': details}

# === 维度8: 非常规项目 ===
def check_non_standard(excel_data, classification=None, config=None):
    if config is None: config = load_config()
    if classification is None: classification = {}
    issues, status, details = [], 'pass', {}
    threshold = config.get('non_standard_threshold', 5000)
    if excel_data is None: return {'status': 'skip', 'issues': ['无结算单数据'], 'details': details}
    items = excel_data.get('items', [])
    non_standard_items = []
    for item in items:
        remark = str(item.get('remark', '') or item.get('备注', '') or '')
        amount = item.get('amount', 0) or 0
        if '非合同价' in remark or '非常规' in remark:
            non_standard_items.append({'name': str(item.get('name', '') or ''), 'amount': amount, 'remark': remark})
    details['non_standard_items'] = non_standard_items
    details['threshold'] = threshold
    high_value_ns = [i for i in non_standard_items if i['amount'] > threshold]
    if high_value_ns:
        if not classification.get('has_non_standard', False):
            for i in high_value_ns:
                issues.append(f'非常规项目"{i["name"]}"金额{i["amount"]}元>{threshold}元，缺少议价截图')
            status = 'fail'
        else:
            issues.append(f'有{len(high_value_ns)}项非常规项目>{threshold}元，已有议价截图')
    return {'status': status, 'issues': issues, 'details': details}

# === 维度9: 管理费 ===
def check_management_fee(excel_data, folder_path=None, config=None):
    """管理费 = 材料费合计 × weak_current_repair_rate"""
    if config is None: config = load_config()
    issues, status, details = [], 'pass', {}
    if excel_data is None: return {'status': 'skip', 'issues': ['无结算单数据'], 'details': details}
    items, fees, metadata = excel_data.get('items', []), excel_data.get('fees', {}), excel_data.get('metadata', {})
    material_fee = fees.get('材料费') or fees.get('材料费合计') or 0
    if not material_fee:
        for item in items:
            if '材料' in str(item.get('name', '') or ''): material_fee = item.get('amount', 0) or 0; break
    mgmt_fee = fees.get('管理措施费') or fees.get('管理费') or fees.get('管理费合计') or 0
    if not mgmt_fee:
        for item in items:
            if '管理' in str(item.get('name', '') or ''): mgmt_fee = item.get('amount', 0) or 0; break
    details['material_fee'] = material_fee
    details['management_fee'] = mgmt_fee
    if not material_fee or not mgmt_fee:
        issues.append('无法提取材料费或管理费数据'); return {'status': 'warn', 'issues': issues, 'details': details}
    supplier_name = extract_supplier_name(folder_path, excel_data) if folder_path else metadata.get('supplier_name', '')
    dept_name = metadata.get('dept_name', '')
    if not dept_name and folder_path: dept_name = extract_department(folder_path)
    region = match_region(dept_name) if dept_name else None
    rate, supplier_info = lookup_weak_current_rate(supplier_name, region)
    if rate is None:
        issues.append(f'未找到供应商"{supplier_name}"的弱电维修管理费率')
        return {'status': 'warn', 'issues': issues, 'details': details}
    details['rate'] = rate
    details['supplier_name'] = supplier_info.get('name', '') if supplier_info else supplier_name
    details['region'] = region
    expected_mgmt = round(material_fee * rate, 2)
    details['expected_management_fee'] = expected_mgmt
    details['actual_rate'] = round(mgmt_fee / material_fee, 6) if material_fee else None
    if abs(mgmt_fee - expected_mgmt) > 1:
        issues.append(f'管理费{mgmt_fee}元与预期{expected_mgmt}元不一致（材料费{material_fee}×费率{rate}）')
        status = 'fail'
    return {'status': status, 'issues': issues, 'details': details}

# === 状态判定 ===
STATUS_ICONS = {'pass': '✓', 'fail': '✗', 'warn': '⚠', 'error': '?', 'skip': '○', 'drm_blocked': '🔒'}

def _overall_status(results):
    statuses = [r.get('status', 'skip') for r in results if isinstance(r, dict)]
    if 'drm_blocked' in statuses: return 'drm_blocked'
    if 'fail' in statuses: return 'fail'
    if 'warn' in statuses: return 'warn'
    if all(s in ('pass', 'skip') for s in statuses): return 'pass'
    return 'warn'

# === 主审核类 ===
class MonitorRepairAuditor:
    """GXJ监控维修结算单审核器"""
    def __init__(self, source_dir=None, output_dir=None):
        self.config = load_config()
        self.source_dir = source_dir or self.config.get('source_dir', r'd:\096072\Desktop\工作流审批附件')
        self.output_dir = output_dir or os.path.join(self.source_dir, 'audit_reports')
        os.makedirs(self.output_dir, exist_ok=True)
        self.results = []

    def find_base_dir(self):
        env_dir = os.environ.get('GXJ_SOURCE_DIR')
        if env_dir and os.path.isdir(env_dir): return env_dir
        if os.path.isdir(self.source_dir): return self.source_dir
        cwd = os.getcwd()
        if os.path.isdir(cwd): return cwd
        return None

    def get_gxj_dirs(self, base_dir=None):
        if base_dir is None: base_dir = self.find_base_dir()
        if not base_dir or not os.path.isdir(base_dir): return []
        dirs = []
        for name in os.listdir(base_dir):
            full = os.path.join(base_dir, name)
            if os.path.isdir(full) and _GXJ_PATTERN.match(name): dirs.append(full)
        return sorted(dirs)

    def read_excel_data(self, folder_path):
        if read_settlement_excel is None: return None
        fp = _find_settlement_file(folder_path)
        if fp:
            try: return read_settlement_excel(fp)
            except Exception as e: logger.warning(f'读取结算单失败: {e}')
        return None

    def audit_one(self, folder_path):
        """审核单个GXJ目录 — 9维度检查+业务类型判断"""
        folder_name = os.path.basename(folder_path)
        logger.info(f'开始审核: {folder_name}')
        classification = classify_folder(folder_path)
        excel_data = self.read_excel_data(folder_path)
        results = {
            'folder': folder_name,
            'folder_path': folder_path,
            'timestamp': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'checks': {},
            'overall_status': 'pass',
            'all_issues': [],
            'metadata': {},
        }
        # 业务类型判断
        is_mr, reason = is_monitor_repair_workflow(folder_path, excel_data)
        results['metadata']['is_monitor_repair'] = is_mr
        results['metadata']['business_type_reason'] = reason
        if is_mr is False:
            results['overall_status'] = 'skip'
            results['all_issues'].append(f'非监控维修工作流: {reason}')
            logger.info(f'{folder_name} 非监控维修: {reason}')
            return results
        if is_mr is None:
            results['all_issues'].append(f'业务类型不确定: {reason}')
        # 提取元数据
        supplier = extract_supplier_name(folder_path, excel_data)
        dept = extract_department(folder_path)
        biz_type = extract_business_type(folder_path, excel_data)
        days = extract_construction_days(folder_path, excel_data)
        results['metadata'].update({'supplier_name': supplier, 'department': dept,
                                     'business_type': biz_type, 'construction_days': days})
        # 维度1-9
        for check_name, check_func, check_args in [
            ('attachments', check_attachments, (folder_path, classification)),
            ('signatures', check_signatures, (folder_path, classification)),
            ('quantity', check_quantity_consistency, (folder_path, excel_data)),
            ('clock_time', check_clock_time, (folder_path, classification)),
            ('labor_fee', check_labor_fee, (excel_data, self.config)),
            ('transport_fee', check_transport_fee, (folder_path, excel_data, classification, self.config)),
            ('shipping_fee', check_shipping_fee, (excel_data, classification, self.config)),
            ('non_standard', check_non_standard, (excel_data, classification, self.config)),
            ('management_fee', check_management_fee, (excel_data, folder_path, self.config)),
        ]:
            try:
                r = check_func(*check_args)
                results['checks'][check_name] = r
                results['all_issues'].extend(r.get('issues', []))
            except Exception as e:
                logger.error(f'维度{check_name}审核异常: {e}')
                results['checks'][check_name] = {'status': 'error', 'issues': [f'审核异常: {e}']}
                results['all_issues'].append(f'{check_name}审核异常: {e}')
        results['overall_status'] = _overall_status(list(results['checks'].values()))
        logger.info(f'审核完成: {folder_name} → {results["overall_status"]}')
        return results

    def audit_all(self, base_dir=None, limit=None):
        if limit is None: limit = self.config.get('test_limit', 10)
        gxj_dirs = self.get_gxj_dirs(base_dir)
        if not gxj_dirs:
            logger.warning('未找到GXJ目录')
            return []
        if limit and len(gxj_dirs) > limit:
            logger.info(f'限制审核前{limit}个目录（共{len(gxj_dirs)}个）')
            gxj_dirs = gxj_dirs[:limit]
        self.results = []
        for d in gxj_dirs:
            try:
                r = self.audit_one(d)
                self.results.append(r)
            except Exception as e:
                logger.error(f'审核异常 {os.path.basename(d)}: {e}')
                self.results.append({
                    'folder': os.path.basename(d), 'folder_path': d,
                    'overall_status': 'error', 'all_issues': [f'审核异常: {e}'],
                    'checks': {}, 'timestamp': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'metadata': {},
                })
        return self.results

    def get_summary(self):
        summary = {'total': len(self.results), 'pass': 0, 'fail': 0, 'warn': 0, 'drm_blocked': 0, 'error': 0, 'skip': 0}
        for r in self.results:
            s = r.get('overall_status', 'error')
            summary[s] = summary.get(s, 0) + 1
        return summary

# === 入口函数 ===
def audit_folder(folder_path):
    auditor = MonitorRepairAuditor()
    return auditor.audit_one(folder_path)

def audit_all(source_dir=None, limit=None):
    auditor = MonitorRepairAuditor(source_dir=source_dir)
    return auditor.audit_all(limit=limit)

if __name__ == '__main__':
    import argparse
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')
    parser = argparse.ArgumentParser(description='GXJ监控维修结算单审核')
    parser.add_argument('--source', help='源目录路径')
    parser.add_argument('--folder', help='审核单个目录')
    parser.add_argument('--limit', type=int, default=10, help='批量审核数量限制')
    parser.add_argument('--output', help='报告输出目录')
    args = parser.parse_args()
    if args.folder:
        result = audit_folder(args.folder)
        print(json.dumps(result, ensure_ascii=False, indent=2, default=str))
    else:
        results = audit_all(source_dir=args.source, limit=args.limit)
        summary = {'total': len(results)}
        for r in results:
            s = r.get('overall_status', 'error')
            summary[s] = summary.get(s, 0) + 1
        print(json.dumps(summary, ensure_ascii=False, indent=2))