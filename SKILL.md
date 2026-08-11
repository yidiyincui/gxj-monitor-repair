---
name: gxj-monitor-repair
description: GXJ监控维修结算单审核 - 附件齐全性+数量一致性+打卡时间+人工费+交通费+运费+非常规项目+签字+管理费+独立HTML报告。仅适用于GXJ开头的监控维修工作流（业务类型带"监控"或"AP"字样，但不属于装修监控的工作流）。当用户提到"监控维修审核"、"监控维修结算"、"AP维修审核"等关键词时触发此技能。
metadata:
  short-description: GXJ监控维修结算单审核
  version: "1.1"
---

# GXJ监控维修结算单审核

## 功能概述
对GXJ监控维修工作流的结算单进行全面自动化审核，生成独立HTML审核报告。**仅适用于监控维修工作流**（业务类型含"监控"或"AP"，不属于装修监控）。

## 适用范围判断
| 条件 | 说明 |
|------|------|
| 业务类型含"监控"或"AP" | 满足此条件进入监控维修判断 |
| 不属于装修监控 | 排除装修监控工作流后，确认为监控维修 |
| 工单号以GXJ开头 | 匹配GXJ工单编号格式 |

**排除规则**：业务类型含"装修监控"/"装修新增"/"监控新增"→属于装修监控，不适用本技能。
**判断函数**：`is_monitor_repair_workflow(folder_path, excel_data)` → 返回 `(is_monitor_repair: bool|None, reason: str)`

## 审核维度（9+1项）

### 1. 附件齐全性检查
必须包含以下4类附件：
| 附件类型 | 识别规则 |
|---------|---------|
| 结算单 | Excel表格，文件名含"结算单"/"结算表" |
| 验收单/手工单 | 文件名含"验收单"/"验工单"/"手工单"/"签证单" |
| 打卡照片 | 文件名含"打卡"/"进场"/"退场"/"离场"/"出场" |
| 施工/完工照片 | 文件名含"施工照片"/"维修照片"/"完工照片" |

### 2. 签字检查
- 检查结算单中供应商签字和甲方签字栏
- DRM文件标记为"需人工确认"
- **仅核对是否签字，不核对签字是否正确**

### 3. 数量一致性审核
- 读取结算单表格中的数量
- 与手工单（验收单）中的数量比对
- **手写数字**：无法OCR识别时标注为"人工审核"
- 非手写数字：自动比对，不一致则标记fail

### 4. 打卡照片时间审核
- 使用 `watermark-ocr-extract` 技能提取打卡照片水印时间
- 比对水印时间与结算单填写的施工时间
- 不一致则标记fail

### 5. 人工费审核
**计算规则**：
| 施工时长 | 系数 | 说明 |
|---------|------|------|
| ≤4h | 0.5 × 人数 | 半天 |
| 4-10h | 1.0 × 人数 | 全天 |
| >10h且≤22:00 | 每半小时20元 | 不足半小时不计算 |
| >22:00且≤4h | 1.0 × 人数 | 夜间加班 |
| >22:00且>4h | 2.0 × 人数 | 夜间加班加倍 |

**人工单价**: 320元/人·系数
**审核公式**: 结算人工费 ≤ 计算人工 × 320 → pass，否则 fail
**夜间加班判断**: 备注含"加班"/"夜间"/"晚上"/"夜班"关键词

### 6. 交通费审核
| 交通方式 | 审核规则 |
|---------|---------|
| 市内交通 | 交通费 ≤ 50 × 2 × 施工天数（自动提取施工天数） |
| 开车 | 需地图截图（选km最短），结算金额 ≤ 地图最小金额 × 1.05 |
| 高铁 | 需高铁票据，结算交通费 ≤ 高铁票金额 |

**施工天数提取**: `extract_construction_days()` 从结算单Excel提取"施工天数"/"工作天数"/"维修天数"字段

### 7. 运费审核
- 有运费则需运费收据/快递单
- OCR能识别则自动核对
- OCR不能识别则标注"人工核对"

### 8. 非常规项目审核
- 备注含"非合同价"且结算金额>5000：需非常规议价截图
- 议价截图中的单价或总价需与结算单一致

### 9. 管理费审核
- **计算公式**: 管理费 = 材料费合计 × 管理费费率
- **费率来源**: `references/fee_rates.json` 中的 `weak_current_repair_rate`（弱电-弱电维修-管理费）
- **匹配逻辑**: 根据供应商名称+区域查询对应费率（3轮匹配：精确region→关键词region→无区域）
- **供应商提取**: `extract_supplier_name()` 从结算单Excel提取
- **费率数据固定不变**，变更时需人工通知更新

### 10. 综合判定与HTML报告
- **独立HTML报告**，不与GXJ一体化、GXJ装修监控、GXJ日常维修混在一起
- 综合状态：drm_blocked > fail > warn > pass
- 输出目录: `audit_reports/`
- 文件名格式: `monitor_repair_audit_YYYYMMDD_HHMMSS.html`

## 运行模式
| 命令 | 说明 |
|-----|------|
| "测试" | 仅处理前10个文件夹 |
| "运行" | 处理全部文件夹 |

## 配置文件
`config/default.json`:
```json
{
  "source_dir": "d:\\096072\\Desktop\\工作流审批附件",
  "fee_rates_path": "references/fee_rates.json",
  "test_limit": 10,
  "labor_unit_price": 320,
  "city_transport_daily_limit": 50,
  "non_standard_threshold": 5000,
  "map_screenshot_tolerance": 1.05
}
```

## 串联技能
- `settlement-workflow-hub`: 附件下载+解压+Excel读取（`excel_reader.py`）
- `watermark-ocr-extract`: 打卡照片水印OCR时间提取
- `gxj-integrated-audit`: 一体化审核（非监控维修类型由此技能处理）

## 费率数据说明
费率数据来源于 `d:\096072\Desktop\采购工作交接\【2、本地化招标策略】\12、下单清单&费率汇总\【中标供应商费率】.xlsx`，
已固化到 `references/fee_rates.json`，**不可自动变更**，需人工通知时才更新。

监控维修使用字段: `weak_current_repair_rate`（弱电-弱电维修-管理费）

## 目录结构
```
gxj-monitor-repair/
├── SKILL.md
├── config/
│   └── default.json           # 配置文件
├── scripts/
│   ├── __init__.py            # 包初始化
│   ├── audit_monitor_repair.py  # 核心审核主脚本
│   └── report_generator.py      # HTML报告生成
├── references/
│   └── fee_rates.json         # 固化供应商费率数据
└── audit_reports/             # 报告输出目录
```

## 串联接口
1. `MonitorRepairAuditor(source_dir, output_dir)` - 创建审核器实例
2. `auditor.audit_one(folder_path)` - 审核单个文件夹
3. `auditor.audit_all(base_dir, limit)` - 批量审核
4. `auditor.get_summary()` - 获取审核统计摘要
5. `generate_merged_html(results, output_path)` - 生成HTML报告
6. `is_monitor_repair_workflow(folder_path, excel_data)` - 业务类型判断
7. `audit_folder(folder_path)` - 便捷入口：审核单个目录
8. `audit_all(source_dir, limit)` - 便捷入口：批量审核