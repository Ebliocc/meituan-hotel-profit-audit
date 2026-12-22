# 美团酒店结算账单利润诊断与促销防漏损 Agent Skill（V1.1）

一个面向中小型酒店/公寓商家的本地 **Agent Skill**，将美团后台导出的多 Sheet 结算对账单（`.xlsx`）自动化转化为**双交付成果**：
1. **结构化经营复盘周报**（`output/report.md`）：严守财务口径边界、锚定确定性数据，直接面向店长输出 P0/P1/P2 优化动作。
2. **极简单文件交互式 HTML 看板**（`output/dashboard.html`）：支持出租率滑块、保洁工资开关、月度耗材核验切换的实时重算沙盘，并支持浏览器一键导出 PDF。

> **在线交互 Demo（GitHub Pages）**：👉 [点击在线预览脱敏交互式经营看板（青禾城市公寓示例）](https://ebliocc.github.io/meituan-hotel-profit-audit/)（源码见 `docs/index.html`，本地亦可直接双击 `docs/index.html` 或 `examples/demo_dashboard.html` 打开）。

---

## 核心特性

- **零第三方依赖（兼容 Python 3.7+）**：`analyze_meituan.py` 与 `render_dashboard.py` 全部基于 Python 标准库实现，直接解析 `.xlsx` 底层 XML，无需安装 `pandas` / `openpyxl`，并确保 19 位 `美团订单号` 全程按字符串读取、绝不丢失精度。
- **动态表头定位与跨文件去重**：不写死表头行号，按特征列名自动识别 6 张 Sheet（`总表`、`订单详情`、`商家自促明细`、`调整明细`、`公益金额明细`、`预充值商促明细`），批量读取目录并按 `美团订单号` 与唯一结算周期去重合并。
- **三层账实勾稽校验**：
  - Layer 1：逐文件核对 `总表` 与 `订单详情` 逐行之和（容差 0.02 元）及行内恒等式；
  - Layer 2：核对 `订单详情.商家自促金额` 与 `商家自促明细` 按订单号汇总之和；
  - Layer 3：自动巡检 `调整明细`、`公益金额明细`、`预充值商促明细`、退款单（含正数回冲净额抵消与有效间夜折算）及未映射新促销活动。
- **计算与诊断严格解耦**：确定性 Python 引擎产出精确 `audit_result.json`，大模型仅负责撰写定性业务洞察 `insights.json` 与 `report.md`，严禁手算金额与比例；前端看板交互模拟器基于底层房量与月度成本实时重算，不硬编码派生余量。
- **财务口径与隐私安全红线**：
  - 严格区分 **“直接房务边际贡献”**（仅扣水电/布草/易耗品）与 **“房务经营余量”**（含保洁工资），明确声明不含房租、前台人力、物业宽带与折旧；
  - 住客姓名统一加盐脱敏（支持多人逗号拼接姓名分段脱敏），跨周匿名 ID 一致，支持连住拆单（`上一单离店日期 == 下一单入住日期`）与跨周复购客识别。

---

## 快速开始

### 1. 准备本地配置与账单
```bash
# 1) 复制配置模板为本地私有配置（该文件已在 .gitignore 中，不会上传 GitHub）
cp .agents/skills/meituan-hotel-profit-audit/config/cost_and_rules.example.json \
   .agents/skills/meituan-hotel-profit-audit/config/cost_and_rules.json

# 2) 编辑 cost_and_rules.json，填入你的门店名称、房量、月度四项房务开支及自定义 privacy_hash_salt
# 3) 将美团后台导出的单周或多周结算对账单（.xlsx）放入 data/ 目录
```

### 2. 运行确定性分析引擎
```bash
python .agents/skills/meituan-hotel-profit-audit/scripts/analyze_meituan.py \
  --input "data" \
  --config ".agents/skills/meituan-hotel-profit-audit/config/cost_and_rules.json" \
  --output "output/audit_result.json"
```
支持通过 CLI 参数临时覆盖配置（不修改原配置文件），例如：
```bash
python .agents/skills/meituan-hotel-profit-audit/scripts/analyze_meituan.py \
  --input "data" \
  --config ".agents/skills/meituan-hotel-profit-audit/config/cost_and_rules.json" \
  --output "output/audit_result.json" \
  --occupancy-rate 0.70 \
  --extra-consumable-per-night 3.5
```

### 3. 生成业务诊断并渲染单文件 HTML 看板
按 `.agents/skills/meituan-hotel-profit-audit/SKILL.md` 的四步闭环 SOP 生成 `output/insights.json` 与 `output/report.md` 后，执行：
```bash
python .agents/skills/meituan-hotel-profit-audit/scripts/render_dashboard.py \
  --audit "output/audit_result.json" \
  --insights "output/insights.json" \
  --output "output/dashboard.html"
```

### 4. 用脱敏 Demo 快速体验看板渲染
```bash
python .agents/skills/meituan-hotel-profit-audit/scripts/render_dashboard.py \
  --audit "examples/demo_audit_result.json" \
  --insights "examples/demo_insights.json" \
  --output "docs/index.html"
```

---

## 仓库目录结构

```text
meituan-hotel-workspace/
├── .gitignore                                       # 忽略 data/、output/ 及私有 cost_and_rules.json
├── README.md
├── .agents/
│   └── skills/
│       └── meituan-hotel-profit-audit/
│           ├── SKILL.md                             # V1.1 技能规范与四步闭环 SOP
│           ├── config/
│           │   └── cost_and_rules.example.json      # 脱敏配置模板（V1.1.0）
│           ├── references/
│           │   └── bad_cases.md                     # 真实账单 9 类 Bad Cases 沉淀（已脱敏）
│           ├── scripts/
│           │   ├── analyze_meituan.py               # 零依赖确定性审计与核算引擎
│           │   └── render_dashboard.py              # 零依赖单文件 HTML 看板渲染脚本
│           └── templates/
│               └── dashboard_template.html          # Apple 极简风交互式看板模板
├── docs/
│   └── index.html                                   # GitHub Pages 脱敏交互看板入口
└── examples/
    ├── demo_audit_result.json                       # 100% 虚构脱敏合成审计数据
    ├── demo_insights.json                           # 对应合成数据的诊断结论
    └── demo_dashboard.html                          # 渲染后的合成示例看板
```

---

## 真实账单 Bad Cases 沉淀与隐私说明

- 详尽的真实账单脏数据与边界处理经验（表头偏移、空周除零、退款正数回冲翻倍计数、全角括号房型分裂、钟点房混入间夜、多人逗号拼接姓名脱敏等）已脱敏沉淀于 [bad_cases.md](.agents/skills/meituan-hotel-profit-audit/references/bad_cases.md)。
- **隐私合规声明**：本公开仓库中 `examples/` 与 `docs/` 展示的全部数据均由合成脚本等比例扰动并替换虚构门店名、订单号与住客标识生成；真实经营账单（`data/`）、本地分析产物（`output/`）与私有门店配置（`config/cost_and_rules.json`）均已通过 `.gitignore` 严格隔离。
