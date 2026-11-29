# Academic Research PPT Skill V4.2｜使用说明

> V4.0 → V4.1 → V4.2：完整保留 V4.0（16 页）与 V4.1（30 页）全部设计；V4.2 扩展 12 款高频学术正文组合至**蓝白 / 紫色双色 42 页完全同构库**，修复原模板细节瑕疵，并新增工程构建库（`pptx_style_kit.py`）与交付前自动化 QA 脚本（`ppt_qa_audit.py`）。

## V4.2 完善要点

1. **样式库扩至 42 页（蓝白与紫色完全同构）**：
   - 封面 5 款（COV-01–05）｜目录 3 款（TOC-01–03）｜章节页 3 款（DIV-01–03）｜页眉 4 种（HDR-A–D）｜收束 2 款（END-01/02）
   - 正文组合 **29 种**（原 17 种 + 新增 12 种：`GRID4`、`4COL`、`CHARTTBL`、`TEXTFIG`、`FIGSTEP`、`CENTERFIG`、`TREE2`、`MAP2`、`GANTT`、`MECHEVID`、`STATRES`、`EXPFLOW`）
   - 同步修复基础页细节：清理 p16/p26 连接线投影残留，修正 p05/p06 深浅色跨界页脚、p28 圆形 LOGO 折行及 p13/p16/p26 单字孤行折行。
2. **流程与字数硬规范（`SKILL.md`）**：
   - 增加**汇报时长 → 页数预算**与**汇报类型 → 推荐页序骨架**（`layout-catalog.md` §6）；
   - 增加 R6 **单项字数预算上限**、Stage ⑤ **五处口径一致校验**、Stage ⑥ **统一 `content.json` 最小字段规范**。
3. **自动化工程与自检工具（`scripts/`）**：
   - `scripts/pptx_style_kit.py`：双色板、零阴影、西文+东亚双字体与全套标准页眉/组件构建库；
   - `scripts/ppt_qa_audit.py`：一键检查字号下限、禁用黑话、投影残留、画布越界、缺东亚字体、R3 下半页留白与占位标记清单；
   - `scripts/render_check.py`：自动探测 LibreOffice 路径，支持 `--pages` 局部快速渲染巡检。

## 包内文件

```text
Academic_Research_PPT_Skill_V4.0_Package/
├── SKILL.md                                  # Skill 主文件（六条硬规则 + 时长预算 + 七阶段流程）
├── references/
│   ├── visual-dna.md                         # 像素级视觉规格（蓝白/紫双色板、栅格、组件、工程避坑）
│   ├── layout-catalog.md                     # 五节样式库（29 种正文组合 + 节奏规则 + 汇报类型页序骨架）
│   └── qa-checklist.md                       # 交付前三张清单 + 脚本/渲染双轨自检命令
├── assets/
│   ├── Academic_Research_PPT_Template_Library_v4.0.pptx            # V4.0 原库（16 页，保留基线）
│   ├── Academic_Research_PPT_Template_Library_v4.1.pptx            # 蓝白全库（42 页，含 29 种正文组合）
│   ├── Academic_Research_PPT_Template_Library_v4.1_Purple.pptx     # 紫色全库（42 页，与蓝白完全同构）
│   └── brand-template.md                     # 品牌配置模板（蓝白/紫色两套预设）
├── scripts/
│   ├── pptx_style_kit.py                     # 可复用 python-pptx 零阴影双色板组件库
│   ├── ppt_qa_audit.py                       # 自动化 QA 体检脚本（R1–R6 校验）
│   └── render_check.py                       # 渲染自检：pptx → 逐页 PNG（支持局部页段）
└── Academic_Research_PPT_V4.0_使用说明.md     # 本文件
```

## 模板库 42 页完整对照（蓝白 / 紫色两套同构）

| 页码 | 编号 | 内容 | 选型方 | 备注 |
|---|---|---|---|---|
| 1–5 | COV-01–05 | 五款封面 | 用户 | 基础库（已修 p05 页脚跨界） |
| 6–8 | TOC-01–03 | 三款目录 | 用户 | 基础库（已修 p06 页脚跨界） |
| 9–11 | DIV-01–03 | 三款章节页 | 用户 | 基础库 |
| 12 | CHART | 图表 + 三块解读 | 模型按内容 | 基础库 |
| 13 | 3COL | 三栏任务卡 | 模型按内容 | 基础库（已优化防孤字折行） |
| 14 | CMP | 双栏对比 + VS | 模型按内容 | 基础库 |
| 15 | QUAD | 象限矩阵 + 柱状图 | 模型按内容 | 基础库 |
| 16 | TIM | 四阶段时间轴 | 模型按内容 | 基础库（已去连接线投影） |
| 17 | KPI | 大数字卡 + 需求条 | 模型按内容 | 基础库 |
| 18 | FLOW | 四层流程链 | 模型按内容 | 基础库 |
| 19 | TBL | 进度条 + 对照表 | 模型按内容 | 基础库 |
| 20 | PST | 问题-依据-办法与止损 | 模型按内容 | 基础库 |
| 21 | ARCH | 机制结构图 | 模型按内容 | 基础库 |
| 22 | IMG3 | 三图并排 + 标注条 | 模型按内容 | 基础库 |
| 23 | CMP2 | 双图对比 | 模型按内容 | 基础库 |
| 24 | STEP | 阶梯递进 | 模型按内容 | 基础库 |
| 25 | CYCLE | 四步循环 | 模型按内容 | 基础库 |
| 26 | FUNNEL | 四层漏斗筛选 | 模型按内容 | 基础库（已去投影与防折行） |
| 27 | IMGKPI | 图 + 数据卡 | 模型按内容 | 基础库 |
| 28 | TBLF | 全宽表（HDR-D 演示） | 模型按内容 | 基础库（已修 LOGO 折行） |
| 29 | GRID4 | 2×2 图文四宫格（四类场景验证） | 模型按内容 | 新增正文组合 |
| 30 | 4COL | 四栏图文任务卡（编号+图位+成果） | 模型按内容 | 新增正文组合 |
| 31 | CHARTTBL | 左图右表 + 结论要点 | 模型按内容 | 新增正文组合 |
| 32 | TEXTFIG | 左要点卡 + 右大图结果 | 模型按内容 | 新增正文组合 |
| 33 | FIGSTEP | 左复合大图 + 右三步递进结论 | 模型按内容 | 新增正文组合 |
| 34 | CENTERFIG | 左右方法卡 + 中间核心架构图 | 模型按内容 | 新增正文组合 |
| 35 | TREE2 | 左层级论文框架树 + 右双核心要点 | 模型按内容 | 新增正文组合 |
| 36 | MAP2 | 左考核指标 → 右预期成果对照映射 | 模型按内容 | 新增正文组合 |
| 37 | GANTT | 多年度/多阶段实验任务矩阵表 | 模型按内容 | 新增正文组合 |
| 38 | MECHEVID | 左理论机制路径 + 右编号文献证据 | 模型按内容 | 新增正文组合 |
| 39 | STATRES | 双子图结果 + 2×2 统计卡 + 机制路径 | 模型按内容 | 新增正文组合 |
| 40 | EXPFLOW | 实验四步流程 + 试次序列 + 参数面板 | 模型按内容 | 新增正文组合 |
| 41–42 | END-01/02 | 结论 / 文献致谢 | 默认 | 基础库 |

## 使用方法

1. **建项目**：复制 `assets/brand-template.md` 到项目目录改名 `brand.md`，选蓝白或紫色预设（或自定义主色），填授权 LOGO。
2. **理解与大纲选型**：让模型按 Stage ①–② 出《理解卡》与 `outline.md`，一次性确认大纲与样式选型（封面/目录/章节页/页眉）。
3. **逐页制作**：正文组合由模型按 `layout-catalog.md` 自动匹配与交替排布；复制 42 页模板库对应页替换内容，或调用 `scripts/pptx_style_kit.py` 构建。
4. **交付前双轨检查**：
   ```bash
   python scripts/ppt_qa_audit.py <输出.pptx> --strict
   python scripts/render_check.py <输出.pptx> <输出目录>
   ```
   按 `references/qa-checklist.md` 三张清单逐页过完再交付。

## 同步安装提示

若你同时在 ZCode 中使用该 Skill，请将本包内更新后的 `SKILL.md`、`references/`、`assets/`、`scripts/` 同步到：

```text
C:\Users\wlll\.zcode\skills\academic-research-ppt\
```

## 授权说明

模板中的校徽、校名均为文字占位符，正式使用时替换为你已获授权的素材。
