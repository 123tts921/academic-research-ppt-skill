# Academic Research PPT Skill（V4.2）

中文学术与科研汇报 PPT 的 ZCode Skill：原创设计的蓝白/紫双色学术视觉体系与七阶段制作流程，产出**可编辑、可追溯、无 AI 味**的学术 PPT（开题 / 中期 / 学位答辩 / 组会文献汇报 / 课题进展）。

## 特性

- **六条硬规则**（SKILL.md 第 0 节）：
  1. 视觉——品牌固定（brand.md 固化主色/字体/LOGO），禁通用装饰素材
  2. 版式——按内容匹配（时间轴/分栏/象限/漏斗…），禁纯文字堆叠，数据一律图表化
  3. 排版——纵向均匀铺满、重心下沉，下半页留白 >25% 判不合格
  4. 逻辑——每页标题 = 结论句，核心观点加粗 + 强调色高亮，交付前金字塔校验
  5. 内容——真实数据带时间与来源，无法核实标「待补充」，禁黑话与空洞框架
  6. 字号——标题 24pt(32px) / 正文 15pt(20px) / 注释 12pt(16px) 硬下限，宁精简不缩字
- **样式库五节**（42 页模板库逐页对应）：封面 5 款、目录 3 款、章节页 3 款、页眉 4 种——用户选型；正文组合 29 种——按内容自动选
- **双配色**：蓝白模板本色（PRIMARY `#24498C`）与紫色方案（`#6F4385` / `#D9C3DF`），两套 42 页模板库同构
- **双轨自检**：`render_check.py`（pptx → 逐页 PNG 渲染）+ `ppt_qa_audit.py` / `pptx_style_kit.py` 脚本审查

## 文件结构

```text
Academic_Research_PPT_Skill_V4.0_Package/
├── SKILL.md                                  # Skill 主文件（硬规则 + 选型关口 + 七阶段流程）
├── references/
│   ├── visual-dna.md                         # 像素级视觉规格（蓝白/紫双色板、栅格、组件、图表规范）
│   ├── layout-catalog.md                     # 样式库五节 + 内容→版式映射表
│   └── qa-checklist.md                       # 交付前三张清单（去AI味/铺满/证据逻辑）
├── assets/
│   ├── Academic_Research_PPT_Template_Library_v4.0.pptx            # V4.0 原库（16 页，保留）
│   ├── Academic_Research_PPT_Template_Library_v4.1.pptx            # 蓝白全库（42 页，含 29 种正文组合）
│   ├── Academic_Research_PPT_Template_Library_v4.1_Purple.pptx     # 紫色全库（42 页，与蓝白完全同构）
│   └── brand-template.md                     # 品牌配置模板（蓝白/紫色两套预设）
└── scripts/
    ├── render_check.py                       # 渲染自检：pptx → 逐页 PNG（依赖 LibreOffice + pymupdf）
    ├── ppt_qa_audit.py                       # 质量审查脚本
    └── pptx_style_kit.py                     # 样式工具脚本
```

## 安装（ZCode）

把整个包复制为用户级 skill 目录（目录名须与 SKILL.md 的 `name` 一致）：

```text
Windows: C:\Users\<你>\.zcode\skills\academic-research-ppt\
```

重启 ZCode 后生效。对话中提到"做 PPT / 答辩 PPT / 组会汇报"即自动触发，也可显式说"用 academic-research-ppt"。

## 使用流程

1. 复制 `assets/brand-template.md` 到项目目录改名 `brand.md`，选蓝白或紫色预设（或自定义主色），填 LOGO；
2. Skill 先产出理解卡与大纲（含样式选型单：封面/目录/章节页/页眉各 1 个推荐默认），确认后逐页制作；
3. 正文组合由 skill 按内容映射自动选版式，从模板库复制对应编号页替换内容；
4. 交付前跑 `scripts/render_check.py` 逐页渲染，按 `references/qa-checklist.md` 三张清单过检。

## 说明

- 模板库不含任何机构官方标识；校徽、校名均为占位符，使用时替换为你自己的素材。
- 所有示例数字均标注「示意 / 待补充」，禁止当作真实数据使用。
- 依赖：Python 3.10+、python-pptx、LibreOffice（渲染自检）、pymupdf（可选）。
