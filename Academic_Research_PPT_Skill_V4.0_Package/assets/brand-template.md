# 品牌配置 brand.md（模板——复制到项目目录后填写）

一套 PPT 只用一套品牌系统。此文件一经确认，覆盖 visual-dna.md 的默认色与字体；版式结构不变。

```yaml
# 方案一（默认）：蓝白模板本色
primary: "#24498C"
deep:    "#16305E"   # 封面横幅、章节页底
mid:     "#3F6FB5"   # 图表第二系列
pale:    "#EAF1FA"   # 面板底
border:  "#C9D6E8"
ink:     "#1F2A3C"   # 正文
grey:    "#7A8494"   # 注释
# 强调色：只用于关键数字、风险、止损（每页 ≤3 处）
accent:  "#C03A2B"

# 字体
font_zh: "微软雅黑"    # 备选：思源黑体 / Noto Sans CJK SC
font_en: "Arial"

# 标识
logo_file: ""          # 授权 LOGO 文件路径；留空则用文字占位符
logo_position: "nav-right"   # nav-left | nav-right | cover-top | none
org_name: "学校 / 学院名称"
org_name_en: ""
```

```yaml
# 方案二：紫色（用户钦定 #6F4385 + #D9C3DF）——整体替换上面颜色段即可
primary: "#6F4385"
deep:    "#4B2B5E"
mid:     "#9C7BB0"
pale:    "#D9C3DF"
border:  "#D8C6E0"
ink:     "#2B2333"
grey:    "#7A8494"
accent:  "#C03A2B"   # 红色强调两套通用
```

现成 42 页同构模板库（均含 29 种正文组合，已清零阴影）：
- 蓝白方案：`assets/Academic_Research_PPT_Template_Library_v4.1.pptx`
- 紫色方案：`assets/Academic_Research_PPT_Template_Library_v4.1_Purple.pptx`
- 代码构建工具：`scripts/pptx_style_kit.py`（支持 `get_theme("blue")` / `get_theme("purple")` 及自定义色板覆盖）

填写原则：
1. 主色取自机构 VI 或已有汇报模板的主色（取色即可）；蓝白与紫色两套预设之外的自定义色，同样填进这段 yaml。
2. 强调色与主色拉开（暖红/橙红最佳），且全份只用这一个。
3. LOGO 必须是用户提供的授权素材；skill 不仿制任何机构标识。
