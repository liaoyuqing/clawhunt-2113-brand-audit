# 合序会员空间 · 上线后品牌落地审计（S6-BRAND-001 / 订单 2113）

对 40 个上线后界面与物料抽样对象做品牌落地审计：逐条比对《合序会员空间品牌规范 v2.3》，
输出 64 条偏差（含截图标注与实测值）、20 条按章节归类的修订建议，以及可复跑的采集与复核脚本。

> 全部企业、人物、联系方式、数据均为虚构，仅用于审计演示；不含任何真实客户信息、密钥或内网地址。

## 目录结构

~~~
brand-spec/            品牌规范 v2.3（11 章）与 design tokens
corpus/                40 个可运行抽样页面（12 工作台 / 12 小程序 / 6 官网 / 10 物料）
  pages.json           抽样清单：id、名称、画布尺寸、文件
  shared/              共用样式与图形资产（SVG 标志、插图、照片示意图形）
audit/
  wcag.py              WCAG 2.1 对比度计算（含 alpha 合成、大字判定）
  collect.py           Playwright 采集：文本/样式/标志/图标/插图/文案 + axe-core
  findings.json        64 条偏差（结构化，供 build.py 与测试读取）
  suggestions.json     20 条修订建议（按规范章节、优先级、回指偏差）
  build.py             生成 Excel / CSV / 修订建议 MD / 标注截图 / 复核表
deliverables/
  brand-audit-findings.xlsx  4 个工作表：偏差清单（含截图）、对比度实测、抽样覆盖、修订建议索引
  brand-revision-proposal.md 按第 2–10 章归类，含规范缺口清单
  brand-audit-findings.csv   UTF-8 BOM，便于二次筛选
docs/evidence/
  screenshots/full/     40 张整页截图
  annotated/            64 张带 B-001…B-064 红框标注的整页截图
  crops/                64 张标注局部图（Excel 内嵌）
  raw/                  40 份原始采集 JSON（实测值来源）
  contrast-log.md       对比度实测记录（前景/背景/字号/字重/比值/余量）
  reconciliation.md     64 条实测值逐条回读复核
tests/                  14 项交付物自检
~~~

## 复现

环境：Windows 11、Python 3.11.9、Node 26.13.1；Playwright Chromium 156.0.8078.4；
openpyxl 3.1、Pillow 10.x、pytest 8.x；axe-core 4.10.2（本地 audit/vendor-axe.min.js）。

~~~powershell
# 1) 采集（40 页，约 2 分钟）
python audit/collect.py

# 2) 生成交付物（Excel / MD / 标注截图 / 复核表）
python audit/build.py

# 3) 自检
python -m pytest tests -q
~~~

页面以 file:// 直接打开即可，无需起服务；collect.py 内部按 corpus/pages.json
设置 1440×900 / 375×812 视口并加载本地 axe-core。

## 判定口径

- 对比度：WCAG 2.1 相对亮度公式，阈值 4.5:1；大字（≥24px，或 ≥18.66px 且字重 ≥600）3:1。
- 背景取元素到根的实际合成色；以绝对定位兄弟图层作背景的场景由 axe 无法解析，
  自动比值会出现 1.0–1.3 的假失败，已在 docs/evidence/contrast-log.md 说明并剔除。
- 偏差分「执行偏差」（实现未按规范）与「规范缺失」（规范本身未覆盖，需先补规范）。
- 严重级别：高＝影响可读性/合规或明显破形；中＝可感知的不一致；低＝细节瑕疵。

## 主要结论

- 64 条偏差：高 18 / 中 31 / 低 15；覆盖全部 40 个抽样对象。
- 最集中的问题：#8A93A3 小字（3.10:1）全站 167 处；金色 #C8A15A 配白字 2.41:1（标签/CTA/海报共 6 处）；
  输入提示 #DDE3EC 仅 1.29:1；标志拉伸 3 处（最大偏差 28.2%）；emoji 作图标 5 枚。
- 10 条偏差判定为规范缺失：深色模式、数据可视化配色、输入提示、tabbar 图标态、
  物料字号层级、多图组合、小程序主图裁切等，已在修订建议第三节单列。

## 许可

仅用于本次审计交付；图形资产为自绘 SVG，示例企业名称为虚构。
