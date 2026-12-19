# expense-tracker · 记账

按「记账.xlsx」逻辑做的网页记账 App（纯静态页面，可直接放在 GitHub Pages）。
**实绩**与**预测**按月份区分，预测月可一直延伸到未来（Excel 里到 2036 年 3 月）。

## 功能

- **概览**：最新实绩月的 SUM / 今月残り / Mizuho貯金 / NISA運用資産，与目标的进度；
  资产推移图（实线 = 实绩，虚线 + 紫色区域 = 预测）；每月手取り vs 支出；年度（4月〜3月）汇总。
- **记一笔**（侧栏按钮 / 手机底部 ＋ / 快捷键 <kbd>N</kbd>）：选月份、支付方式、分类，输入金额即可记录；金额累加到「支付方式 → 分类」，并预览对支出的影响。
- **月度表**：与 Excel 相同的行结构，按年度显示，像 Excel 一样操作：
  - 单击选中，<kbd>↑↓←→</kbd> 移动，<kbd>Shift</kbd>+方向 多选（显示合计），直接输入数字即可修改（可输入 `12000+3480` 这样的算式）
  - <kbd>Enter</kbd>/<kbd>F2</kbd> 编辑，<kbd>Del</kbd> 清除，<kbd>Ctrl+C</kbd>/<kbd>Ctrl+V</kbd> 与 Excel 互相复制粘贴（单个值粘贴到多选区会填满），<kbd>Ctrl+Z</kbd>/<kbd>Ctrl+Y</kbd> 撤销/重做
  - 双击或 <kbd>Alt+Enter</kbd> 打开详情：备注、上月数值、向后填充
  - 点击月份表头切换「实绩 / 预测」
  - 「向后填充到预测月」：把一个值写入之后所有预测月（相当于 Excel 向右拖拽）
  - 余额行（今月残り、Mizuho貯金、NISA元金/運用資産、胡）可填写**实际余额**，之后的月份从该值继续计算
  - 「NISA支出調整金入金」「NISA月利益」留空时自动计算（−(JCB+胡)、運用資産×月利）
  - **手机上**显示为按月卡片：左右切换月份，点项目在底部弹出编辑
  - 各区块与分组（▾）可折叠，可「隐藏空行」；折叠状态按设备保存
  - 直接在表中管理：行名旁的 ✎ 可改名、移动、删除分类 / 支付方式 / 支出项目；「＋ 添加分类明细」「＋ 新建大分類」「＋ 新建支付方式」；支付方式下的每一行都标出所属大分類
- **预实对比**：预测月转为实绩时，当时的预测值自动保存为「计划」，与实际录入值逐项对比。
- **数据**：保存在本浏览器（localStorage），可导出/导入 JSON、导出 CSV。
- **GitHub 同步（多设备）**：把账本保存为**私有**仓库中的 `data.json`。打开或切回页面时自动拉取，修改后约 1.5 秒自动上传。
  两台设备同时修改时会询问保留哪一份（整份覆盖，不逐项合并）。公开仓库会被拒绝。

## 设置同步

1. 把数据仓库（如 `expense-tracker-data`）设为 **Private**：仓库 Settings → General → Danger Zone → Change visibility。
2. 生成令牌：GitHub → Settings → Developer settings → Personal access tokens → **Fine-grained tokens** → Generate new token
   - Repository access: *Only select repositories* → 选数据仓库
   - Permissions → Repository permissions → **Contents: Read and write**
3. 在每台设备打开网页 →「数据与设置 → GitHub 同步」，填入令牌，点「连接并同步」。
   第一台设备会把本机账本上传；之后的设备会载入云端账本。

令牌只保存在该浏览器的 localStorage 中，只发送给 api.github.com。请勿在公用电脑上连接。

## 计算逻辑

支出分成两个维度：

- **支払方法**（イオンVISA、セブンVISA、Master_あお、Paypay、現金、JCB_MIZUHO、胡、口座引落…）——钱从哪里付
- **支出分類**（大分類 › 小分類，如 生活費 › 美容費）——钱花在什么上，可在「数据与设置」里自由增删改名

每个支払方法的金额可分配到分类：
- 「合计输入」型（卡等）：填写請求額，分配后剩下的金额自动归入该方式的默认分类（默认 生活費（未分類））
- 「明细合计」型（口座引落）：合计 = 各分类金额之和

分类合计 = 所有支払方法分配到该分类的金额之和，自动反映到支出与预实对比。

| 项目 | 公式 |
|---|---|
| IBS 手取り | 基本給(年齢+学歴+職務+職能) + 超勤 + 支出調整 + 賞金 + 業績給 − 所得税 − 社保 − 職員会費 + 通勤 |
| 支出合計 | 各支払方法の合計（＝各分類の合計） |
| 今月残り | 先月残り + 手取り − 支出合計 − Mizuho貯金 − NISA積立 − NISA成長 |
| Mizuho貯金 | 前月 + 振替 + Mizuho入金 |
| NISA元金 | 前月 + 積立 + 成長 + 調整金（空欄なら −(JCB+胡)） |
| NISA運用資産 | 前月運用資産 + 前月利益 + 当月拠出 |
| SUM | 今月残り + Mizuho貯金 + NISA元金 |

旧格式（v1，按 Excel 行）的数据导入或同步时会自动转换，所有合计保持不变。

## 从 记账.xlsx 导入（数据不会上传）

```
pip install openpyxl
python tools/extract_excel.py 记账.xlsx
node tools/build_data.js            # 可加实绩截止月，如 2026-12
```

生成 `data/my-data.json` 后，在网页「数据与设置 → 导入 JSON」选择该文件。
`build_data.js` 会用同一个计算引擎校验：实绩月份的余额与 Excel 完全一致。
`*.xlsx`、`data/` 已在 `.gitignore` 中排除——本仓库是公开的，个人数据不要提交。

## 本地运行

```
python -m http.server 8765
```
然后打开 http://localhost:8765
