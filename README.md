# 布号耗时查询

输入布号（模糊、不分大小写），显示各色号的 D060/D070 耗时（样本 10 缸及以上取 P80，其余取中位数）、总耗时、预计轮数。纯静态页面，无需服务器。

## 文件说明
| 文件 | 作用 | 更新数据时是否要动 |
|---|---|---|
| `index.html` | 查询页面 | 否 |
| `data.js` | 数据（由脚本生成） | **是，只换这一个** |
| `update_data.py` | 把分析结果 Excel 转成 data.js（只在你电脑上运行，不用上传） | 否 |

## 一、首次部署（约 5 分钟）
1. 登录 GitHub，右上角 **+ → New repository**，名称如 `fabric-lookup`。
2. 进入仓库，**Add file → Upload files**，上传 `index.html`、`data.js`、`cf.js`、`icon.png`（`README.md` 可选），点 **Commit changes**。
3. 仓库 **Settings → Pages → Build and deployment**：Source 选 **Deploy from a branch**，Branch 选 `main` / `(root)`，点 **Save**。
4. 等 1～2 分钟，页面顶部会出现访问地址：`https://<你的用户名>.github.io/fabric-lookup/`。
5. 手机上用 Safari 打开该地址，点 **分享 → 添加到主屏幕**，就像一个 App。

## 二、日常更新数据（每次约 1 分钟）
1. 用"工序耗时中位数分析"程序生成新的分析结果 xlsx。
2. 在电脑上运行 `update_data.py`，选择该 xlsx，会在脚本旁生成新的 `data.js`。
   （需要 `pip install pandas openpyxl`，与你现有的分析程序环境相同）
3. 打开 GitHub 仓库首页，**Add file → Upload files**，拖入新的 `data.js`（同名会覆盖）→ **Commit changes**。
4. 1～2 分钟后刷新页面即可；页面底部会显示"数据更新于 xxxx-xx-xx"。
   若没变化，手机/电脑强制刷新一次（GitHub Pages 有几分钟缓存）。

## 三、数据保密
- GitHub Pages 的网址**任何人知道就能打开**，`data.js` 也能被直接下载。页面已加 `noindex`（不让搜索引擎收录），但这不等于加密。
- 如果这些耗时数据属于公司内部信息，建议：使用**私有仓库**（Pages 访问控制需要 GitHub Team/Enterprise 计划），或改部署到公司内网/企业网盘的静态托管。
- 只上传 `data.js`，**不要上传**含工单号的明细 xlsx。

## 四、使用说明
- 搜索：输入布号任意一段即可，如 `od0318`、`6A15`；匹配部分会高亮。
- 每日产出：在“排产参数”里填写排产管数和负载(KG/管)，每个色号会多出“每日产出(KG)”，公式 = 排产管数 × 负载 × 预计轮数。两项都填才显示；填写内容会记在本机浏览器里，也会写进链接，分享链接时对方能看到同样的结果。
- 排序：结果上方可按 色号 / 总耗时 / 预计轮数 切换。
- 分享：搜索后地址栏会带 `#q=布号`，把链接发给同事即可直达该搜索结果。
- 电脑显示为表格，手机自动切换为卡片；跟随系统浅色/深色模式。
