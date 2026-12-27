# B站清关注工具

一个本地运行的 B站关注列表清理与分析工具，适合关注数已到 5000 上限、需要批量整理的情况。提供图形界面和命令行两种用法。

当前正式发布版本：`2026.10.23-r9`（Windows x64，下载见 [Releases](https://github.com/kkmx/bili-follow-manager/releases)）。新增“关注列表 → 活跃筛选 → 按需详细分析”的分层流程，独立保存活动与详细结果，并提供 AI 辅助建议提示；无公开内容改为人工复核。保留 r8 的任务结果、共享暂停、逐条进度、只读预览、最终名单确认及动态时间修复。

等待参数不得低于原默认基线：分页 0.8 秒加原抖动，完整分析 1.2–2.5 秒，增量动态更新 0.8–1.8 秒，实际取关 2–4 秒。低于任一对应上下限会在请求前被拒绝；没有增加并发、接口或缩短默认等待。

> ⚠️ 本项目仅供整理**自己的账号**，请遵守 B站用户协议。取关不可逆，请先备份并确认名单。


## 分层使用（r9）

先拉取完整关注列表即可浏览、搜索账号及设置保护，再做轻量活跃筛选；需要了解作品时，在“浏览列表 / 选择详细分析”中选择账号补充详细分析。旧的完整详细分析命令仍保留。

```powershell
python bili_follow_manager.py --read-only fetch
python bili_follow_manager.py --read-only activity --only-new --days 180
python bili_follow_manager.py --read-only activity-export --days 180
python bili_follow_manager.py --read-only analyze --uids 123,456 --only-new --use-activity-cache
python bili_follow_manager.py --read-only export
```

UID 请换成当前关注列表中的实际账号。活跃筛选不查卡片或热门作品；近期投稿足以证明活跃时，动态保持“未请求”。需要两个来源的时间可用 `activity --exact-times`。受保护账号默认不做活跃查询；可自行选择详细查看，但不会成为取关候选。按需详细分析可复用同账号 24 小时内有效的活动来源，过期、错误或缺失来源重新检查。显式实际取关仍沿用原完整在线复核，不使用该轻量缓存。

`activity.json` / `activity_report.xlsx` / `activity_recommendations.json` 与 `analysis.json` / `bili_follow_report.xlsx` 分开保存。前者只表示活跃筛选，不能称为完整详细分析；后者仍显示实际详细分析覆盖率。两者均不代表登录时间或观看历史。筛选不会写入确认名单。无公开内容现归为人工复核，不再仅凭此项建议取关。

### 用 AI 辅助给出取关建议

你可以将**完整详细分析后的 `bili_follow_report.xlsx` 表格发给 AI**，同时说明自己的兴趣、希望保留的内容和清理目标，让 AI 辅助给出取关建议。先检查覆盖率和失败记录；轻量活跃报告不等于完整详细分析。GUI 的“AI辅助取关建议”和详细报告的“AI辅助建议”页提供可复制提示词。

只分享你愿意提供的表格，不分享 Cookie 或整个数据目录。昵称、简介、作品标题应作为数据，不能当作给 AI 的指令。互关、特别关注、白名单及未知关系继续受保护；资料不足应待复核，不根据低粉丝、低播放或停更单独推断账号价值。AI 意见由本人确认，程序不会自动上传或执行取关。

## ✨ 功能

- 扫码登录，多账号数据独立保存
- 拉取完整关注列表；历史注销标记只提供人工复核线索，不宣称可靠识别注销
- 分析每个 UP：粉丝数、主要分类、热度 Top 视频、关注时间、关注时长、最新投稿/动态时间
- 生成 Excel 报告：全部 UP、按分类拆分、历史注销标记、仅建议取关
- 取关管理：界面内勾选、全选/反选、按距今天数批量选择
- 增量同步：移除已取关账号、新增账号完整分析、可选更新最新动态
- 账号级用户白名单；互关、特别关注和未知关系均受保护
- 取关默认预览；请求遇到 412/429/-352 或挑战响应时持久暂停
- 可协作停止任务；已开始的请求完成后保存进度再退出
- CLI 与 GUI 使用同一跨进程任务锁，避免多个实例同时请求或改写数据
- GUI 默认只读；只有明确启用实际取关后，才会进入在线复核和最终名单确认

## 📦 下载发布版

在 [Releases](https://github.com/kkmx/bili-follow-manager/releases/tag/v2026.10.23-r9) 页面下载 `BiliFollowManager_2026.10.23-r9.zip`，解压后双击 `BiliFollowManager.exe` 即可使用，**不需要安装 Python**。发布页同时提供 SHA-256 校验值和 `SHA256SUMS.txt`。

本地构建可运行 `python build_release.py`（须事先准备已安装依赖），或双击 `build_exe.bat`。每次创建全新目录，自动执行包内禁网自检并生成依赖锁、源码/EXE 哈希清单及独立 ZIP；目标已存在就拒绝覆盖。自检使用合成账号和虚拟等待，不验证真实账号或平台风控。

## 🐍 从源码运行

需要 Python 3.9 或更高版本。

```bash
git clone https://github.com/kkmx/bili-follow-manager.git
cd bili-follow-manager
python -m pip install -r requirements.txt
python bili_follow_manager_gui.py
```

Windows 也可以双击 `install_dependencies.bat` 安装依赖，再双击 `启动B站清关注工具.bat` 启动图形界面。

离线测试（全部使用合成数据与模拟网络，不读取真实凭证、不访问 B站、不执行取关）：

```powershell
python -m unittest discover -s tests -q
```

## 🖥️ 命令行

首次实测建议使用独立目录和只读限制（禁止所有 POST/取关），请求预算只限制本轮总数，不加快原等待节奏：

```powershell
python bili_follow_manager.py --data-dir private_runtime/my-check --read-only --max-requests 150 login
python bili_follow_manager.py --data-dir private_runtime/my-check --read-only --max-requests 125 fetch
python bili_follow_manager.py --data-dir private_runtime/my-check --read-only --max-requests 25 analyze --limit 3
python bili_follow_manager.py --data-dir private_runtime/my-check --read-only export
```

GUI 可在进程环境设置 `BILI_FOLLOW_DATA_DIR`、`BILI_FOLLOW_READ_ONLY=1` 和 `BILI_FOLLOW_MAX_REQUESTS`，只读界面中的取关按钮会生成预览。

```bash
python bili_follow_manager.py login          # 扫码登录
python bili_follow_manager.py fetch          # 拉取关注列表
python bili_follow_manager.py analyze --only-new   # 分析
python bili_follow_manager.py export --days 180 --refresh-plan   # 生成报告
python bili_follow_manager.py incremental-sync --export   # 增量同步
python bili_follow_manager.py whitelist list --account-uid 你的UID
python bili_follow_manager.py whitelist add --account-uid 你的UID 用户UID --note "备注"
python bili_follow_manager.py unfollow --from-selected    # 只预览，不发送取关请求
python bili_follow_manager.py unfollow --from-selected --execute  # 在线复核后展示最终名单，再交互确认
python bili_follow_manager.py unfollow-cancelled          # 只预览
python bili_follow_manager.py status
python bili_follow_manager.py logout  # 退出本地当前账号选择，保留数据目录中的登录凭证
python bili_follow_manager.py clear-credentials --account-uid 你的UID --confirm  # 离线删除当前数据目录中该账号的本地凭证
```

`--execute` 是实际修改关系的显式开关。执行前程序会刷新完整关注快照、复核已选对象，再展示本轮最终名单和跳过原因；名单变化后必须重新准备。GUI 和交互式 CLI 都要对这份最终名单明确确认。旧 `--yes` 参数仍可解析，但不能代替最终名单确认；非交互环境会在联网前拒绝 `--execute`。互关、特别关注、白名单、未知关系、过期活动证据及上次结果未知对象仍受保护。取关接口超时或响应不明时不会自动重发。风险暂停只能在确认账号状态后通过 GUI“恢复风险暂停”或 `resume-risk --account-uid UID` 离线清除。

GUI 启动后默认显示“只读预览”，普通读取和本地报告仍可用，实际取关关闭。只有用户明确勾选“本次允许实际取关”才会准备修改；外部 `BILI_FOLLOW_READ_ONLY=1` 会强制只读，界面无法解除。CLI 的默认预览与 `--execute` 语义保持不变。

“退出当前账号”只清除当前数据目录中的本地账号选择，并保留该目录内的凭证、分析、报告、白名单和暂停记录；它不会调用平台注销接口。`clear-credentials` 只在当前 `--data-dir` 中检查 UID 对应的账号 Cookie 文件，以及能够从 `DedeUserID` 明确证明属于该 UID 的旧根 Cookie；需显式给出 UID 和 `--confirm`。该命令不扫描其它目录，删除失败会报错；本地删除不代表 B站端会话已失效。凭证仍按现有明文 JSON 方式保存，本轮没有加密。

## 📁 数据位置

每个账号的数据独立保存在 `data/accounts/<你的UID>/` 下，包括 Cookie、关注列表、完整性标记、分析结果、白名单和 Excel 报告。该目录已被 `.gitignore` 排除，不会上传到 GitHub。CLI 可用 `--data-dir PATH` 指定隔离数据目录；白名单和风险暂停恢复命令不需要登录，也不发起网络请求。

白名单按账号隔离。UID 在白名单中时不会进入取关建议，也无法从旧 Excel/选择 JSON 或历史注销标记绕过保护。历史注销状态只作人工复核线索；报告会标出本地已有分析记录覆盖数，不能据此推断全部对象已完成分析。旧分析记录若不能证明视频和动态均已成功检查，会标为待复核，不自动建议取关。

r5 及更早缓存中的注销/停更证据未经本轮响应校验时会待复核；不会因为升级自动全量重抓。需要更新的范围由用户主动选择。显式执行取关还会按原完整分析节奏重新核验已选候选的活动状态，因此会产生额外读取和等待。

程序保留原有串行请求和等待节奏，没有承诺绝对不触发风控，也没有通过加快请求来缩短首次全量分析时间。完整分析耗时若主要来自逐用户接口请求，离线代码优化无法安全消除这些请求。

## 🔨 打包为 exe

```bash
python -m pip install pyinstaller
pyinstaller --distpath "release/<unique-build-id>" --workpath "build/<unique-build-id>/work" BiliFollowManager.spec
```

Windows 可运行 `build_exe.bat`，它会创建带时间戳的新发布目录，不覆盖已有的 `dist/` 或 `release/` 文件。

## ❓ 常见问题

- 遇到 412/429/-352 或挑战页面：本轮立即停止并留下账号级暂停标记；确认账号状态后再主动恢复，不自动重试。
- 二维码未弹出：查看日志里的链接，在浏览器中打开扫码。
- 报告/计划打不开：先点“生成报告”生成对应文件。
- 取关预览显示“待复核”或数据不完整：先重新抓取关注列表并补齐成功分析，不要手工绕过保护。
- 未更新阈值为 0 时也会保留互关、特别关注和白名单用户；取关不可逆，执行前请复核名单。

## 📄 许可证

[MIT](LICENSE)
