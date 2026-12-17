# 会员经理入职培训课件（PPTX / PDF + 线框源文件）

面向会员经理的入职培训课件：34 页，10 个章节，合计 120 分钟（含第 34 页答疑 5 分钟，封面与目录均明示），每页带讲师备注，目录页码由构建脚本按真实页序生成。
所有企业名、人名、案例数据均为虚构，仓库内不含任何真实客户信息。

## 第 1 轮返修（针对买方两项意见）

1. **逐页时长改为合计 120 分钟。** `scripts/deck_content.py` 的每个 `SLIDES` 条目新增整数键 `minutes`（34 页依次为 2, 3, 1, 4, 5, 3, 5, 3, 4, 3, 3, 4, 3, 3, 4, 3, 4, 3, 3, 4, 4, 4, 5, 4, 3, 3, 5, 4, 3, 5, 2, 2, 2, 7），由 `total_minutes()` 求和为 120；讲师备注由 `notes_with_duration()` 统一写成「讲授时长：N 分钟｜…」并同步精简到与该页分钟数相称（删去已放不下的现场演练要求，保留原要点）。封面新增「授课 120 分钟 · 全课 34 页（含第 34 页答疑 5 分钟）」行，目录副标题写明「全课 34 页、合计 120 分钟（含第 34 页答疑 5 分钟）」。目录尾部「练习与速查（第 30–34 页）」不再手写，由 `practice_pages()` 算出。第 30 页标题原先自带的「（15 分钟）」同步改为「（5 分钟）」，与备注里的 5 分钟一致。
2. **第 7 章新增 1 页挽回（第 23 页）。** 标题「挽回：会员降级、暂停或不续约时怎么做」，一张 3 行表分别对应降级 / 暂停 / 到期未续约（D0），写明触发条件、会员经理动作、产出物与分支（含 L3 参与、商务出单、退出流程）以及「3 日内首联 / 7 日内方案 / 14 日内结案」三个时限；第 22 页价值复盘备注已指向第 23 页。新增页之后原 33 页顺延：第 1–22 页页码不变，第 8 章起页 23→24、第 9 章 25→26、第 10 章 27→28，总页数 34；目录页码、页脚「N / 34」与备注中的交叉页引用（如第 31 页考核、第 27 页 L1/L2 对照表）已同步，`check_deck.py` 读回 PPTX 逐项校验。

## 交付物

| 文件 | 说明 |
| --- | --- |
| `deck/member-manager-training-deck.pptx` | 主讲课件源文件，34 页，每页含讲师备注（以「讲授时长：N 分钟｜」开头） |
| `deck/member-manager-training-deck.pdf` | 同版 PDF，页数与 PPTX 一致 |
| `assets/wireframe-member-profile.svg` | 会员档案页线框**源文件**（可编辑，命名分组 + 内联样式） |
| `assets/wireframe-member-profile.png` | 线框预览图，3200×2000 |
| `scripts/` | 内容源、构建脚本、三个自测脚本 |
| `tests/` | pytest 用例，含扫描器的反向用例 |
| `evidence/` | 真实命令输出（已脱敏） |

## 环境与依赖（哪些脚本要什么）

Python 3.11+。两套依赖分开声明，版本号是交付时实测并验证过的版本：

- `requirements.txt`（**基础依赖**）：`python-pptx==1.0.2`、`PyMuPDF==1.26.5`、`Pillow==13.0.0`、`reportlab==4.3.0`
  （reportlab 是纯 Python，用于无 LibreOffice 时的 PDF 回退，不联网、不启动外部进程）
- `requirements-optional.txt`（**可选**）：`playwright==1.64.1`，另需 `python -m playwright install chromium`

| 脚本 / 测试 | 基础依赖 | 可选依赖（浏览器） | 说明 |
| --- | --- | --- | --- |
| `scripts/build_deck.py` | 需要 | 不需要 | 生成 PPTX 并调用 LibreOffice 导出 PDF |
| `scripts/check_deck.py` | 需要 | 不需要 | 读回 PPTX/PDF 做结构校验，末行后打印 `RENDERER_CONTRACT` |
| `scripts/check_content_safety.py` | 需要 | 不需要 | 扫描 PPTX/PDF/SVG 与全部文本 |
| `scripts/check_fiction.py` | 需要 | 不需要 | 虚构名册白名单校验 |
| `scripts/export_pdf_fallback.py` | 需要 | 不需要 | 不装 LibreOffice 时用 reportlab 重绘 PPTX 为同页数、同文案的 PDF（版式近似） |
| `scripts/fetch_and_verify.py` | 只用标准库 | 不需要 | 下载归档并与清单逐文件比对 |
| `scripts/collect_evidence.py` | 需要 | 需要（重新出图那一步） | 串行跑上面全部脚本并写 `evidence/` |
| `scripts/render_wireframe.py` | 需要 | **需要** | 交付 PNG 只由 Chromium 路径产出 |
| `python -m pytest` | 需要 | 不需要 | 用例不启动浏览器 |

导出 PDF 另需本机安装 LibreOffice：`soffice` 在 PATH 中，或设置环境变量 `SOFFICE` 指向可执行文件。

**没有 LibreOffice 时**，用纯 Python 回退生成同页数、同文案的 PDF：

```bash
python scripts/export_pdf_fallback.py            # 默认写 preview/fallback.pdf（已被 .gitignore 忽略）
python scripts/export_pdf_fallback.py --out /tmp/deck.pdf
```

它只用 `python-pptx` 读 PPTX 形状、用 `reportlab` 重绘，不调用 `soffice`、LibreOffice、Chromium
或任何外部进程；中文字体用 reportlab 内置 CID 字体 `STSong-Light`（CMap 随 reportlab 安装，不依赖本机字体文件，
不硬编码安装路径）。末行是可断言的
`RESULT: PASS pages=34 pdf_pages=34`，并逐段核对文本可提取（`CHECK copy_paragraphs=731/731`）。

版式是**近似**的（CID 字体与课件使用的字体度量不同，换行位置可能不同），不保证与 soffice 版逐字节一致：
字体里没有 `⌘`（U+2318）字形，回退稿把 `⌘K` 写成 `Cmd+K`；省略号用 reportlab 自带的 Vera 字体绘制。
其余文字与 PPTX 完全一致。

**soffice 只影响版式保真，不影响交付件校验与内容复现**：交付 PDF 仍是 soffice 导出，
其 sha256 由 `scripts/verify_manifest.json` 固定，`scripts/fetch_and_verify.py` 从公开归档逐字节校验；
内容本身可从 PPTX 用上面的回退在任何离线环境原样重绘。

### 线框渲染口径

- 交付图 `assets/wireframe-member-profile.png` 是 **3200×2000**，**只由 Chromium 路径产出**：headless Chromium 打开本地 SVG，
  `viewBox="0 0 1600 1000"`，`device_scale_factor = 2.0`（即 2× 光栅化），日志行 `RENDERER chromium scale=2.0`。
- `python scripts/render_wireframe.py --smoke` 走 PyMuPDF 回退，只用于**无浏览器环境的冒烟**：它把位图写到 `preview/`（已被 .gitignore 忽略），
  打印 `RENDERER pymupdf-fallback size=<w>x<h>`，并且**拒绝**写入 `assets/wireframe-member-profile.png`（`RendererContractError`）。
  PyMuPDF 会忽略 SVG 里的 `<style>`，同一 viewBox 下画面与交付图不同（独立颜色数约少一个数量级），因此它不能作为交付图来源；
  交付图还会被要求 `distinct colours >= 2000` 这一守卫校验。
- 机器可读契约行（`check_deck.py` 末尾）：`RENDERER_CONTRACT png=3200x2000 svg=1600x1000 renderer=chromium`；
  契约由 `tests/test_renderer_contract.py` 固定。

## 重新构建

```bash
python scripts/build_deck.py        # 生成 PPTX，调用 LibreOffice 导出 PDF，写 deck/build_meta.json
python scripts/export_pdf_fallback.py  # 无 LibreOffice 时的 PDF 回退（同页数、同文案，版式近似）
python scripts/render_wireframe.py  # 由 SVG 重新生成 PNG 预览
```

## 不装 git、不要 token 的复现方式

复核方不需要 clone、不需要 GitHub 账号、不需要任何凭据：直接取公开归档，解包后先做逐文件
sha256 校验，再跑测试。

```bash
# 1. 下载归档（refs/heads/main 可换成任意 commit sha，做固定版本复核）
curl -L -o deck.tar.gz https://codeload.github.com/liaoyuqing/clawhunt-3145-member-manager-training-deck/tar.gz/refs/heads/main
# 2. 解包
tar -xzf deck.tar.gz && cd clawhunt-3145-member-manager-training-deck-main
# 3. 校验归档并跑测试（纯标准库，无 git、无 token）
python scripts/fetch_and_verify.py && pip install -r requirements.txt && python -m pytest -o addopts= -q
```

`scripts/fetch_and_verify.py` 只用 `urllib` 与 `tarfile`：未指定 `--commit` 时从公开提交
feed 解析 main 的最新 sha，下载 codeload 归档，再与 `scripts/verify_manifest.json` 里的
文件数、字节数与逐文件 sha256 比对，末行给出
`RESULT: PASS commit=<sha8> files=<n> bytes=<n> sha_mismatch=0 extra=1`，其中
`extra` 是清单自身，`files + extra` 恰等于仓库文件总数（当前 38 + 1 = 39）。

清单覆盖仓库里**除自己以外的每一个文件**（含 `evidence/` 下全部日志）。两条不可回避的固定点，
清单与 README 都写明：

1. 清单不能包含自己的 sha256（自引用），所以 `files_count + 1 == repo_files_count`，
   `make_manifest` 在写入前断言这条不变量，`tests/test_verify_manifest.py` 在仓库内复验；
2. 清单不能写入"包含它自己的那次提交"的 sha，所以提交号由运行时解析并打印在结果行里。

## 自测

```bash
python scripts/check_deck.py            # 页数、章节、目录页码、备注、逐页时长合计、挽回页、好例坏例、L1/L2 对照表
python scripts/check_content_safety.py  # 密钥、令牌、IP、本机盘符、身份名、真实企业名
python scripts/check_fiction.py         # 课件中的企业与人物名是否都在虚构名单内
python scripts/export_pdf_fallback.py   # 无 soffice 的 PDF 回退（同页数、同文案，版式近似）
python -m pytest -q                     # 结构、渲染、扫描器正向与反向用例
```

三个脚本的最后一行是机器可读结论：

```text
RESULT: PASS pages=34 chapters=10 toc_ok=1 notes_nonempty=34/34 examples=4 l1l2_table=1 total_minutes=120 winback=1
  RENDERER_CONTRACT png=3200x2000 svg=1600x1000 renderer=chromium
RESULT: PASS files=NN hits=0 word_skip=1 credential_scan=all
RESULT: PASS names=14 outside_whitelist=0
```

## 内容结构

10 章：会籍与权益 / 会员档案维护 / 能力卡与需求卡的写法 / 入会后 30 天引导 / 需求挖掘提问法 /
匹配复核 / 续约与挽回 / 背书规则与边界 / 认证 L1–L4 与权限 / 副驾与员工 AI 助手用法。

关键页：第 9 页档案页线框图，第 11/12 页能力卡好例与坏例，第 13/14 页需求卡好例与坏例，第 21 页续约时间轴、第 22 页价值复盘、第 23 页挽回（本轮新增）；
第 25 页三个边界判断，第 27 页 L1 与 L2 权限差异对照表，第 30 页三个情景判断，第 34 页下一步。

## 设计约定

- `scripts/deck_content.py` 是唯一内容源：章节、虚构名单、每页文案、每页 `minutes` 与讲师备注都在这里。
  讲师备注的「讲授时长：N 分钟｜」前缀、封面/目录的总时长都由 `minutes` 派生；`check_deck.py` 会核对逐页时长之和、封面与目录的总时长、以及标题里自带的「（N 分钟）」是否与备注一致。
- 目录页码不是手写常量，构建时由 `deck_content.agenda_lines()` 按 `SLIDES` 实际顺序算出，
  调整页序后重新构建即可保持目录与正文一致。
- 虚构名单（`ROSTER`）同时是 `check_fiction.py` 的白名单：名单外的企业名、人名会被判为不合格。
- `scripts/_blocklist.py` 保存扫描器使用的违禁词与正则；它是仓库里唯一含违禁原字符串的文件，
  所以 `check_content_safety.py` 对它做**分层跳过**：只跳过词表匹配（否则会命中自己的表），
  凭证形态（平台 key、GitHub token、`sk-` 前缀、凭证头、私钥头）对它**照常扫描**，
  真实企业/人名也在它的词表之外照常扫描。末行的 `word_skip=1 credential_scan=all` 就是这个口径；
  反向用例 `tests/test_negative_controls.py::test_blocklist_word_skip_is_not_credential_skip`
  把伪造 token 写进它的副本，扫描器必须报 FAIL。
- `preview/` 只放本地渲染产物（无 soffice 的 PDF 回退、PyMuPDF 冒烟位图），已被 `.gitignore` 忽略、
  不入库；`check_content_safety.py` 与清单都不扫描它，所以干净克隆里跑出来的末行与证据日志一致
  （39 个文件，与公开归档的文件数相同）。
- 线框先手写 SVG（可编辑、命名分组），再用无头 Chromium 渲染成 PNG，避免位图截图不可编辑的问题；
  渲染口径（尺寸、scale、回退边界）见上文「线框渲染口径」，并由 `tests/test_renderer_contract.py` 固定。
- `scripts/collect_evidence.py` 串行执行 build → wireframe → wireframe-smoke → 三项检查 →
  清单日志（`fetch_and_verify.py --write-manifest --log-only`，只打印可复现的计数行）→ 写清单 → pytest →
  收尾清单刷新，每一步前后清掉 `__pycache__`。清单在"打印自己字节数的那份日志"之后写，pytest 读到的清单
  才与磁盘逐字节一致；日志里的耗时与绝对路径都被归一化，pytest 又用 `-p no:randomly` 固定顺序
  （用例本身与顺序无关），所以日志字节可复现，清单哈希与提交内容一致。
- `tests/test_pdf_fallback.py` 在清空 `SOFFICE`、把 `PATH` 指向空目录的环境里跑回退：断言 34 页、
  每页标题都能从 PDF 文本取回、回退稿不覆盖交付 PDF，并断言 `build_deck` 仍以 soffice 为默认导出路径。
