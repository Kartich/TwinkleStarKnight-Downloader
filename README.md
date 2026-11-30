# Twinkle StarKnights Asset Downloader v1.8

面向 Windows 的独立 GUI 工具：解析游戏 Catalog、生成资源表、批量下载 Bundle，并把 Unity 资源导出成可用的 Spine / 立绘 / 语音 / 剧本文件。全部操作在本机完成，下载与导出产物不上传、不联网保存。

## 启动

1. 装 Python 3.10 或更新版本（官方 Windows 安装包自带 Tkinter）。
2. 双击 `启动GUI.bat`，或在该目录执行 `pythonw ui\launch_gui.pyw`。

批处理用 `start "" pythonw.exe` 脱离启动并立刻退出，所以 GUI 旁边不会挂着黑色 cmd 窗口。GUI 初始化异常会弹出提示，详细 traceback 写入 `logs/gui_error.log`。

读资源表、下载 Bundle 只用 Python 标准库；**导出**需要额外两个包，点「设置 → 安装 / 检查导出依赖」一次装好（UnityPy、Pillow）。Spine 全局动作另需 `tools/SpineSkeletonDataConverter.exe`，在「Spine 全局动作」页选中即可。

## 首次使用

1. 打开「资源库」页，点「在线更新 Catalog」，等待主 Catalog 与声音 Catalog 下载并合并成资源表。
2. 用搜索框 / 分类 / 版本筛选要的资源，勾选行（支持 Ctrl、Shift 多选、全选筛选结果、反选）。
3. 点「下载选中资源」，需要同时导出就点「下载并导出」；只想导出已经下载到本地的 Bundle，点「仅导出本地资源」。
4. 进度与日志分别看「下载 / 导出任务」和「日志」页。

`data/bundle_id_mapping.csv/.xlsx` 是资源表，`data/catalog*.bundle` 是 Catalog 原件，两者都能由「在线更新 Catalog」重新生成，可以随时删掉。

## 项目文件

```
启动GUI.bat                 一键启动（start 脱离，不留 cmd 窗口）
config.json                 设置与界面状态记忆
README.md  requirements.txt
ui/                         GUI 层
  app.py                      资源库、下载/导出任务、Spine 全局动作、日志
  launch_gui.pyw              无控制台启动包装器，异常写 logs/gui_error.log
core/                       引擎层
  smart_bundle_downloader_export_v7.py  下载、Catalog、Unity 导出核心
  spine_global_actions.py               SD/CH Spine 过滤与 Converter 调用
data/                       Catalog 与资源表（可重新生成，不随仓库分发）
  catalog.bundle  catalog_sound.bundle
  bundle_id_mapping.csv/.xlsx           全量资源表
  bundle_id_mapping_new.csv/.xlsx        本次更新新增的资源（每次覆盖写）
  voice_script_map.csv
downloaded_bundles/         下载产物
exported_assets/            导出产物
logs/  script_cache/        运行日志与剧本缓存
tools/                      维护脚本与 SpineSkeletonDataConverter.exe
```

`downloaded_bundles/`、`exported_assets/`、`logs/`、`script_cache/`、`data/` 下的 Catalog 与资源表都由本机生成，已在 `.gitignore` 中排除，不进入版本库。

## 资源表

- 支持 CSV、XLSX、JSON、TXT 分隔文本；可分析本地 Catalog 文件，也可在线更新。
- 启动时自动读回上次用的资源表，不需要每次手动导入；只有本地 Catalog 比表新、或表是旧版（缺少 `catalog` 列）时才自动重建。
- 关键字 / 分类 / 版本三重筛选，标题栏点击切换升序降序，无版本的记录可单独筛出。
- 默认记住资源表来源、搜索词、筛选、排序列与方向、勾选状态和窗口大小；勾选按 Bundle 名记忆。

### 本次更新新增了哪些资源

每次「在线更新 Catalog」都会把这轮出现的新 Bundle 单独写成一张表：

- `data/bundle_id_mapping_new.csv`
- `data/bundle_id_mapping_new.xlsx`（工作表名「新增资源」）

判定键是 Bundle 名（每行一个 Bundle，唯一），每次全量覆盖，不留历史备份。更新完在「资源库」页点「查看本次新增」即可只显示这批新记录，按钮变成「返回全部资源」再点一次就回到全量表；日志里同时会写「本次新增 N 个 Bundle / N 个资源 ID / N 个角色编号」。第一次建表时全部记录都算新增。

## 下载与任务管理

- 并行下载，线程数可调；已下载跳过、强制覆盖、自动依赖展开、失败重试、HTTP Range 断点续传、Manifest 与日志。
- 任务列表显示每个 Bundle 的状态、进度、已处理大小与速度，按 `资源ID · 分类 · 版本` 命名（重名自动加 `(2)`）。
- 暂停在当前分块边界生效；取消会保留已完成文件，非空 `.part` 文件留待续传。
- 支持预检查（只探测不下载）、下载并导出、仅导出本地资源。
- 导出用隔离子进程 worker 执行，Sprite/Texture 完整导出，`.atlas.txt → .atlas`、`.skel.bytes → .skel` 自动改名，Audio/Video/Font/Mesh 走专用导出，PPtr 依赖正常解析。
- 每个导出子进程的输出以 UTF-8 实时转发到「日志」页，长任务能看到 `开始：N 个对象 → 10/217 文件 → 完成`。

## 导出目录规则

「设置 → Export 目录布局」默认 `character`：按七位角色 ID 的前六位 / 末位拆成「特征 ID / 服饰 ID」。

```text
exported_assets/
├─ 111800/
│  └─ 1118001/
│     └─ Thumb_004.png
└─ 107700/
   └─ 1077004/
      ├─ ch_1077004/
      │  └─ ch_1077004.skel
      └─ 1077004/
         └─ 1077004.prefab
```

- 会剥掉 `Chara_Thumb_004_a/AssetBundles/Sprites/Chara/` 这类 Unity 包装目录；已存在的 `ch_<服饰ID>` / `<服饰ID>` 分组保留，不再额外套 `Sprites`、`Spine`、`Prefabs` 类型层。
- `HighQuality` 是默认版本，不建目录；`LowQuality` 才建。
- `Adults/` 与 `General/` 这类内容版本分别归档，不混放。
- SD / TF / ST Spine 先归入「特征ID/服饰ID」，再按家族 ID 分组，例如 `tf_1043001_m0.skel → 104300/1043001/tf_1043001/tf_1043001_m0.skel`。
- 缩略图（`Chara_Thumb_*` / `Item_*`）不建文件夹，直接平铺到所属层级，名字里带来源：`chara_1077001_2_1_Chara_Thumb_004_a.png`。同名缩略图的 S 档是 L 档的半尺寸副本，只保留 L。
- 没有七位角色 ID 的共享资源才按 `Sprites`、`Spine`、`Audio`、`Textures`、`Prefabs`、`Meshes`、`Fonts` 归档。
- 另两种布局：`original` 保留原始资源路径，`id` 按资源 ID 归档（同 ID 多版本会建版本子目录）。
- 路径冲突时用 Bundle 标识加后缀，不覆盖。换布局不会整体搬迁旧文件；但重新导出同一个 Bundle 且本轮全部成功时，会按历史 Manifest 清掉该 Bundle 之前生成的过期路径。
- 旧版本遗留的错位目录：在设置页点「修复历史导出分类 / 清理残留」，按历史 Manifest 与资源表把登记过的文件移到当前规则的位置。未登记的文件保留，不会擅自删除。

## LowQuality 默认策略

「跳过 LowQuality 版本」默认开启。下载与预检查会排除版本、资源路径或 Bundle 名明确标了 `LowQuality` 的记录；没标质量的资源照常下载。依赖展开同样遵守这条，避免把明确的 LowQuality 依赖重新拉回队列。资源表仍显示全部版本，关掉开关就能手动下载低质量版本。

## 声音 Catalog、语音与剧本

- **合并**：主 Catalog 与声音 Catalog（`catalog_sound.bundle`，独立下载地址）在建表时合并成同一张表，`catalog` 列区分 `main` / `sound`。
- **语音落点**（`character` 布局）：`<特征ID>/audio/` 是整套皮肤共用的立绘语音，`<特征ID>/<服饰ID>/audio/` 是该皮肤独占的语音，`<特征ID>/<服饰ID>/st_<ID>/audio/` 是剧情台词（与 `st_` 骨架同目录）。`Bgm/`、`Se/`、`BgVoice/` 等公用音频各自落回自己的目录，不进角色目录。
- **ImportChara 语音**默认导出（文件名形如 `a001_002_0277`，剧本解析确认属于 `CharaScenario<七位ID>` 个人剧情）。勾选「跳过 ImportChara 角色个人剧情语音」可省掉约一半语音体积。
- **剧本解析**默认开启。首次建表会下载 10 个剧本 Bundle（约 13 MB）到 `script_cache/<Catalog 版本>/`，生成 `data/voice_script_map.csv`，并在资源表 `script` 列标注每条语音被哪本剧本确认（如 `CharaScenario1063001 245/245`）。
- **缓存按 Catalog 版本失效**：Bundle 文件名是路径哈希，官方更新后同名不同内容，所以缓存目录用 Catalog 文件的尺寸 + 修改时间做版本号，更新后自动换新目录、删旧目录。
- **台词对照表**：每个导出语音的目录里会生成 `voice_lines.csv`（`voice` / `file` / `speaker` / `line` / `book` / `note`），导出根目录再汇总一份 `voice_lines_all.csv`（多一列 `dir`）。`note` 说明台词来源：`剧本 <book>` 表示已对上，`该角色剧本书未收录` 表示当前 Catalog 没有该角色的剧本书（多为缓存过期，刷新后重新生成），`剧本中无对应台词` 表示战斗 / 系统语音。
- **不导出语音**：勾选后所有 `Sound/Voice/` 既不进资源表也不下载，只留 Bgm / Se / BgVoice（省下约 27 GB）。剧本唯一用途是确认语音归属，所以会跟着跳过剧本解析与 `*.book.txt` 导出。

## SD / CH Spine 全局动作

- 只处理文件名或路径含明确 `sd_` / `ch_`（或 `sd-` / `ch-`）标识的 `.skel`，`chara` 这类相似前缀与其他 Spine 文件不动。
- 原始 `.skel` 不覆盖：改后的 JSON 与可选 `_with_actions.skel` 输出到独立的动作输出目录，并镜像来源相对路径。
- 可配置 Converter、Root 骨骼名、动作模板、`--remove-curve`、是否输出 SKEL、是否保留中间 JSON、覆盖时是否备份 `.bak`。
- 动作模板支持跳跃、左右摇摆、上下弹动、左右抖动；「关键帧编辑器」可逐帧改时间与 X/Y，显示进度、位移变化量与区间时长。
- 默认不随导出自动执行。要自动就跑，在「路径与运行」页勾「导出完成后自动处理 SD/CH Spine」；也可以不下载、直接在「目标文件」页扫目录或添加 `.skel` 后独立执行。
- 没配 Converter 时普通下载与导出照常完成，只在日志里提示并跳过动作阶段。

## 界面

- 五个页签：资源库、下载 / 导出任务、Spine 全局动作、设置、日志。
- 内容比窗口高的页面（设置、「路径与运行」）可以滚轮或滚动条上下翻，窗口拉到最小也不会切掉控件。
- 资源表与任务表的列宽随窗口伸缩，窗口变窄时各列收到最小宽度后横向滚动，表头不会被挤乱。
- 界面事件每 50 ms 处理一次、导出进度每 150 ms 轮询一次，进度条跟得紧；`config.json` 保存常用设置，点「保存设置」或关闭程序时写入。

## 规则边界

- 角色分类只看七位 ID：前六位是特征 ID，最后一位是服饰 ID。
- LowQuality 过滤依据资源表的质量字段与资源路径；没明确标记的保留。
- Spine 动作只处理识别到 SD / CH 标识的 `.skel`，默认不自动执行。
