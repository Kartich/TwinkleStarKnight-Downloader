# Smart Bundle Downloader GUI v1.12

## v1.12 — 修复动作类型与关键帧模板同步

- **升级主界面视觉**：统一采用浅色工作区、卡片式布局、层级更清晰的标签页、现代化控件颜色与更宽松的间距；下载、资源表和导出核心逻辑保持不变。
- **恢复关键帧编辑的直接操作能力**：关键帧表支持双击直接编辑时间、X、Y；表内显示时间进度、相邻位移变化量（ΔX/ΔY）、区间时长和阶段，便于理解整个动作走势。
- **保留完整关键帧工具**：添加末尾、插入中点、复制、删除、均匀分布时间、单帧 / 全部 X/Y 归零、时间与位置步进、重新生成预设；至少保留两个关键帧，时间必须非负且严格递增。
- **关键帧成为真实动作数据**：保存的手动关键帧会直接交给导出引擎，不会再因动作类型是内置预设而被重新计算覆盖；旧配置中没有保存关键帧的内置预设仍会按原参数自动生成，维持兼容。
- **动作模板批量管理**：保留新建、更新、复制、删除、按类型批量套用预设、恢复默认动作与保存模板。
- Spine 功能范围仍限定为明确识别到 SD / CH 标识的 `.skel`，自动执行默认关闭；下载、资源表和角色分类规则不变。

## 当前导出目录规则（v1.9）

- 普通高质量角色资源不建立 `HighQuality/`；`ch_<服饰ID>`、纯服饰 ID 子目录直接放在对应服饰 ID 目录下。
- 低质量资源建立 `LowQuality/`，位置在它所归属的角色家族目录内。
- `Adults/` 与 `General/` 等实际存在的不同内容版本保留独立目录。
- 旧版本已经导出的目录不会因为更新程序自动改变。要修整旧文件，请在 GUI 设置里把「导出目录」指向旧版本的 `exported_assets`，载入对应资源表后执行「修复历史导出分类 / 清理残留」。程序会优先读取当前设置的日志目录，并自动查找旧导出目录同级的 `logs`；修复仅移动 Manifest 登记的文件，未登记文件保留。

面向 Windows 的独立 GUI 下载与 Unity Bundle 导出工具。保留 V7 核心的 Catalog 解析、资源表生成、Bundle 下载、依赖展开、断点续传、Manifest、UnityPy 导出和临时清理能力；同时优化角色导出路径，并集成可选的 SD/CH Spine 全局动作工具。

## 声音 Catalog、语音与剧本

- **合并方式**：主 Catalog 与声音 Catalog（`catalog_sound.bundle`，自己的下载地址）在建表时合并成同一张 CSV/XLSX，`catalog` 列区分来源（`main` / `sound`）。「分析 Catalog 文件」「在线更新 Catalog」都会同时处理两份，也可单独指定文件。
- **语音落点**（`character` 布局）：`Sound/Voice/<七位ID>/` 的立绘语音落在 `<特征ID>/audio/`（一套语音服务多套皮肤）、`<特征ID>/<服饰ID>/audio/`（该皮肤独占语音）或 `<特征ID>/<服饰ID>/st_<ID>/audio/`（剧情台词，与 `st_` 骨架同目录）。`Bgm/Se/BgVoice` 等公用音频各自落回 `Bgm/`、`Se/`、`BgVoice/` 文件夹，不进入角色目录。
- **ImportChara 语音**：`Sound/Voice/ImportChara/<七位ID>/` 的语音文件名形如 `a001_002_0277`，过去无法判断归属而被当作杂项跳过。剧本解析确认它们就是 `CharaScenario<七位ID>` 个人剧情的台词，因此**默认导出**；设置里勾选「跳过 ImportChara 角色个人剧情语音」可关闭，约省一半角色语音体积。
- **剧本解析**：设置里的「解析剧本」默认开启。首次建表会下载 10 个剧本 Bundle（约 13 MB）到 `script_cache/<Catalog 版本>/`，生成 `data/voice_script_map.csv`（语音名 / 所属剧本 / 台词数 / 人物 ID / 是否被剧本引用），并在资源表 `script` 列标注每个 Bundle 的语音被哪本剧本确认（如 `CharaScenario1063001 245/245`）。
- **剧本缓存按 Catalog 版本失效**：Addressables 的 Bundle 文件名是路径哈希，官方更新后**同名不同内容**（实测 `2df5c5b8…bundle` 两周内从 6.68 MB / 289 本涨到 6.76 MB / 585 本）。缓存目录因此以 Catalog 文件（尺寸 + 修改时间）生成的版本号命名，`更新 Catalog` 之后自动换新目录、旧目录删除，不会再出现「官方已更新但台词一直是空的」。
- **语音台词对照表**：音频导出的真实容器是 `ogg / m4a / wav / mp3`，表格扫描全部识别；导出时会在每个放语音的目录里生成 `voice_lines.csv`（`voice` / `file` / `speaker` / `line` / `book` / `note`），列出该目录实际导出的所有 clip；有剧本台词的填上说话人与台词，没有台词的保留空列，并由 `note` 说明原因——`剧本 <book>` 表示已对上台词、`该角色剧本书未收录` 表示当前 Catalog 里没有这个角色的剧本书（多为剧本缓存过期，刷新 Catalog 后重新生成即可）、`剧本中无对应台词` 表示战斗/系统语音。同时导出根目录会汇总一份 `voice_lines_all.csv`（多一列 `dir`），一次筛完所有语音目录。全局对照仍是 `data/voice_script_map.csv`，含 `speaker` / `line` 两列。
- **启动即读表**：程序启动会自动读取上次的资源表（含 CSV/XLSX/JSON），不需要再点「导入资源表」；只有当本地 Catalog 比表新、或表是旧版（没有 `catalog` 列）时才自动重建。
- **进度行显示**：下载与导出任务列表统一显示 `资源ID · 分类 · 版本`（同类重名自动加 `(2)`），不再显示 Bundle 哈希名。
- **任务行一任务一行**：进度事件按任务键（bundle / job 序号）固定到同一行，不再每刷新一次就新开一行；任务整体结束时仍停在「下载中/导出中」的行会统一标记为「已结束」。列表按名称首字母排序插入，不会随着任务完成顺序跳来跳去；界面事件每 50 ms 处理一次、导出进度每 150 ms 轮询一次，进度条跟得更紧。
- **列宽自适应**：资源表与任务表的列宽不再是写死的一排窄格子——窗口变宽时多出来的空间按比例分给 `Bundle` / `资源路径` / 任务名，窗口变窄时各列收缩到各自的最小宽度为止（再窄就横向滚动），表头文字不会被挤成一团。
- **导出日志实时流**：每个导出子进程的 stdout 以 UTF-8 逐行转发到界面日志（附带 bundle 标签），长 bundle 也能看到 `开始：N 个对象` → `10/217 文件` → `完成：ok/failed`，不再等到整批跑完才出现。同一 tick 内的多条日志会合并成一次控件写入，避免刷屏卡住 UI。
- **导出强制覆盖**：设置里勾选「导出时强制覆盖已存在的文件」（默认关闭，`config.json` 的 `force_overwrite`）。关闭时同名文件按内容判重跳过、或按版本加后缀保留两份；勾选后本次导出会直接覆盖同名旧文件。
- **不导出语音**：设置里勾选「不导出语音」后，所有 `Sound/Voice/` 下的语音既不进资源表也不会下载（只保留 Bgm / Se / BgVoice 等公用音频，约 27 GB 的语音部分整块省掉）。剧本的唯一用途就是确认语音归属，所以勾选后剧本解析（13 MB）与 `*.book.txt` 剧本导出会一并跳过；取消勾选即恢复。开关在 `config.json` 里是 `skip_voice`。
- **剧本导出**：导出 Adventure 剧本 Bundle 时，其中的 `.book` / `.chapter` 会被解码成可读文本 `*.book.txt` / `*.chapter.txt`——每条语音后紧跟它的台词与说话人。角色个人剧情（`CharaScenario<七位ID>`）直接落在该角色的 `<特征ID>/<服饰ID>/` 目录里，与语音同级；其余剧本（`MainScenario`、`StoryEventScenario` 等）统一放在 `Scripts/`。相同剧本跨版本重复时按内容 md5 只保留一份。
- **重复图片**：Sprite 与 Texture2D 若是同一张图（导出均为完整未裁切 Texture2D），按 PNG 内容 md5 只保留第一份，其余记为 `duplicate-image-skipped`；同名不同版本的文件用源目录后缀区分（如 `__Thumb_005_L`）。

## 启动

双击 `启动GUI.bat`（或直接跑 `pythonw ui\launch_gui.pyw`）。需要 Python 3.10 或更新版本，Tkinter 应随官方 Windows Python 安装提供。批处理用 `start "" pythonw.exe` 脱离启动并立刻退出，所以 GUI 旁边不会挂着黑色 cmd 窗口；若 GUI 初始化或回调异常，会显示错误提示并将详细 traceback 写入 `logs/gui_error.log`。

资源表读取与 Bundle 下载只依赖 Python 标准库。Unity 资源导出需要 UnityPy 和 Pillow，可从“设置 → 安装 / 检查导出依赖”安装。Spine 全局动作处理另需游戏/资源版本兼容的 `SpineSkeletonDataConverter.exe`，在“Spine 全局动作”页选择即可。

## 角色分类导出（精简路径）

“设置 → Export 目录布局”默认是 `character`，按七位角色 ID 的前六位 / 末位拆分为特征 ID 与服饰 ID。例如 `1077004` 对应 `107700/1077004`。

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

角色资源遵循原有 ID 归档思路，只在最外层增加“六位特征 ID”目录：`特征ID/服饰ID/文件`。会移除 `Chara_Thumb_004_a/AssetBundles/Sprites/Chara/` 等包装目录；已明确存在的 `ch_<服饰ID>` / `<服饰ID>` 分组会保留，但不再额外添加 `Sprites`、`Spine`、`Prefabs` 等类型子目录。若同一路径发生重名，会自动给文件名增加 Bundle 标识，避免覆盖。

无可识别角色 ID 的共享资源才按 `Sprites`、`Spine`、`Audio`、`Textures`、`Prefabs`、`Meshes`、`Fonts` 等类型目录归档，并去掉深层 Unity 包装路径。`original` 和 `id` 两种布局保留不变。

保留两种可选布局：

- `original`：保留原始资源路径。
- `id`：按资源 ID 归档；同一 ID 存在多个版本时会建立版本子目录。

路径冲突时会用 Bundle 标识生成区分后缀，避免覆盖不同资源。更换布局不会整体移动以前导出的文件；但重新导出同一个 Bundle 且本轮全部成功时，程序会参考历史导出 Manifest 清理该 Bundle 先前生成的过期路径。

## LowQuality 默认策略

设置中默认启用“跳过 LowQuality 版本”。下载与下载前预检查时，会排除 `version`、资源路径或 Bundle 名明确标记为 `LowQuality` 的记录；未标记高 / 低质量的资源不会被排除，因此不区分质量的角色资源仍会正常下载。该策略也用于依赖展开，避免明确标记为 LowQuality 的依赖被重新加入队列。资源表仍显示所有版本；关闭该选项后，可手动下载 LowQuality。

## SD / CH Spine 全局动作

新增“Spine 全局动作”页，将 `spine_global_action_tool` 的全局动作注入能力并入主程序：

- **默认关闭自动执行**：设置“导出完成后自动处理 SD/CH Spine”后，下载并导出或仅导出任务完成时才自动处理。
- **可独立执行**：不需要启动下载任务；扫描导出目录或手动添加 `.skel`，点击“执行列表中的 SD/CH Spine（独立运行）”即可运行。
- **目标范围严格限定**：只接收 `.skel` 文件，且文件名或路径中含明确的 `sd_` / `ch_`、`sd-` / `ch-` 等目标标识；会排除 `chara` 等相似但非目标前缀和其他 Spine。
- **源文件安全**：原始 `.skel` 不会被覆盖。修改后 JSON 与可选的 `_with_actions.skel` 输出至独立的动作输出目录，并镜像来源相对路径。
- 可配置 Converter、Root 骨骼名、动作模板、`--remove-curve`、是否输出 SKEL、保留中间 JSON，以及覆盖动作输出时备份 `.bak`。
- 动作模板支持跳跃、左右摇摆、上下弹动、左右抖动；动作参数与 Converter 设置写入 `config.json`。

自动处理需有效的 `SpineSkeletonDataConverter.exe`。如果没有配置 Converter，普通下载与导出仍会完成，只会在日志中提示并跳过 Spine 动作阶段。

## 资源表与记忆功能

- 支持 CSV、XLSX、JSON、TXT 分隔文本；可分析本地 Catalog 或在线更新 Catalog，并生成 CSV/XLSX。
- 支持关键字、分类、版本筛选及无版本记录筛选。
- 点击资源表任意列标题即可切换升序 / 降序；ID 列尽量按数字顺序排列。
- 支持 Ctrl/Shift 多选、勾选、全选筛选结果与反选筛选结果；勾选通过 Bundle 名称记忆。
- 默认记住资源表、搜索词、分类与版本筛选、排序列与方向、勾选项和窗口大小。
- `config.json` 保存常用设置；更改后可点“保存设置”，关闭程序时也会自动保存。

## 下载 / 任务管理

- 支持并行下载、下载线程数设置、已下载跳过、强制覆盖、自动依赖展开、失败重试、HTTP Range 断点续传、Manifest 和日志。
- 下载队列展示每个 Bundle 的状态、进度、已处理大小与速度。
- 支持暂停、继续、取消；取消会保留已完成文件，非空 `.part` 文件会留待后续续传。
- 支持预检查、下载并导出、仅导出本地资源。
- Export 使用隔离子进程 worker，保留完整 Sprite Texture 导出、Spine `.atlas.txt → .atlas` / `.skel.bytes → .skel` 处理、Audio/Video/Font/Mesh/Shader 等专用导出和 PPtr 解析。

## 项目文件

入口只有两个：双击 `启动GUI.bat`，或直接跑 `ui/launch_gui.pyw`。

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
data/                       Catalog 与资源表（可重新生成）
  catalog.bundle  catalog_sound.bundle
  bundle_id_mapping.csv/.xlsx          全量资源表
  bundle_id_mapping_new.csv/.xlsx       本次更新新增的资源（每次覆盖写）
  voice_script_map.csv
downloaded_bundles/         下载产物
exported_assets/            导出产物
logs/  script_cache/        运行日志与剧本缓存
tools/                      维护脚本与 SpineSkeletonDataConverter.exe
```

## 规则边界

- 角色分类依据七位 ID 的“前六位 = 特征 ID、最后一位 = 服饰 ID”执行。
- LowQuality 过滤依据资源表质量字段与资源路径判断；未明确标记 LowQuality 的资源保留。
- Spine 动作处理只针对明确识别到 SD/CH 标识的 `.skel`，默认不会在导出后自动执行。


## v1.7 — 回归原有角色 ID 归档

- **SD / TF / ST 不再作为独立大分类**。像 `sd_1043002_SkeletonData`、`st_1043002_SkeletonData` 这样的名称会先提取七位角色 ID `1043002`，再归入 `104300/1043002`，不会生成 `st_1043002_SkeletonData/` 等额外目录。
- **相关文件保持在同一角色归档内**。Spine 文件名中的 `sd_`、`tf_`、`st_` 只保留在文件名中，不参与顶层目录命名；资源名相同发生冲突时只对文件名添加冲突标识，不会再按每个资源名建文件夹。
- **质量仍独立区分，但置于角色 ID 里面**。示例：`104300/1043002/HighQuality/...` 与 `104300/1043002/LowQuality/...`；同一角色不同前缀且质量相同的 Bundle 使用同一个角色/质量分组。
- **遵循原脚本的 ID 模式**。`id` 布局严格按 Catalog 的 `id/[version]/filename` 保存，不再用文件名前缀覆盖 Catalog ID；`original` 布局保留原始路径。
- **兼容未使用七位角色 ID 的 CH 资源**。类似 `ch_100021` 的旧式 CH Spine ID 继续按独立 ID 归档；没有可识别角色编号的 SD/TF/ST 文件按 `Spine` 等资源类型归档，不会按每个名称创建独立目录。
- **历史路径可修复**。在设置页点击“修复历史导出分类 / 清理残留”，程序依据历史 Export Manifest 与资源表，将旧版散落在前缀目录下的可追踪文件移到新的特征 ID / 服饰 ID 目录。无 Manifest 记录的文件保留，不会擅自删除。
- 质量优先读取明确的版本字段，再查 `asset_root` 与 Bundle 名；`HighQuality_` 归一为 `HighQuality`，LowQuality 默认过滤逻辑不变。


## v1.8 — SD / TF / ST Spine 目录与版本规则修正

- SD/TF/ST Spine 仍先归入 `特征ID/服饰ID`，然后在服饰 ID 下按规范化家族 ID 分组，例如 `tf_1043001_m0.skel` → `104300/1043001/tf_1043001/tf_1043001_m0.skel`。不会为 `_m0`、`SkeletonData` 等单个资源名创建目录。
- `HighQuality` 为默认版本，不建立 `HighQuality` 目录；`LowQuality` 版本单独进入 `LowQuality/`。
- 同一 Spine 家族存在 `Adults` 与 `General` 时，分别进入 `Adults/`、`General/`，避免两个版本混放；如果某版本同时是 LowQuality，则在相应版本目录内再建立 `LowQuality/`。
- `original` 与 `id` 导出布局不变；普通非 SD/TF/ST 资源沿用原有角色归档逻辑。
- 新增回归测试覆盖 `tf_1043001_m0.skel`、高低质量路径、Adults/General 分离和历史导出修复。


## v1.9 — 修正角色子目录与默认质量目录

- `HighQuality` 是默认版本，不建立 `HighQuality/` 目录；普通角色资源中的 `ch_<服饰ID>`、纯服饰 ID 子目录直接位于对应服饰 ID 下。
- `LowQuality` 只在实际导出低质量版本时建立，并放在相应角色子目录内部；显式 `Adults` / `General` 等内容版本仍分别归档。
- 历史导出修复会结合 Manifest 的 Unity 路径和现有物理输出路径识别 `ch_<服饰ID>` / 纯服饰 ID 子目录，将它们从旧 `HighQuality/` 包装层中提出来；未登记文件仍保留。


## v1.10 — 启动器编码与错误诊断修复

- 两个 GUI 启动批处理改为无 BOM 的 ASCII + Windows CRLF，解决 `锘緻echo` 被当作命令的问题。
- 启动顺序改为先检测 `pyw.exe`、再检测 `pythonw.exe`，最后回退到可显示错误的控制台 Python。
- 新增 `launch_gui.pyw`：GUI 启动异常写入 `logs/gui_error.log` 并弹窗提示；Tk 回调异常也会写入日志，避免窗口进程静默退出而无法定位原因。


### v1.12 更新

- 在动作编辑器中切换内置动作类型时，自动载入该类型对应的关键帧模板，按当前时长、幅度、次数和方向生成实际动作数据。
- 切换到“自定义”只更改模式并保留当前关键帧，方便继续手工编辑。
- 同类型下编辑过的关键帧不会被添加动作流程无条件覆盖；“套用预设”仍可主动重新生成。
- 修复更新已选动作时，类型标签可能变化但关键帧仍沿用旧类型的问题。
- 增加类型模板同步回归测试。
