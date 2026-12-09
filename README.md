# MyWorkBench

多 Excel 统一工作台：一个 Tab 绑定一个工作簿，切换 Tab 切换上下文；软件中的编辑直接写回 Excel，Excel 中的改动会自动刷新到软件；并提供筛选、条件格式、分类视图等 Excel 本身没有的扩展能力。

## 直接运行（已打包）

双击 `D:\CloudSpace\software\MyWorkBench\MyWorkBench.exe` 即可启动，无需安装 Node.js 或 Python。仍然需要本机安装 Microsoft Excel。

## 从源码运行

前置条件：Windows、Microsoft Excel、Node.js 22+、Python 3（需安装 pywin32）。

```bash
npm install
npm run bridge:install
npm run dev
```

开发模式下先启动 Vite（5173 端口），再启动 Electron。生产构建：

```bash
npm run build
npm start
```

如果启动时报 `Cannot read properties of undefined (reading 'whenReady')`，说明环境里设置了 `ELECTRON_RUN_AS_NODE=1`，启动脚本已经清空该变量；手动启动时也需要清掉。

重新制作目录版程序：`npm run build && npm run bridge:freeze && npx electron-builder --win --x64`，产物在 `release-r5/win-unpacked/`，把该目录内容整体复制到 `D:\CloudSpace\software\MyWorkBench\` 即可。该命令会先用 PyInstaller 冻结 COM 桥接，再用 electron-builder 打包成带全部 DLL 的目录形式。若输出目录被占用报 EBUSY，先关闭程序，或改 `package.json` 的 `build.directories.output` 换一个新目录。

## 使用

1. 点左侧导航栏的 `+` 选择 Excel 文件，可一次选多个。每个工作簿显示为左侧导航按钮，按钮上显示文件名与绝对路径；点击切换，右侧 `×` 关闭。打开过的文件列表会自动保存，下次启动自动恢复；若文件已被删除或移动，会跳过并在状态栏提示。
2. 工具栏切换工作表；表格内双击单元格编辑，回车后写回 Excel。
3. Excel 窗口默认隐藏：绑定文件后不会弹出 Excel，数据直接在软件里显示。后台会有一个不可见的 Excel 进程负责读写（COM 方案要求）。
4. 文件占用策略（按需加锁）：软件平时以只读方式打开工作簿，**不锁文件**，AI 或其他进程可以随时打开并写入。你在软件里编辑单元格时，会临时获取写权限、写回并立即释放；如果此刻文件正被别的进程独占，写回会给出「文件正被其他程序占用」提示，不会卡死。外部进程保存文件后，软件通过磁盘文件签名在 0.5 秒内检测到并自动刷新视图。
5. 关闭左侧的工作簿导航不会额外保存；单元格编辑本身已即时写回。窗口为无边框样式，左上角“工作簿”区域可拖动窗口、双击最大化/还原；最小化、最大化/还原和关闭按钮在表格上方工具栏的最右侧。
6. 分类入口在**表头的下拉箭头**里，只对**带下拉选项的列**显示（在 Excel 里通过「数据验证 → 序列」设置的列）。点击箭头可按此列分类、勾选类别过滤、全选、按分类排序或取消分类；普通文本列不显示该按钮。
7. 「条件格式」可按列值给整行着色。
8. 分类、条件格式、命名视图保存在 Excel 同目录的 `<文件名>.workbench.json`，原工作簿不被改造。

## 结构

- `main/`：Electron 主进程，管理 RPC、文件对话框与 sidecar 配置。
- `bridge/com_bridge.py`：pywin32 COM 桥接，负责打开/读取/写回工作簿与变更检测。
- `src/renderer/`：React + AG Grid 界面。
- `samples/demo.xlsx`：可用于快速验证的示例表格。

## 已知限制

- 依赖本机 Microsoft Excel；Excel COM 事件在本机不可靠，因此采用 0.5 秒轮询内容签名检测外部变更。
- 超大工作表（数万单元格）的轮询会有开销，读取上限为 5000 行 / 200 列。
- 分类视图目前是「从表头菜单按字段过滤 + 排序 + 计数」，不是飞书看板式拖拽卡片或带组标题/折叠的分组显示。
- AG Grid 使用 Community 版，未使用需要 Enterprise 授权的行分组功能。
