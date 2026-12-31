# dsh-origin-local

在 [DeepSeek Harness (DSH)](https://github.com/deepseek-ai/deepseek-harness) 里通过 MCP 驱动 **OriginLab Origin** 作图的插件。

说一句话，Origin 窗口里就一步步长出表格和图来——你能亲眼看着它画。

- DSH 里的 MCP server 名：`origin_local`，工具前缀 `mcp__origin_local__`
- 17 个工具：建表、导入 CSV、画线图/散点/柱状、双 Y 轴、改样式、填充峰面积、加标注线、执行 LabTalk / X-Function、导出 PNG
- 单文件 Python 实现，不依赖任何第三方 MCP 框架，只依赖 OriginLab 官方的 `originpro` 包

> 仅支持 **Windows**（Origin 的 COM 自动化只在 Windows 上可用）。
> 需要本机装有 **OriginPro 2021 或更高版本**，以及对应的授权。

---

## 工具清单（17 个）

| 分类 | 工具 | 作用 |
| --- | --- | --- |
| 数据 | `origin_status` | 检查连通性，返回 Python / Origin 路径与已有句柄 |
| 数据 | `origin_write` | 用内联数据建工作表 `{列名: [数值...]}`，第一列作 X |
| 数据 | `origin_import` | 导入本地 `.csv` / `.tsv`，第一行表头、第一列作 X |
| 绘图 | `origin_plot` | 新建图：`line` / `line_symbol` / `scatter` / `column` |
| 绘图 | `origin_addplot` | 把别的列追加到已有图上（如散点上叠拟合线） |
| 绘图 | `origin_plot2y` | 双 Y 轴图（左轴一条曲线，右轴另一条，如 TG + DTG） |
| 样式 | `origin_style` | 轴标题、坐标范围、颜色、符号、线宽（含右轴） |
| 样式 | `origin_setplot` | 直接设某条曲线的数值属性（如 `line.connect`） |
| 样式 | `origin_fill` | 曲线下填充（type 9 = 填充到下一条曲线），用来标峰面积 |
| 标注 | `origin_addline` | 按数据坐标画一条直线（基线、切线） |
| 标注 | `origin_addlines` | 一次画多条直线（贯穿全图的竖线等） |
| 标注 | `origin_label` | 在数据坐标处加文字标签（温度数字等） |
| 计算 | `origin_xfunc` | 在工作表里执行 Origin 原生 X-Function（`differentiate`、`integ1` 积分等）并读回结果 |
| 计算 | `origin_labtalk` | 执行一段 LabTalk 脚本，兜底修改 originpro 没暴露的属性 |
| 接入 | `origin_adopt` | 接管一个已存在的 Origin 图窗口 |
| 导出 | `origin_export` | 把图导出为 PNG |
| 导出 | `origin_view` | 把图直接作为图片回传给模型确认效果 |

---

## 环境要求

| 项目 | 要求 | 实测通过 |
| --- | --- | --- |
| 系统 | Windows 10 / 11 | Windows |
| Origin | OriginPro 2021+，64 位 | OriginPro 2024 (10.100178) |
| Python | 64 位，3.10–3.12 | 3.11.6 |
| DSH | 0.3.x（自带 `@deepseek-ai/dsh-mcp-client`） | 0.3.0-rc.4 |
| Python 包 | `originpro>=1.1.0`、`numpy>=1.24` | originpro 1.1.15 / OriginExt 1.2.6 / numpy 2.4.6 |

> Origin 与 Python 的位数必须一致（都是 64 位）。

---

## 安装

### 方式 A：一键脚本（推荐）

在本文件夹里打开 PowerShell：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

脚本会：建一个 venv 在 `%USERPROFILE%\.dsh-origin\venv`、装 `originpro` 和 `numpy`、把 `origin_mcp.py` 拷到 `%USERPROFILE%\.dsh-origin\`、自动把 `cordis.patch.yml` 里两处占位路径改成你的真实路径。

自动找不到 Python 时手动指定：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Python "D:\Python311\python.exe"
```

### 方式 B：手动

```powershell
python -m venv %USERPROFILE%\.dsh-origin\venv
%USERPROFILE%\.dsh-origin\venv\Scripts\python.exe -m pip install -r requirements.txt
copy origin_mcp.py %USERPROFILE%\.dsh-origin\
```

然后编辑 `cordis.patch.yml` 里这两行（路径用正斜杠 `/`）：

```yaml
        command: 'C:/Users/你的用户名/.dsh-origin/venv/Scripts/python.exe'
        ...
          - 'C:/Users/你的用户名/.dsh-origin/origin_mcp.py'
```

### 装进 DSH

把整个文件夹作为本地 bundle 安装。可以直接把这句话发给 DSH 助手：

```
请安装插件：<这个文件夹的完整路径>
```

或在 DSH 插件页面选择本地文件夹安装。装好后插件列表里会出现 `dsh-origin-local`，工具以 `mcp__origin_local__*` 出现。

### 验证

不需要打开 Origin 就能测协议层（只做握手和列工具，不启动 Origin）：

```powershell
%USERPROFILE%\.dsh-origin\venv\Scripts\python.exe examples\test_mcp.py
```

看到 `tools (17)` 和 `smoke test passed` 即正常。

真正画图则在对话里说一句：

> 用 Origin 画 examples/demo_data.csv 里的三条曲线，加轴标题和颜色

---

## 设计说明（踩过的坑）

1. **单线程跑 COM。** Origin 的 COM 是套间线程模型；把 COM 调用丢到 worker 线程会让 `new_sheet()` **静默返回 None**（不报错）。本 server 所有 COM 调用都在主线程。
2. **TEMP 必须可写。** DSH 沙箱可能把 `TEMP/TMP` 指到 Origin 写不进去的目录；Origin 建新页面时要写临时文件，写不进去就**不报错、直接返回 None**。server 启动时会把 `TEMP/TMP` 指到脚本旁边的 `origin-temp/`（可用环境变量 `ORIGIN_MCP_TEMP` 覆盖）。
3. **只保留一个 Origin 实例。** 多个实例会让 COM 路由错乱；server 自己会拉起并保持一个可见的 Origin 窗口，**不要自己再另开一个**。
4. **退出时直接 `os._exit(0)`。** Origin 的 COM 析构在解释器收尾时会段错误（0xC0000005），而所有响应此时都已 flush，跳过收尾即可。
5. **启动时 `op.new()` 会新建一个空工程。** 如果你手动在同一个 Origin 里开着没保存的工程，请先保存再让 server 启动。重启 server 后旧的图句柄会失效（可用 `origin_adopt` 按窗口名接管）。

## 已知限制

- **文字上划线**：某些机器的 Origin 默认文本主题会给文本对象（轴标题、图例、标签）带上划线，这是 Origin 主题设置，不是本插件画的；到 Origin 的 图形主题/文本属性 里改。刻度数字（轴自动生成）不受影响。
- LabTalk 的部分属性赋值会返回 `True` 但实际不生效，本插件提供的工具都是在 Origin 2024 上实际验证过的。
- 首次实测环境是 DSH 0.3.0-rc.4 + OriginPro 2024；其他版本可能需微调 `cordis.patch.yml`（例如 `@deepseek-ai/dsh-mcp-client` 的字段）。

## 目录结构

```
dsh-origin-local/
├── origin_mcp.py        # MCP server（单文件，无第三方 MCP 框架依赖）
├── package.json         # DSH bundle 清单
├── cordis.patch.yml     # 把 server 注册进 DSH 的 patch（安装前改两处路径）
├── install.ps1          # 一键安装脚本
├── requirements.txt
├── LICENSE              # MIT
├── README.md
└── examples/
    ├── demo_data.csv    # 演示数据（可拿来试画图）
    └── test_mcp.py      # 协议层冒烟测试
```

## License

MIT。`originpro` / `OriginExt` 是 OriginLab 的官方 Python 包，使用本插件需自备 OriginPro 授权。

---

### English summary

`dsh-origin-local` is a DeepSeek Harness (DSH) bundle that registers a local MCP server (`origin_local`, 17 tools) driving OriginLab OriginPro 2021+ on Windows through the official `originpro` Python package. All COM calls run single-threaded (Origin's COM is apartment-threaded); TEMP is redirected to a writable folder because page creation fails silently otherwise. Run `install.ps1` to create a venv, install `requirements.txt`, and fill the two paths in `cordis.patch.yml`; then install this folder as a DSH bundle. Licensed MIT.
