# 多维表格同步助手 by 春风予LU

把 WPS / 金山**多维表格**的记录同步到 WPS **智能表格**的桌面工具，支持字段映射、定时同步、公式列自动填充、写入前内容处理（按字段删字符/截取/加前后缀），可打包为带卸载的 Windows 安装包。

## 功能

- 源：WPS 多维表格（AirScript 2.0 读取记录）
- 目标：WPS 智能表格（AirScript 2.0 批量写入，`Range.Value2`）
- 字段映射：勾选字段、自定义目标列 / 表头、调整顺序
- 全量同步：按批写入（默认 50 行/批），可勾选写入前清空旧数据
- 公式列自动填充：写入后把公式列（如 `F`）从第一条数据行向下填充
- 定时任务：按周几 + 时间点，或时间段内按间隔触发
- 多配置后台运行：每个配置独立启用/关闭定时，时间重叠时自动排队执行
- 系统托盘常驻，关闭窗口最小化到托盘
- 单实例运行，重复启动会唤醒已有窗口
- 浅色 / 深色 / 跟随系统三种外观

## 下载安装

前往 [Releases](https://github.com/soolecho/wps-bitable-sync/releases) 下载最新安装包 `WpsBitableSync-Setup-x.y.z.exe`。

国内镜像加速（把 GitHub 链接拼在镜像域名后面即可，`gh-proxy.com` 已实测可用）：

- `https://gh-proxy.com/https://github.com/soolecho/wps-bitable-sync/releases/download/v1.0.6/WpsBitableSync-Setup-1.0.6.exe`
- `https://ghproxy.net/https://github.com/soolecho/wps-bitable-sync/releases/download/v1.0.6/WpsBitableSync-Setup-1.0.6.exe`
- `https://ghfast.top/https://github.com/soolecho/wps-bitable-sync/releases/download/v1.0.6/WpsBitableSync-Setup-1.0.6.exe`

> 镜像为第三方加速服务，若失效请直接使用 GitHub Releases 链接。

安装时可选择：

- 创建桌面快捷方式
- 开机自动启动（登录后缩到托盘运行）

## 使用前准备（AirScript 2.0）

需要两边各建一个 AirScript 2.0 脚本，并分别拿到 Webhook 链接和脚本令牌。

1. **源脚本**：打开源多维表格的 AirScript 编辑器，粘贴 [airscript/source_export.js](airscript/source_export.js) 全部内容并保存，复制 Webhook、生成令牌。
2. **目标脚本**：打开目标 WPS 智能表格的 AirScript 2.0 编辑器（「文档共享脚本」选择 AirScript 2.0），粘贴 [airscript/target_write.js](airscript/target_write.js) 全部内容并保存，复制 Webhook、生成令牌。

> 脚本令牌有效期约半年，过期后重新生成并更新到软件里。

## 使用流程

1. 填写源 Webhook + 令牌 → 点「读取数据表与字段」→ 选择数据表。
2. 填写目标 Webhook + 令牌 → 点「读取工作表」选择目标工作表（也可直接输入名称）→ 点「读取目标表头」。
3. 在「列映射」勾选字段，选择或输入目标列字母。
4. 按需设置「写入前清空旧数据」「每批写入行数」「公式填充列」。
5. 点「立即同步」，或在「定时任务」里配置自动同步。

### 多配置后台定时

每个配置（顶部「配置文件」下拉里的每一项）都独立保存自己的「启用定时同步」开关和定时规则。启用后，即使当前界面显示的是别的配置，它也会在后台按计划执行。

- 多个配置同时到点：按顺序排队，一次只运行一个，不会并发写入。
- 同一配置上一次还没跑完：本次触发会跳过，避免重复执行。
- 修改开关或定时规则后，建议点一次「保存配置」，确保写入配置文件。

### 工作表选择

- 目标表先点「读取工作表」，从下拉里直接选择；留空表示写入当前活动工作表。
- 目标脚本需要是最新版（支持 `action=list`）；旧脚本重新粘贴一次 `airscript/target_write.js` 即可。
- 源表选择会同时保存名称和 SheetId；重新打开时只显示 `SheetId=...` 也能正常同步，点「读取数据表与字段」可刷新名称。

### 起始单元格

`A1` 表示从第 1 行第 1 列开始写，数据向右、向下扩展。

- 勾选「写入表头」：表头在第 1 行，数据从第 2 行开始。
- 不写表头：数据直接从起始单元格开始。
- 指定了目标列（如 `B,D,F`）时，起始单元格只使用行号，列由映射决定。

### 公式列自动填充

在「公式填充列」填 `F`（多列用 `F,G`）。同步完成后会把第一条数据行的公式向下填充到最后一条数据行。

- 公式列不参与数据写入；
- 勾选「写入前清空旧数据」时会保护公式列，并在填充后清掉新数据下方多余的旧公式；
- 请确保第一条数据行已经存在公式模板。

### 写入前内容处理

在「内容处理」标签页勾选「启用写入前内容处理」，然后按字段添加规则。每行可设置：

| 源字段 | 删除字符 | 删开头 | 删结尾 | 添加前缀 | 添加后缀 |
|---|---|---|---|---|---|
| 如 `SN` | 如 `:,，；` | 数字 | 数字 | 文本 | 文本 |

- 「源字段」留空表示全部字段；同一字段可以添加多行，按表格顺序依次执行。
- 每行内部顺序：删除字符 → 删除开头 → 删除结尾 → 添加前后缀。
- 只影响写入目标表的内容，源表不会被修改；前后缀只加在非空文本上。
- 开关和规则都会保存到配置中。

示例：`SN` 原值 `A:123456`，删除字符 `:`、删除开头 1 个字符、添加前缀 `WH-`，写入结果为 `WH-123456`；另一行 `备注` 只删除 `,` 和 `，`。

## 本地运行

```bash
pip install -r requirements.txt
python gui.py
```

## 打包（GitHub Actions）

打包在 GitHub Actions 中自动完成，本地无需安装 Nuitka / Inno Setup。

推送 `v*` 标签即自动构建安装包并发布 Release：

```bash
git tag v1.0.0
git push origin v1.0.0
```

也可以在 GitHub 仓库的 Actions 页面手动运行 `Build Windows Installer`（workflow_dispatch），生成的安装包在 Actions 的 Artifacts 中下载。

工作流会：

1. 安装 Python 依赖与 Nuitka；
2. 安装 Inno Setup 6；
3. 运行 `packaging/build.ps1` 生成安装包；
4. 上传产物，并在打标签时创建 GitHub Release。

## 安全说明

本仓库不包含任何 Webhook、令牌或账号配置。`config.json`、`.env`、`configs/` 已被 `.gitignore` 排除，请勿把真实凭据提交到公开仓库。
