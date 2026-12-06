# 多维表格同步助手 by 春风予LU

把 WPS / 金山**多维表格**的记录同步到 WPS **智能表格**的桌面工具，支持字段映射、定时同步、公式列自动填充、写入前字符清理，可打包为带卸载的 Windows 安装包。

## 功能

- 源：WPS 多维表格（AirScript 2.0 读取记录）
- 目标：WPS 智能表格（AirScript 2.0 批量写入，`Range.Value2`）
- 字段映射：勾选字段、自定义目标列 / 表头、调整顺序
- 全量同步：按批写入（默认 50 行/批），可勾选写入前清空旧数据
- 公式列自动填充：写入后把公式列（如 `F`）从第一条数据行向下填充
- 定时任务：按周几 + 时间点，或时间段内按间隔触发
- 系统托盘常驻，关闭窗口最小化到托盘
- 单实例运行，重复启动会唤醒已有窗口
- 浅色 / 深色 / 跟随系统三种外观

## 下载安装

前往 [Releases](https://github.com/soolecho/wps-bitable-sync/releases) 下载最新安装包 `WpsBitableSync-Setup-x.y.z.exe`。

国内镜像加速（把 GitHub 链接拼在镜像域名后面即可，`gh-proxy.com` 已实测可用）：

- `https://gh-proxy.com/https://github.com/soolecho/wps-bitable-sync/releases/download/v1.0.2/WpsBitableSync-Setup-1.0.2.exe`
- `https://ghproxy.net/https://github.com/soolecho/wps-bitable-sync/releases/download/v1.0.2/WpsBitableSync-Setup-1.0.2.exe`
- `https://ghfast.top/https://github.com/soolecho/wps-bitable-sync/releases/download/v1.0.2/WpsBitableSync-Setup-1.0.2.exe`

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
2. 填写目标 Webhook + 令牌 → 设置工作表名称、起始单元格 → 点「读取目标表头」。
3. 在「列映射」勾选字段，选择或输入目标列字母。
4. 按需设置「写入前清空旧数据」「每批写入行数」「公式填充列」。
5. 点「立即同步」，或在「定时任务」里配置自动同步。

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

### 写入前清理字符

在「目标」里勾选「启用字符清理」，然后设置：

- **清理字段**：源字段名，逗号分隔（如 `备注,请扫码设备SN/MAC`）；留空表示全部字段。
- **清理字符**：要删除的字符（如 `:,，；`），按单个字符删除。

只影响写入目标表的内容，源表不会被修改；开关和参数都会保存到配置中。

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
