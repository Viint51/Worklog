# WorkLogWidget · 工作记录桌面小工具

一个常驻桌面右侧的轻量时间记录工具。按半小时/整点时段记录你「做了什么」，支持标签分类、备注、自动观察前台窗口、计时器、一键复盘统计，并可导出 Excel。数据以 Markdown 文件本地存储，随时可备份。

![C#](https://img.shields.io/badge/C%23-WinForms-178600) ![License](https://img.shields.io/badge/license-MIT-blue) ![Platform](https://img.shields.io/badge/platform-Windows-0078D6)

---

## ✨ 功能特性

- **时段记录**：内置完整作息时间槽（8点前 / 8:00–12:00 每半小时 / 12:00–13:30 午休 / 13:30–18:00 每半小时 / 18:00–22:00 整点 / 22点后），每个时段可填内容、选标签、加备注。
- **标签分类**：内置「工作 / 会议 / 学习 / 休息」，可在「标签管理」里增删，多机可用 `tags.txt` 同步。
- **自动观察模式**：点「眼睛」按钮开启，每 30 秒采集一次前台窗口（进程名 + 标题）自动写入当前时段备注；连续 15 分钟无键鼠操作自动关闭。
- **计时器**：底部输入任务名 + 标签，点「开始」计时，结束后自动把耗时写入所覆盖的时段。
- **自动复制**：一键把空时段沿用上一时段内容（仅 8:30–12:00、13:30–18:00 范围）。
- **复盘分析**：近 7 天 / 30 天 / 半年 / 1 年 / 本月 / 本季度 / 自定义区间，统计累计时长、记录条数、活跃天数、日均投入及各标签占比。
- **Excel 导入 / 导出**：导出为 `.xls`（SpreadsheetML，Excel 直接打开，无需装库），支持再导入还原。
- **节假日与加班标记**：启动时后台同步今年节假日与调休补班安排（数据来自 timor.tech），自动识别「节假日 / 周末 / 8点前 / 18点后」加班。
- **防遗忘提醒**：超过 30 分钟未更新记录，托盘气泡提醒；关机前若有未更新记录会暂停并提示补充。
- **托盘常驻**：关闭按钮收进托盘，`Esc` 隐藏窗口，`Ctrl+S` 立即保存，`Ctrl+←/→` 切换日期。

---

## 🚀 快速开始

### 方式一：直接运行（推荐）

下载 `WorkLogWidget.exe`，双击运行即可，无需安装。程序会在 exe 同目录下自动创建：

```
WorkLogWidget.exe
工作记录/            # 每日记录（yyyy-MM-dd.md）
tags.txt            # 标签列表
config.txt          # 配置（可选）
holidays_auto.txt   # 自动同步的节假日
workdays_auto.txt   # 自动同步的调休补班
```

### 方式二：自行编译

需要 Windows + .NET Framework（WinForms）。

用 csc 命令行：

```cmd
csc /target:winexe /reference:System.Windows.Forms.dll,System.Drawing.dll /out:WorkLogWidget.exe WorkLogWidget.cs
```

或用 Visual Studio 新建「Windows 窗体应用」项目，把 `WorkLogWidget.cs` 加入后编译。

---

## 📂 数据说明

| 文件 / 目录 | 说明 |
|---|---|
| `工作记录/yyyy-MM-dd.md` | 每天一份记录，纯文本，可直接查看/备份 |
| `tags.txt` | 标签列表，每行一个 |
| `config.txt` | 可选，`start=7` / `end=22` 设置作息范围 |
| `holidays.txt` / `holidays_auto.txt` | 手动 / 自动同步的节假日 |
| `workdays.txt` / `workdays_auto.txt` | 手动 / 自动同步的调休补班 |
| `observe.log` / `crash.log` | 观察模式日志 / 崩溃日志（自动生成） |

单日记录文件示例：

```markdown
# 2026-11-29 周日 工作记录

- 08:00前
- 08:00-08:30 [工作] 整理当日计划
- 08:30-09:00 [工作] 
  备注：自动记录，查看备注
```

---

## 🔧 使用小贴士

- 点日期文字可弹出日历跳转到任意日期；点「◀ ▶」切换前后一天。
- 每个时段左侧「+」可展开备注框，点程序外部自动收起并保存。
- 「☰」菜单里有：回到今天、标签管理、导出/导入 Excel、打开记录文件夹。
- 数据保存在本地，建议定期把「工作记录」文件夹打包备份，或整个目录同步到网盘/Git。

---

## 📄 许可证

MIT License，自由使用、修改与分发。