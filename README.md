# 监理安全隐患资料整理工具

这是一个 Windows 办公环境下使用的 Tkinter 桌面原型工具，用于批量整理安全隐患照片，生成可编辑 Word 通知单和当次 Excel 汇总表。

## 运行

```powershell
dist\SafetyNoticeTool.exe
```

双击 `dist\SafetyNoticeTool.exe` 会直接打开桌面端 GUI，不显示控制台窗口。

## 打包 EXE

开发目录下执行：

```powershell
scripts\build.bat
```

生成目录：

```text
dist/
  SafetyNoticeTool.exe
  tongzhidan.docx
  yinhuantupin.docx
  data/
  output/
  templates/
```

`tongzhidan.docx` 保持外置，后续可以直接替换或修改。

## 输入

- `tongzhidan.docx`：主通知单模板。
- 多张隐患照片。
- 项目名称、通知编号、巡查日期、整改截止日期等表单信息。
- 可选择 Word 和 Excel 的生成文件存放路径。
- 可上传 Word、Excel、PDF 模板文件；其中 `.docx` 可作为当前通知单 Word 模板。

## 输出

生成结果位于软件中选择的存放路径：

```text
<存放路径>/<日期目录>/
```

包含：

- `监理通知单_<项目名称>_<日期>.docx`
- `隐患汇总_<项目名称>_<日期>.xlsx`

本地历史记录保存到：

```text
data/history.json
```

## 当前说明

- GUI 统一使用 Tkinter。
- 照片上传后按随机顺序排列。
- 照片上传后在编辑区显示缩略图，点击缩略图可放大查看。
- 项目概况内容会在重启后保留，可通过“清空项目概况”按钮重置。
- 整改截止日期按巡查日期后 3 至 5 天自动计算，可在界面选择天数。
- Word 模板保持外置，后续可直接修改。
- 生成 Word 保持可编辑模式。
