# 项目目录结构设计

```text
F:/workone/
  main.py
  requirements.txt
  README.md
  tongzhidan.docx
  yinhuantupin.docx
  data/
    history.json
  docs/
    development_requirements.md
    task_breakdown.md
    project_structure.md
  output/
    <日期目录>/
      监理通知单_<项目名称>_<日期>.docx
      隐患汇总_<项目名称>_<日期>.xlsx
  scripts/
    build.bat
    run.bat
  dist/
    SafetyNoticeTool.exe
    tongzhidan.docx
    yinhuantupin.docx
    data/
    output/
  src/
    safety_notice_tool/
      __init__.py
      app.py
      document_generator.py
      excel_exporter.py
      models.py
      storage.py
```

## 模块说明

- `main.py`：程序入口。
- `app.py`：Tkinter 桌面界面。
- `models.py`：本次编辑会话、隐患条目等数据结构。
- `document_generator.py`：Word 通知单和照片附件生成。
- `excel_exporter.py`：当次编辑内容 Excel 汇总。
- `storage.py`：本地历史记录读写。
- `data/history.json`：本地持久化历史记录。
- `output/<日期目录>/`：每次生成结果的输出目录。
- `scripts/run.bat`：开发运行脚本。
- `scripts/build.bat`：打包无控制台窗口的单文件 GUI EXE，并复制外置模板。
- `dist/SafetyNoticeTool.exe`：最终桌面端可视化程序，双击启动。

## 设计原则

- 模板外置，方便后续人工修改。
- 输出文件和历史数据分离。
- Word 与 Excel 生成逻辑分离，便于单独测试。
- 原型阶段不引入数据库，降低交付复杂度。
- Windows 单机办公环境优先。
