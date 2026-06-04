# Excel 新旧表对比 Web 系统

本地单机 Web 工具，用于上传旧版和新版 `.xlsx` 文件，按每个 sheet 第一列 ID 对比新增、删除和修改，并下载带颜色标注的 Excel 差异报告。

## 运行

需要 Python 3.11+。

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m uvicorn app.main:app --reload --host 127.0.0.1 --port 8000
```

浏览器打开：

```text
http://127.0.0.1:8000
```

## 比对规则

- 每个 sheet 独立比较。
- 默认第 5 行开始为数据区，前 4 行不参与比较。
- 第一列非空值作为记录 ID。
- 旧表有、新表没有：删除。
- 新表有、旧表没有：新增。
- 两边都有相同 ID：逐列比较单元格值，任意列不同即为修改。
- 同一个 sheet 内重复 ID 会中止比对并显示错误。

## 报告颜色

- 绿色：新增行。
- 红色：删除行。
- 黄色：修改过的单元格。
- `Summary` sheet 汇总各 sheet 变更数量。
- `Change Details` sheet 列出每个修改单元格的旧值和新值。
