# Daily Report

Excel A→B→C 日报 MVP（`daily_report_mvp.py`）。

## 运行

```bash
pip install pandas openpyxl
python daily_report_mvp.py
```

将 `A.xlsx`、`B.xlsx`、`C.xlsx`、`D.xlsx`、`location.xlsx`、合同价格表放在同目录，按脚本内 `EXPERIMENT_MODE` / 路径配置使用。

## 推送到 GitHub

在 GitHub 网页新建仓库（建议名：`daily-report`），然后：

```bash
cd E:\ai\dailyreport
git remote add origin https://github.com/<你的用户名>/daily-report.git
git branch -M main
git push -u origin main
```
