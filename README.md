# 学生作业智能检查系统 v2（增强导出版）

> [checkhomework](https://github.com/VansamaEVO/checkhomework) 的增强版 —— 在 v1 基础上新增**未交名单导出**与 **XLSX 成绩单导出**。

基于 **Streamlit** 的作业提交统计与人工阅卷平台。相比 v1，本版本完善了导出能力，覆盖「催交」与「归档」两个高频场景。

## ✨ 相比 v1 的新增功能

- 📥 **未交名单导出**：Tab1 直接下载未交作业学生名单，支持 **Excel（.xlsx）** 和 **TXT** 两种格式，文件名自动带上作业包名（如 `未交作业名单_作业3.xlsx`）
- 📊 **成绩单双格式导出**：评分结果可导出 **CSV** 或 **XLSX**，文件名同样动态命名（`{作业包名}_学生成绩单.xlsx`）
- 🐛 修复环形图编码问题：统一 Altair 编码为 `:Q` / `:N`，确保扇区与数字标签一一对应

## 🚀 快速开始

```bash
pip install -r requirements.txt
streamlit run check_homework_End2.py
```

浏览器访问 `http://localhost:8501`。

## 📦 使用流程

1. 上传花名册 Excel（含「学号」「姓名」列，表头自动识别）
2. 上传作业 ZIP 包（`.py` 文件以 9 位学号命名，支持子文件夹递归查找）
3. Tab1 查看提交统计，缺交时直接下载未交名单用于催交
4. Tab3 逐个阅读代码并人工打分
5. 下载 CSV / XLSX 成绩单归档

## 🛠 技术栈

- Python 3 · Streamlit
- pandas / openpyxl（Excel 解析）
- xlsxwriter（XLSX 导出）
- Altair（统计图表）

## 📁 项目结构

```
checkhomeworknew/
├── check_homework_End2.py   # 主程序（单文件应用）
└── requirements.txt         # 依赖列表
```

## License

MIT
