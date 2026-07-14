# Excel/CSV 转 Word 大纲

将 Excel（.xlsx）或 CSV 表格数据，转换为带有层级缩进和彩色标注的 Word 大纲文档（.docx）。

## 功能

- 支持 **.xlsx** 和 **.csv** 文件格式
- 指定列范围（如第 1～6 列）参与转换
- 向下填充空单元格（表格中合并单元格留空的常见情况）
- 合并层级设置：
  - 留空 — 全不合并，每列都作为独立叶子
  - N — 前 N 列作为大纲路径，剩余列作为子项
  - 1-N — 同上，从第 1 层开始连续
- 预览树形结构，确认后再导出
- 后台线程导出，不阻塞界面
- 自动探测 CSV 编码（UTF-8 / GBK / GB2312 等）

## 效果

导出的 Word 文档具有：

- 每层 22pt 缩进
- 每层不同颜色（深蓝 → 绿 → 橙 → 灰 → 紫 → 红）
- 根层级加粗显示
- 字体大小随层级递减

## 使用方法

### 1. 安装依赖

`ash
pip install -r requirements.txt
`

### 2. 运行

`ash
python excel_to_outline.py
`

### 3. 操作界面

1. **输入文件** — 选择 .xlsx 或 .csv 文件
2. **工作表** — xlsx 时可选，留空使用第一个工作表
3. **输出文件** — 选择 .docx 保存位置
4. **列范围** — 参与转换的列范围，如 1～6
5. **跳过行** — 跳过文件开头的 N 行（如标题行）
6. **填充空单元格** — 开启后空单元格沿用上一行同列的值
7. **合并层级** — 控制树形结构的深度
8. **预览** — 先看树形结构再导出
9. **导出 Word 文档** — 后台生成文档

## 数据结构示例

假设 Excel 数据如下：

`
A         B         C
产品     功能      状态
登录     验证码    已完成
登录     密码      已完成
注册     邮箱      开发中
`

设置合并层级为 1，将生成：

`
登录
  验证码 → 已完成
  密码 → 已完成
注册
  邮箱 → 开发中
`

## 项目结构

`
excel-to-outline/
├── excel_to_outline.py    # 主程序
├── requirements.txt       # Python 依赖
├── setup.py               # 安装脚本
├── .gitignore
└── README.md              # 本文件
`

## 依赖

- Python ≥ 3.8
- [openpyxl](https://pypi.org/project/openpyxl/) — 读写 xlsx
- [python-docx](https://pypi.org/project/python-docx/) — 生成 Word 文档

## 许可证

MIT
