# Excel 批量重命名工具

## 功能

从 Excel 表格的某一列读取新名称，批量重命名目标目录中的文件。

## 用途

- 有 100 个图片/文档要按标准命名，你有命名规则表
- 客户给你一份清单要你改文件名
- 项目文件要批量重命名

## 安装

```bash
pip install pandas openpyxl
```

## 用法

### 基础用法（预览）

```bash
python3 batch-rename-from-excel.py 你的表格.xlsx --name-col "新名称"
```

只会预览，不会真正改名。

### 真正执行

```bash
python3 batch-rename-from-excel.py 你的表格.xlsx --name-col "新名称" --run
```

### 高级用法

```bash
python3 batch-rename-from-excel.py 表格.xlsx \
  --sheet "Sheet1" \
  --name-col "标准名称" \
  --old-col "原名称" \
  --dir /path/to/files \
  --run
```

## Excel 格式

表格至少要有两列：

| 原名称 | 标准名称 |
|---|---|
| img001.jpg | 产品A_白_正面.jpg |
| img002.jpg | 产品A_黑_正面.jpg |

- **新名称列（必需）**：`--name-col "标准名称"`
- **旧名称列（可选）**：`--old-col "原名称"`（用于精确匹配）

## 注意事项

- 先用**预览模式**跑一遍，确认无误后再加 `--run`
- 重命名不可逆，重要文件先备份
- 文件名不能包含特殊字符

## 常见问题

**Q: 提示"找不到文件"？**  
A: 检查 Excel 中的文件名和实际文件名是否一致（区分大小写）

**Q: 有些文件没匹配上？**  
A: 提供旧名称列 `--old-col`，用精确匹配

**Q: 能支持子目录吗？**  
A: 暂只支持单层目录，后续版本支持递归

## 许可

MIT License — 可免费使用、修改、分发