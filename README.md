# Markdown Unordered List to XLSX

将 Markdown（包括 Typora 编写的 Markdown）中的嵌套无序列表转换为 Excel 文件。

每一级列表对应 Excel 中的一列；每个叶子节点对应一行；父节点会按照其包含的叶子节点范围纵向合并，效果类似将 Markdown 导入 XMind 后再导出 Excel。

## 功能

- 支持 `-`、`*`、`+` 三种无序列表标记
- 根据空格或 Tab 缩进识别任意层级
- 将第一个一级标题 `# 标题` 作为根节点
- 按根节点到叶子节点的路径生成 Excel 行
- 自动纵向合并父层级单元格
- 同名兄弟节点分别计算范围，不会被错误合并
- 不设置颜色、列宽、行高等额外样式

## 环境要求

- Python 3.10 或更高版本

## 安装

```bash
git clone https://github.com/NeroAyase/markdown-unordered-list-to-xlsx.git
cd markdown-unordered-list-to-xlsx
python -m pip install -r requirements.txt
```

## 使用方法

指定输入和输出文件：

```bash
python md_unordered_list_to_xlsx.py input.md -o output.xlsx
```

省略 `-o` 时，输出文件会与输入文件同名：

```bash
python md_unordered_list_to_xlsx.py input.md
```

例如，`功能清单.md` 会生成同目录下的 `功能清单.xlsx`。

路径中包含空格时，请使用引号：

```powershell
python md_unordered_list_to_xlsx.py "D:\Documents\功能清单.md" -o "D:\Documents\功能清单.xlsx"
```

## 转换示例

输入 Markdown：

```markdown
# 产品功能清单

- 用户管理
  - 账号管理
    - 创建账号
    - 禁用账号
  - 权限管理
    - 分配角色
- 报表管理
  - 导出报表
```

输出结构：

| 根节点 | 一级 | 二级 | 三级 |
| --- | --- | --- | --- |
| 产品功能清单 | 用户管理 | 账号管理 | 创建账号 |
| 〃 | 〃 | 〃 | 禁用账号 |
| 〃 | 〃 | 权限管理 | 分配角色 |
| 〃 | 报表管理 | 导出报表 | |

表格中的 `〃` 仅用于 README 示意；实际 Excel 中对应单元格会被纵向合并。

## 转换规则

1. 第一个一级标题作为根节点；没有一级标题时，直接从顶层列表开始。
2. 每个缩进层级对应一列。
3. 每条根节点到叶子节点的路径对应一行。
4. 父节点跨越多个叶子行时，纵向合并对应单元格。
5. 非列表段落、空行和其他级别的标题会被忽略。

## 注意事项

- 当前仅处理无序列表，不处理 `1.` 形式的有序列表。
- 合并单元格较多时，Excel 的筛选、排序和批量粘贴操作会受到限制，这是 Excel 合并单元格本身的行为。
- 工具不会修改原始 Markdown 文件。

## License

[MIT License](LICENSE)
