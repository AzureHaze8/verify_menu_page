# verify_menu_page.py 使用说明

## 减脂餐转盘使用

减脂餐转盘是html写的，在浏览器中打开就行

![](img/Snipaste_2026-07-01_09-31-59.png)

## 准备

verify_menu_page.py这个脚本用于把 Excel 菜单同步到 `index.html`，并检查页面里的菜单数据是否正确。

安装运行环境

```powershell
pip install openpyxl
```

目录下需要有：

- `verify_menu_page.py`
- `index.html`
- 一个非临时的 `.xlsx` 菜单文件，例如 `减脂餐菜单表.xlsx`

## 运行

只检查页面数据是否和 Excel 一致：

```powershell
python verify_menu_page.py
```

从 Excel 更新 `index.html`，然后再检查：

```powershell
python verify_menu_page.py --update
```

成功时会看到：

```text
menu page verification passed
```

![](img/Snipaste_2026-07-01_09-33-19.png) 

## Excel 格式

脚本从第 2 行开始

| 列   | 内容                 |
| --- | ------------------ |
| A   | 分区：素菜区 / 荤菜区 / 主食区 |
| B   | 食材                 |
| C   | 菜品                 |
| D   | 调料                 |
| E   | 制作步骤               |

食材、菜品、调料、制作步骤都需要填写。

![](img/Snipaste_2026-07-01_09-33-48.png)

## 常见问题

- 要在 `F:\tmp\menu_test` 目录里运行，否则可能找不到文件。
- Excel 分区名必须是 `素菜区`、`荤菜区`、`主食区`。
- 如果修改了 Excel，运行 `python verify_menu_page.py --update` 同步页面。
- 如果只想确认页面没问题，运行 `python verify_menu_page.py`。
