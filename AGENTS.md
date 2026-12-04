# 温升上位机项目协作说明

## 项目目标

更新迭代温升上位机软件需求。以现有温升报告生成器 v4.1.1 为起点，按确认的需求修改和验收。

## 技术栈

- 沿用 Windows 64 位 Python 3.12 和 PyQt5。启动入口为 `thermal_gui.py`。
- 沿用 `openpyxl` 和 `pywin32`，按现有实现处理工作簿并调用本机 Excel 或 WPS。保留 `Pillow` 和 `cryptography`，供现有图片处理与授权功能使用。
- 测试沿用 Python 标准库 `unittest`。需要打包时，沿用 PyInstaller 和现有 `.spec` 文件。

## 硬性约束

1. 先看现有代码再改。
2. 只改当前任务相关文件，不顺手重构无关代码。
3. 未经同意不新增依赖。
4. 改完必须跑测试或检查。
5. 需求有歧义时，先向用户提问，明确后再动手。

## 开发约定

- 用户确认 `PLAN.md` 后才开始业务开发。
- 涉及前端界面开发时，先从 [awesome-design-md](https://github.com/VoltAgent/awesome-design-md) 选取并阅读适合项目的 `DESIGN.md`，再按选定规范实现界面。
