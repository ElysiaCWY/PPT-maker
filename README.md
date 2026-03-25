# PPT制作助手（MVP）

一个本地可视化工具：基于现有PPT模板中的占位符，快速生成风格一致的新PPT。

适用于案例介绍、项目汇报、客户方案、标准化交付材料等需要批量复用 PPT 模板的场景。

## 1. 功能

- 上传已有模板 `.pptx`
- 自动扫描文本占位符和图片占位符
- 支持上传 `.txt/.md/.docx` 文案文件并自动识别
- 支持自然段文案自动映射（无需严格 `key: value`）
- 支持粘贴 `key: value` 文本快速回填字段
- 填写文本、上传图片后一键生成并下载

## 2. 使用流程

1. 准备一个已有版式的 `.pptx` 模板。
2. 在模板文本框中放入文本占位符，例如 `{{project_name}}`。
3. 如需替换图片，在图片区域额外放一个文本框，并写入图片占位符，例如 `{{image:logo}}`。
4. 启动网页版或桌面版程序，加载模板。
5. 粘贴文案或导入 `.txt/.md/.docx` 文案文件。
6. 检查自动映射结果，必要时手动调整字段内容。
7. 上传图片并生成新的 PPT 文件。

## 3. 占位符规范

- 文本占位符：`{{project_name}}`
- 图片占位符：`{{image:hero_photo}}`

建议模板中每个文本框只放一个占位符，减少格式被重排的风险。

### 占位符说明

- 文案字段名 `project_name` 对应 PPT 中的文本占位符 `{{project_name}}`
- 文案字段名 `project_background` 对应 PPT 中的文本占位符 `{{project_background}}`
- 图片字段名 `logo` 对应 PPT 中的图片占位符 `{{image:logo}}`
- 系统会将导入文案中的字段名标准化为小写下划线形式，请让文案字段名与占位符中的字段名保持一致
- 图片占位符中的 `image:` 前缀是必须的，文本占位符不需要这个前缀

### 推荐标准占位符清单（案例汇报版）

文本字段（直接写在文本框中）：

- `{{project_name}}`：项目名称
- `{{project_background}}`：项目背景
- `{{project_challenge}}`：项目挑战
- `{{project_type}}`：合作项目类型
- `{{solution}}`：解决方案
- `{{result}}`：项目成果

图片字段（在图片区域放文本框作为占位符）：

- `{{image:logo}}`：客户logo


对应输入示例：

```text
project_name: 龙湖物业服务集团岗位外包案例
project_background: 龙湖物业服务集团成立于1997年，业务覆盖多个城市区域。
project_challenge: 业务前期人员流动性大，人事事务性工作紧迫，且用工合规要求高。
solution: 承接员工关系流程，优化入离职、社保公积金及员工服务流程。
service_cities: 成都、重庆、云南、贵州、东北三省、福建
owner: 运营管理部
partner: 某某人力资源服务有限公司
date: 2026-03-25
```

## 4. 启动

### 4.1 网页版

```bash
pip install -r requirements.txt
streamlit run app.py
```

### 4.2 桌面版

```bash
pip install -r requirements-desktop.txt
python desktop_app.py
```

## 5. 输入文案格式（示例）

```text
project_name: 2026年度市场计划
summary: 核心策略是稳增长与提效率
owner: 运营管理部
```

字段名会标准化为小写下划线形式，请与占位符保持一致。

也可以在界面中上传文案文件：

- `.txt` / `.md`：按编码解析为文本
- `.docx`：提取段落文本后按同样规则识别

识别后会自动填入文本框，你可以继续手动修改。

当内容不是 `key: value` 格式时，系统会自动进入“自然段识别模式”，按字段关键词和模板字段顺序进行映射。

## 6. 项目结构

```text
.
├─ app.py                     # Streamlit 网页入口
├─ desktop_app.py             # PySide6 桌面版入口
├─ build_desktop_exe.cmd      # Windows 打包脚本
├─ requirements.txt           # 网页版依赖
├─ requirements-desktop.txt   # 桌面版依赖
└─ src/
	├─ content_parser.py       # 文案解析与字段推断
	└─ ppt_builder.py          # PPT 占位符扫描与渲染
```

## 7. 已知限制（MVP）

- 当前仅支持按占位符替换，不做复杂自动分页
- 文本替换会更新文本框内容，复杂局部富文本样式可能被简化
- 图片替换要求占位符文本框内容为完整的 `{{image:xxx}}`

## 8. 桌面应用与 EXE 打包（Windows）

如果你不希望通过浏览器使用，可使用原生桌面应用：`desktop_app.py`。

### 6.1 运行桌面版

在 CMD 中执行：

```cmd
cd /d C:\Users\admin\Desktop\PPT制作助手
pip install -r requirements-desktop.txt
python desktop_app.py
```

### 6.2 打包为 EXE

在 CMD 中执行：

```cmd
cd /d C:\Users\admin\Desktop\PPT制作助手
build_desktop_exe.cmd
```

打包完成后，程序位于：

`dist\PPT制作助手桌面版\PPT制作助手桌面版.exe`

分发时请复制整个 `dist\PPT制作助手桌面版` 文件夹，而不是只复制 `.exe` 文件。
