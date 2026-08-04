# HKUST Enrollment Workshop

一个面向 HKUST 同学的选课 Workshop 项目。项目分为需求调查和 Workshop 网页两部分，网页可直接部署到 GitHub Pages。

## Phase 1 · Survey

调查文件：

- `HKUST_Enrollment_Workshop_Survey_Design.xlsx`：表格设计、回复结构与 Dashboard。
- `HKUST_Enrollment_Workshop_Forms_Quick_Import_v2.docx`：用于 Microsoft Forms 快速导入的问题文件。

Microsoft Forms 建议设置：

- 只有 HKUST Connect 用户可以响应。
- 记录姓名。
- 每人一个答案。
- Workshop topics 和 availability 允许多选。

## Phase 2 · Website

网站文件：

- `index.html`：页面内容与结构。
- `styles.css`：视觉设计与移动端适配。
- `app.js`：交互、准备清单和内容配置读取。
- `data/workshop-content.json`：表单链接、日期、地点与语言。

### 接上 Microsoft Forms

打开 `data/workshop-content.json`，把：

```json
"surveyUrl": "PASTE_MICROSOFT_FORMS_LINK_HERE"
```

替换为 Microsoft Forms 中“收集回复”复制出的链接。日期和地点确定后，也在同一文件修改。

### 本地预览

不要直接双击 `index.html` 测试 JSON。请在项目目录运行：

```powershell
python -m http.server 8000
```

然后打开 `http://localhost:8000`。

### GitHub Pages 发布

1. 将网页文件 commit 并 push 到 `main`。
2. 在 GitHub 仓库打开 `Settings` → `Pages`。
3. Source 选择 `Deploy from a branch`。
4. Branch 选择 `main`，目录选择 `/ (root)`，保存。

## Privacy

不要在网页公开姓名、HKUST 邮箱或可识别身份的自由回答。只展示汇总结果，以及获得明确匿名引用同意的问题。

本网页提供同学经验分享，不替代 HKUST 官方政策或 academic advisor 的正式意见。
