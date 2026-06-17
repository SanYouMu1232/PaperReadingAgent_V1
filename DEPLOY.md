# Paper Reading Agent — 网页部署指南

## 方式一：Streamlit Cloud 部署（推荐，免费）

这是最简单的方式，部署后朋友直接访问网址即可使用，无需安装任何东西。

### 步骤

#### 1. 把项目上传到 GitHub

在项目根目录创建一个 Git 仓库并推送到 GitHub：

```bash
# 在项目根目录执行
git init
git add .
git commit -m "Initial commit: Paper Reading Agent"
git branch -M main
git remote add origin https://github.com/你的用户名/paper-reading-agent.git
git push -u origin main
```

> ⚠️ **重要**：推送前确保 **不要包含你的 API Key**！
> `.paper_reading_agent/deepseek_api_key.txt` 和 `.env` 文件不要提交。
> 建议创建 `.gitignore` 文件忽略这些：

```
# .gitignore
.paper_reading_agent/
.env
2.papers/_web_uploads/
3.output/
__pycache__/
*.pyc
```

#### 2. 在 Streamlit Cloud 部署

1. 打开 https://share.streamlit.io/
2. 用 GitHub 账号登录
3. 点击 "New app"
4. 选择你的 GitHub 仓库、分支（main）和主文件路径（`app.py`）
5. 点击 "Deploy!"

等待几分钟，部署完成后会得到一个类似 `https://你的应用名.streamlit.app` 的网址。

#### 3. 使用

1. 把网址分享给朋友
2. 打开网址后，粘贴自己的 DeepSeek API Key
3. 上传 PDF，点击"开始生成"
4. 生成完成后点击下载按钮保存 Word 文件

### 注意事项

- **API Key**：每个用户需要自己的 DeepSeek API Key（在 https://platform.deepseek.com/api_keys 获取）
- **Key 不持久化**：在 Streamlit Cloud 上，API Key 不会永久保存（云端文件系统是临时的），每次刷新页面后可能需要重新输入
- **免费额度**：Streamlit Cloud 免费版有一定资源限制，但对于个人使用通常足够
- **生成时间**：论文生成需要 2-5 分钟，取决于论文长度和选项

---

## 方式二：Hugging Face Spaces 部署

如果 Streamlit Cloud 不可用，也可以用 Hugging Face Spaces：

1. 打开 https://huggingface.co/spaces
2. 点击 "Create new Space"
3. 选择 "Streamlit" 作为 SDK
4. 上传项目文件（或关联 GitHub 仓库）
5. Space 会自动构建并运行

---

## 方式三：本地运行（开发者/高级用户）

如果你或朋友有 Python 环境：

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 启动
streamlit run app.py
```

然后访问 http://localhost:8501

---

## 常见问题

### Q: 生成失败，提示 API Key 错误？
A: 检查 DeepSeek API Key 是否正确，账户是否有余额：https://platform.deepseek.com/

### Q: 上传 PDF 后一直卡着不动？
A: 可能是 PDF 文件过大或网络问题。试试小一点的 PDF 文件（建议 < 20MB），刷新页面重试。

### Q: 下载按钮点了没反应？
A: 检查浏览器是否拦截了下载弹窗，或者右键点击下载按钮另存为。

### Q: 如何更新部署的版本？
A: 在本地修改代码后，推送到 GitHub（`git push`），Streamlit Cloud 会自动重新部署。如果关联了 GitHub 仓库，修改会自动触发重新部署。
