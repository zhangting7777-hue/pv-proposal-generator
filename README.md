# ☀️ 光伏项目建议书自动生成系统

**福建鑫科新能源科技有限公司** | 输入项目参数，一键生成PPT和Word格式项目建议书

---

## 功能特点

- 📊 **实时测算** — 输入装机容量、投资单价等参数，立即显示测算结果
- 📥 **一键生成PPT** — 自动生成专业演示文稿，包含投资概览 + 25年价值展望
- 📝 **一键生成Word** — 完整投资建议书，含收益预测、节能减排、投资亮点
- 📱 **网页访问** — 团队成员通过网址随时随地使用，无需安装软件

---

## 快速部署（Streamlit Cloud，免费）

### 第一步：上传代码到 GitHub

1. 登录 [GitHub](https://github.com)（没有账号先注册）
2. 点击右上角 **+** → **New repository**
3. Repository name 填：`pv-proposal-generator`
4. 选择 **Private**（或者 Public）
5. 点击 **Create repository**

然后把本项目代码上传：

```bash
# 在本地项目文件夹中初始化 git
cd pv_proposal_web
git init
git add .
git commit -m "光伏项目建议书生成系统初始版本"

# 关联你的 GitHub 仓库（把下面的 URL 换成你刚才创建的仓库地址）
git remote add origin https://github.com/你的用户名/pv-proposal-generator.git

# 推送上去
git branch -M main
git push -u origin main
```

### 第二步：部署到 Streamlit Cloud

1. 打开 [share.streamlit.io](https://share.streamlit.io)
2. 用 GitHub 账号登录
3. 点击 **New app**
4. 选择刚上传的仓库和分支（main）
5. Main file path 填：`app/app.py`
6. 点击 **Deploy!**

等 1-2 分钟部署完成，就会得到一个网址，比如：
`https://pv-proposal-generator.streamlit.app`

把这个网址分享给团队成员，他们就能直接使用了！

---

## 本地运行

```bash
cd app
pip install -r requirements.txt
streamlit run app.py
```

然后浏览器打开 `http://localhost:8501`

---

## 参数说明

| 参数 | 说明 | 默认值 |
|------|------|-------|
| 业主企业名称 | 用于生成文件名和文档标题 | 福建XX有限公司 |
| 装机容量 | 单位 kW | 162.54 |
| 投资单价 | 单位 元/瓦 | 2.40 |
| 国网平均电价 | 单位 元/度 | 0.73 |
| 年可利用小时数 | 单位 h | 1200 |
| 消纳比例 | 0~1 | 0.95 |

---

## 计算公式

| 指标 | 公式 |
|------|------|
| 总投资（万元）| 装机容量(kW) × 单价(元/瓦) × 0.1 |
| 年发电量（万度）| 装机容量(kW) × 年可利用小时数 ÷ 10000 |
| 年收益（万元）| 年发电量 × 国网电价 × (0.55 + 0.45 × 消纳比例) |
| 首年衰减 | 2%，第2-25年每年衰减 0.3% |

**公式验证**（162.54kW / 2.4元/瓦）：
- 总价 39.0 万元 ✓
- 年发电量 19.5 万度 ✓
- 消纳95%年收益 13.9 万元 ✓
- 回本周期 2.80 年 ✓

---

## 项目结构

```
pv_proposal_web/
├── app/
│   ├── app.py          # Streamlit 网页应用（主入口）
│   └── pv_calc.py      # 核心计算模块
├── requirements.txt   # Python 依赖
└── README.md
```
