# ETF持仓穿透分析系统

一个基于Streamlit的Web应用，用于分析ETF持仓的穿透情况（即：你的ETF持仓实际上持有哪些股票，各占多少比例）。

## 🎯 功能特性

- ✅ 上传ETF持仓Excel文件
- ✅ 自动抓取东方财富F10数据
- ✅ 穿透计算间接持股
- ✅ TOP 20持股展示
- ✅ 完整Excel报告下载
- ✅ 支持A股ETF和港股/QDII ETF

## 📦 安装依赖

```bash
pip install -r requirements.txt
```

## 🚀 本地运行

```bash
streamlit run app.py --server.address 0.0.0.0
```

访问：<INTERNAL_URL_REMOVED>

## 📋 Excel文件格式要求

上传的Excel文件需要满足：
- **工作表名称**: `Sheet1`
- **数据起始行**: 第5行
- **必要列** (按顺序):
  - A列: 序号
  - B列: 证券代码 (6位数字)
  - C列: 证券名称
  - D列: 持仓数量
  - F列: 成本价
  - G列: 最新价
  - N列: 最新市值 (第14列)

## 🌐 部署

### 方案1：Streamlit Cloud（免费 + 永久网址）

1. 注册GitHub账号
2. 上传本项目到GitHub仓库
3. 访问 https://share.streamlit.io
4. 连接GitHub → 选择仓库 → 部署
5. 获得永久网址：`https://xxx.streamlit.app`

### 方案2：ngrok（临时外网访问）

```bash
# 下载ngrok: https://ngrok.com/download
ngrok config add-authtoken <你的token>
ngrok http 8501
```

获得临时公网网址：`https://xxxx.ngrok-free.app`

## 📊 技术架构

- **前端**: Streamlit
- **后端**: Python (requests + openpyxl)
- **数据源**: 东方财富 F10 (fundf10.eastmoney.com)
- **输出格式**: Excel (openpyxl)

## ⚠️ 注意事项

- 货币ETF/商品ETF等无法穿透，会自动跳过
- 分析时间取决于ETF数量（通常5-10分钟）
- 需要网络连接（访问东方财富网）
- 东方财富API有频率限制，已设置0.6秒间隔

## 📁 项目结构

```
etf-penetration/
├── app.py                # Streamlit网页应用
├── core.py               # 核心分析逻辑
├── requirements.txt      # 依赖清单
├── utils/               # 工具函数（预留）
└── README.md           # 使用说明
```

## 📧 联系方式

如有问题或建议，欢迎反馈！
