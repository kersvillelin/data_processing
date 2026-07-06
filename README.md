# CleanAgent: 基于 LLM Agent 的自动化数据标准化工具

### 简介

**`CleanAgent`** 是一款基于大语言模型（LLM）多智能体的数据标准化自动化工具。你只需上传需要标准化的数据表格，**`CleanAgent`** 就会自动完成数据质量分析、列类型识别和数据清洗，最终返回标准化后的整洁表格。

本项目基于 SFU 数据库实验室的学术成果，原论文 *CleanAgent: Automating Data Standardization with LLM-based Agents* 发表于 arXiv。

> **🔧 二次开发说明：** 本版本已进行以下改造：
> - 将底层 LLM 从 OpenAI GPT-4o 更换为 **DeepSeek** 大模型
> - 新增 **Excel (.xlsx/.xls)** 文件格式支持
> - 全面**中文化**用户界面与交互流程
> - 新增**数据质量分析**功能（缺失值、重复值、异常值检测）
> - 扩展列类型支持至 **9 种**（email, phone, date, country, ip_address, url, lat_long, address, text）

如果你觉得这个小项目有趣或对你有帮助，欢迎给我们点亮 :star: :star: :star:！

### 使用方法

请按以下步骤运行 **`CleanAgent`**：

```shell
git clone https://github.com/sfu-db/CleanAgent
cd CleanAgent
conda create -n cleanagent python=3.10.6
conda activate cleanagent
export DEEPSEEK_API_KEY="你的DeepSeek_API_Key"
pip install -r requirements.txt
chainlit run main.py
```

然后在浏览器中打开 `http://localhost:8000` 即可看到 **`CleanAgent`** 的 Web 界面。

### 工作流程

1. **上传文件** — 支持 CSV 或 Excel 格式的数据文件
2. **质量分析** — 系统自动生成数据质量报告（缺失值、重复行、异常值、数据类型等）
3. **提出需求** — 根据报告在聊天框中输入你的清洗偏好
4. **自动清洗** — 多智能体协作完成列类型标注与数据清洗
5. **下载结果** — 一键下载清洗后的标准化数据

### 支持的数据类型

| 类型 | 说明 |
|------|------|
| email | 邮箱地址标准化 |
| phone | 电话号码格式化（支持 E.164） |
| date | 日期时间解析与标准化 |
| country | 国家名称/代码标准化 |
| ip_address | IP 地址格式化 |
| url | URL 规范化 |
| lat_long | 经纬度坐标清洗 |
| address | 物理地址标准化 |
| text | 通用文本清洗 |

### 演示

你可以观看以下 4 分钟演示视频了解如何使用 **`CleanAgent`**：

<a href="https://youtu.be/fSYXVM6qeqM"><img src="assets/git_page.png"/></a>

### 引用

如果你认为 **`CleanAgent`** 对你的研究有帮助，请考虑引用我们的论文：

```bibtex
@article{qi2024cleanagent,
  title={CleanAgent: Automating data standardization with LLM-based agents},
  author={Qi, Danrui and Miao, Zhengjie and Wang, Jiannan},
  journal={arXiv preprint arXiv:2403.08291},
  year={2024}
}
```
