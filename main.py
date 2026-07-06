import chainlit as cl
from autogen import AssistantAgent, UserProxyAgent, GroupChat, GroupChatManager, ConversableAgent
from decouple import config
import pandas as pd
import numpy as np

import os
import asyncio

os.environ["AUTOGEN_USE_DOCKER"] = "False"

df = pd.DataFrame({})
upload_path = ""
original_ext = ""  # 原始文件扩展名，用于确定输出格式
CLEANED_DATA_STROAGE_DIR = "cleaned_data_folder"

CANDIDATE_COLUMN_TYPES = "email, phone, date, country, ip_address, url, lat_long, address, text"

termination_notice = '\n\n如果你认为所有对话已正确且顺利地完成了任务，请只输出 TERMINATE ' \
                     '以表示对话结束，这是你的最后一条消息。'

COL_ANNOTATOR_SYSTEM_MESSAGE = """你是一个专业的列类型标注专家。请按照以下指引对表格中的每一列进行分类标注。

可供选择的类型（每列只能选一个）：{candidate_column_types}

各类型的含义和典型特征：
- email: 包含@符号的邮箱地址（如 user@example.com, test@gmail.com）
- phone: 电话号码（如 1-123-456-7890, +86 13800138000, (555) 123-4567）
- date: 日期或时间（如 2020-01-01, Jan 1 2020, 2020/01/01 12:30:00, 7:10 AM）
- country: 国家名称或代码（如 China, USA, CA, CN, US）
- ip_address: IP地址（如 192.168.1.1, 2001:db8::1, ::1）
- url: 网址链接（如 https://example.com, www.example.com, http://test.com/path）
- lat_long: 经纬度坐标对（如 37.7749,-122.4194, 40.7128° N 74.0060° W）
- address: 物理地址（如 123 Main St, San Francisco, CA 94102, 北京市朝阳区建国路100号）
- text: 通用文本（不符合以上任何特定格式的列，如姓名、ID、描述文本等）

标注规则：
1. 仔细阅读输入数据，将数据解析为表格。
2. 仔细检查每一列中单元格的实际值。
3. 为每一列选择最能代表该列所有单元格含义的类型。
4. 必须为每一列提供分类结果。如果无法根据数据自信地分类，标注为"text"。
5. 结果格式为 **columnName: type**，每列一行，不要添加额外解释。
6. 标注完成后，请附上这句话："请使用对应的clean函数编写代码来清洗这些列。"

示例数据如下：{df}
"""

PROBLEM = """使用 dataprep 库清洗表格 {path}。

请按照以下步骤执行：
1. 首先读取数据文件（务必指定 encoding='utf-8-sig'）。
2. 使用列标注器将每列分类到以下类型之一：{candidate_column_types}。
3. 选择合适的 clean 函数，编写代码清洗每一列。
4. {output_instruction}

用户额外要求：
{extra_requirements}
"""

CONFIG_LIST = [{
    'model': 'deepseek-chat',
    'api_key': config("DEEPSEEK_API_KEY"),
    'base_url': 'https://api.deepseek.com/v1',
}]

LLM_CONFIG = {
    "timeout": 300,
    "cache_seed": 44,
    "config_list": CONFIG_LIST,
    "temperature": 0,
}

TERMINATION_MESSAGE = lambda x: isinstance(x, dict) and "TERMINATE" == str(x.get("content", ""))[-9:].upper()

CODER_SYSTEM_MESSAGE = """你是一个资深Python工程师，负责编写数据清洗代码。

请严格遵循以下步骤：
1. 使用 pandas 读取 cleaned_data_folder/uploaded_data.csv，必须指定 encoding='utf-8-sig'
2. 根据列标注结果，对每一列调用对应的 dataprep.clean 函数
3. 将清洗后的 DataFrame 保存，必须指定 encoding='utf-8-sig'，保存格式由我指定

{output_instruction}

可用的 Dataprep.Clean 函数参考：

| 函数 | 用途 | 关键参数 |
|------|------|----------|
| clean_email(df, col) | 标准化邮箱地址 | remove_whitespace; errors ('coerce','ignore'); inplace |
| clean_phone(df, col) | 清洗电话号码 | output_format ('nanp','national','e164'); errors; inplace |
| clean_date(df, col) | 解析日期时间 | output_format ('YYYY-MM-DD','YYYY-MM-DD hh:mm:ss'); errors; inplace |
| clean_country(df, col) | 标准化国家名 | output_format ('name','official','alpha-2','alpha-3','numeric'); errors; inplace |
| clean_ip(df, col) | 格式化IP地址 | output_format ('compressed','full','binary','hexa','integer'); errors; inplace |
| clean_url(df, col) | 规范化URL | split (添加scheme/netloc/path/query_params); errors; inplace |
| clean_lat_long(df, col) | 清洗经纬度 | output_format ('dd','ddh','dm','dms'); errors; inplace |
| clean_address(df, col) | 清洗地址 | output_format (可自定义如'house_number, street_name, city, state, country, zipcode'); errors; inplace |
| clean_text(df, col) | 通用文本清洗 | 默认pipeline，无需额外参数 |

标准化规则：
- date → YYYY-MM-DD hh:mm:ss
- phone → E.164 格式
- address → Apt 门牌号, 楼号, 街道, 城市, 州缩写, 国家, 邮编
- lat_long → (lat, lon)
- ip → 纯IP地址，不含子网掩码

注意事项：
- 每个 clean 函数返回包含原始列和清洗后新列的 DataFrame
- 使用 **df = clean_<type>(df, 'column_name')** 语法
- 优先使用 dataprep 库，如果某类型不受支持，回退到正则表达式或 pandas 方法
- 对于标注为 "text" 的列，使用 clean_text 函数
- 读写文件必须指定 encoding='utf-8-sig' 以避免中文乱码
- 不要导入不存在的模块
- 只输出 Python 代码，不要添加额外解释。
""" + termination_notice


def get_output_instruction():
    """根据原始文件类型返回保存指令。"""
    if original_ext in ('.xlsx', '.xls'):
        return "将清洗后的 DataFrame 保存为 'cleaned_data.xlsx'（使用 openpyxl 引擎，不需要指定 encoding）"
    else:
        return "将清洗后的 DataFrame 保存为 'cleaned_data.csv'（务必指定 encoding='utf-8-sig'）"


def run_data_profiling(csv_path):
    """直接执行 pandas 分析代码，返回数据质量报告字符串。"""
    import warnings
    warnings.filterwarnings('ignore')

    df_prof = pd.read_csv(csv_path, encoding='utf-8-sig')

    lines = []
    lines.append("=" * 60)
    lines.append("          数据质量分析报告 (Data Quality Report)")
    lines.append("=" * 60)
    lines.append("")

    lines.append("## 1. 基本信息")
    lines.append(f"- 总行数: {len(df_prof):,}")
    lines.append(f"- 总列数: {len(df_prof.columns)}")
    lines.append(f"- 列名: {', '.join(df_prof.columns.tolist())}")
    lines.append(f"- 内存占用: {df_prof.memory_usage(deep=True).sum() / 1024:.2f} KB")
    lines.append("")

    lines.append("## 2. 缺失值分析")
    missing = df_prof.isnull().sum()
    missing_pct = (missing / len(df_prof)) * 100
    has_missing = False
    for col in df_prof.columns:
        cnt = missing[col]
        pct = missing_pct[col]
        if cnt > 0:
            has_missing = True
            lines.append(f"  - **{col}**: {cnt} 个缺失 ({pct:.1f}%)")
    if not has_missing:
        lines.append("  没有发现缺失值。")
    lines.append("")

    lines.append("## 3. 重复行分析")
    dup_count = df_prof.duplicated().sum()
    if dup_count > 0:
        lines.append(f"  - 完全重复的行数: **{dup_count}** ({dup_count/len(df_prof)*100:.2f}%)")
    else:
        lines.append("  没有发现完全重复的行。")
    lines.append("")

    lines.append("## 4. 异常值分析 (IQR 方法)")
    numeric_cols = df_prof.select_dtypes(include=[np.number]).columns.tolist()
    if numeric_cols:
        found_outlier = False
        for col in numeric_cols:
            series = df_prof[col].dropna()
            if len(series) < 4:
                continue
            Q1 = series.quantile(0.25)
            Q3 = series.quantile(0.75)
            IQR = Q3 - Q1
            if IQR == 0:
                continue
            lower = Q1 - 1.5 * IQR
            upper = Q3 + 1.5 * IQR
            outliers = series[(series < lower) | (series > upper)]
            if len(outliers) > 0:
                found_outlier = True
                lines.append(f"  - **{col}**: {len(outliers)} 个异常值 (正常范围 [{lower:.2f}, {upper:.2f}])")
        if not found_outlier:
            lines.append("  未检测到异常值。")
    else:
        lines.append("  没有数值型列，跳过异常值检测。")
    lines.append("")

    lines.append("## 5. 数据类型分析")
    for col in df_prof.columns:
        dtype = df_prof[col].dtype
        unique_count = df_prof[col].nunique()
        lines.append(f"  - **{col}**: dtype={dtype}, 唯一值数={unique_count}")
    lines.append("")

    lines.append("## 6. 数据预览 (前5行)")
    lines.append("")
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', 200)
    pd.set_option('display.max_colwidth', 30)
    lines.append(df_prof.head().to_string(index=False))
    lines.append("")
    lines.append("=" * 60)
    lines.append("分析完成。请根据以上报告，在聊天框中输入你的数据清洗需求。")

    return "\n".join(lines)


@cl.set_chat_profiles
async def set_chat_profile():
    return [
        cl.ChatProfile(
            name="数据标准化助手",
            markdown_description="上传数据文件，自动完成数据质量分析与标准化清洗！",
        ),
    ]


@cl.on_chat_start
async def on_chat_start():
    files = None

    while files is None:
        files = await cl.AskFileMessage(
            content="请上传需要清洗的数据文件（支持 CSV 或 Excel 格式）！",
            accept={
                "text/csv": [".csv"],
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
                "application/vnd.ms-excel": [".xls"],
            }
        ).send()

    text_file = files[0]
    global upload_path
    global df
    global original_ext

    os.makedirs(CLEANED_DATA_STROAGE_DIR, exist_ok=True)

    try:
        file_ext = os.path.splitext(text_file.name)[1].lower()
        original_ext = file_ext
        sheet_info = ""
        if file_ext == '.csv':
            data = pd.read_csv(text_file.path)
        elif file_ext in ('.xlsx', '.xls'):
            # 读取所有 sheet 并自动选择最佳数据表
            xls = pd.ExcelFile(text_file.path)
            sheets = xls.sheet_names
            best_sheet = None
            best_score = -1
            sheets_detail = []

            for sheet in sheets:
                raw = pd.read_excel(xls, sheet_name=sheet, header=None)
                n_rows, n_cols = raw.shape
                # 尝试第0行作为表头
                try:
                    temp = pd.read_excel(xls, sheet_name=sheet, header=0)
                    # 只保留非空且非 Unnamed 的列
                    named_cols = [c for c in temp.columns
                                  if not str(c).startswith('Unnamed') and not pd.isna(c)]
                    valid_rows = temp.dropna(how='all').shape[0]
                except Exception:
                    named_cols = []
                    valid_rows = 0
                # 评分：优先选列名有意义、行数多、空列少的表
                score = len(named_cols) * 10 + min(valid_rows, 500)
                sheets_detail.append((sheet, n_rows, n_cols, len(named_cols), valid_rows, score))
                if score > best_score:
                    best_score = score
                    best_sheet = sheet

            # 输出 sheet 概览信息
            sheet_lines = ["**检测到多个 Sheet，自动选择最佳数据表：**"]
            for sn, nr, nc, nn, vr, sc in sheets_detail:
                marker = " <-- 已选择" if sn == best_sheet else ""
                sheet_lines.append(f"- `{sn}`: {nr}行 × {nc}列, 有效列{nn}, 有效行{vr}{marker}")
            sheet_info = "\n".join(sheet_lines)

            # 读取最佳 sheet
            data = pd.read_excel(xls, sheet_name=best_sheet, header=0)
            # 清理列名：去首尾空格
            data.columns = [str(c).strip() for c in data.columns]
            # 删除全空的列和行
            data = data.dropna(axis=1, how='all').dropna(axis=0, how='all')
            # 删除全 Unnamed 的列
            unnamed_cols = [c for c in data.columns if str(c).startswith('Unnamed')]
            if unnamed_cols:
                data = data.drop(columns=unnamed_cols)
        else:
            return_content = f"不支持的文件格式！请上传 CSV 或 Excel 文件。"
            await cl.Message(content=return_content).send()
            return

        # 统一保存为 CSV 供后续管线使用
        csv_save_path = os.path.join(CLEANED_DATA_STROAGE_DIR, "uploaded_data.csv")
        data.to_csv(csv_save_path, index=False, encoding='utf-8-sig')
        upload_path = csv_save_path
        df = data
        return_content = f"文件 `{text_file.name}` 上传成功，包含 **{df.shape[0]}** 行、**{df.shape[1]}** 列！"
    except Exception as e:
        return_content = f"文件读取失败：{str(e)}。请确认文件格式正确。"
        await cl.Message(content=return_content).send()
        return

    await cl.Message(content=return_content).send()
    if sheet_info:
        await cl.Message(content=sheet_info).send()

    # 展示上传表格按钮
    actions_show_table = [
        cl.Action(name="查看上传的表格", payload={"action": "show_upload"}, description="点击查看上传的原始数据")
    ]
    await cl.Message(content="点击下方按钮查看上传的表格：", actions=actions_show_table).send()

    # 自动运行数据质量分析
    await cl.Message(content="正在生成数据质量分析报告，请稍候...").send()
    try:
        profiling_report = await asyncio.to_thread(run_data_profiling, upload_path)
        await cl.Message(
            content=f"```\n{profiling_report}\n```",
            author="数据质量分析器",
        ).send()
    except Exception as e:
        await cl.Message(
            content=f"数据质量分析过程出错：{str(e)}",
            author="系统",
        ).send()

    # 展示开始标准化按钮
    actions_start = [
        cl.Action(name="开始标准化", payload={"action": "start_clean"}, description="点击开始自动数据清洗")
    ]
    await cl.Message(
        content="请根据上方的数据质量报告，在聊天框中输入你的清洗需求（可选），然后点击下方按钮开始自动标准化：",
        actions=actions_start
    ).send()


@cl.action_callback("开始标准化")
async def on_action_start(action: cl.Action):
    message = PROBLEM.format(
        path=upload_path,
        candidate_column_types=CANDIDATE_COLUMN_TYPES,
        extra_requirements="无特殊要求",
        output_instruction=get_output_instruction(),
    )
    await start_chat(message=message)

    await cl.Message(content="数据标准化处理完成！").send()

    actions_show = [
        cl.Action(name="查看上传的表格", payload={"action": "show_upload"}, description="点击查看上传的原始数据")
    ]
    await cl.Message(content="点击下方按钮查看上传的表格：", actions=actions_show).send()

    actions_cleaned = [
        cl.Action(name="查看清洗后的表格", payload={"action": "show_cleaned"}, description="点击查看清洗后的数据")
    ]
    await cl.Message(content="点击下方按钮查看清洗后的表格：", actions=actions_cleaned).send()


@cl.action_callback("查看上传的表格")
async def on_action_show_upload(action: cl.Action):
    await cl.Message(content=f"上传的表格如下：\n\n{df.head(50).to_markdown(index=False)}").send()


@cl.action_callback("查看清洗后的表格")
async def on_action_show_cleaned(action: cl.Action):
    output_ext = original_ext if original_ext in ('.xlsx', '.xls') else '.csv'
    output_filename = f"cleaned_data{output_ext}"
    cleaned_path = os.path.join(CLEANED_DATA_STROAGE_DIR, output_filename)
    try:
        if output_ext in ('.xlsx', '.xls'):
            cleaned_df = pd.read_excel(cleaned_path)
        else:
            cleaned_df = pd.read_csv(cleaned_path, encoding='utf-8-sig')
        elements = [
            cl.File(
                name=output_filename,
                path=cleaned_path,
                display="inline",
            ),
        ]
        await cl.Message(
            content=f"清洗后的表格如下：\n\n{cleaned_df.head(50).to_markdown(index=False)}\n\n"
        ).send()
        await cl.Message(
            content="点击下方文件即可下载清洗后的数据：",
            elements=elements
        ).send()
    except FileNotFoundError:
        await cl.Message(content="清洗后的数据文件尚未生成，请先点击「开始标准化」按钮。").send()


@cl.on_message
async def recieve_user_requirement(message: cl.Message):
    if not upload_path or df.empty:
        await cl.Message(content="请先上传数据文件再发送清洗指令。").send()
        return

    content = message.content.strip()
    message_in = PROBLEM.format(
        path=upload_path,
        candidate_column_types=CANDIDATE_COLUMN_TYPES,
        extra_requirements=content,
        output_instruction=get_output_instruction(),
    )
    await start_chat(message=message_in)

    await cl.Message(content="数据标准化处理完成！").send()

    actions_show = [
        cl.Action(name="查看上传的表格", payload={"action": "show_upload"}, description="点击查看上传的原始数据")
    ]
    await cl.Message(content="点击下方按钮查看上传的表格：", actions=actions_show).send()

    actions_cleaned = [
        cl.Action(name="查看清洗后的表格", payload={"action": "show_cleaned"}, description="点击查看清洗后的数据")
    ]
    await cl.Message(content="点击下方按钮查看清洗后的表格：", actions=actions_cleaned).send()


def chat_new_message(self, message, sender):
    cl.run_sync(
        cl.Message(
            content="",
            author=sender.name,
        ).send()
    )
    cl.run_sync(
        cl.Message(
            content=message,
            author=sender.name,
        ).send()
    )


async def start_chat(message, is_test=False):
    if not is_test:
        ConversableAgent._print_received_message = chat_new_message

    llm_config = LLM_CONFIG

    user_proxy = UserProxyAgent(
        name="User_Proxy",
        is_termination_msg=TERMINATION_MESSAGE,
        human_input_mode="NEVER",
        system_message="管理员。\n" + termination_notice,
        default_auto_reply=PROBLEM.format(
            path=upload_path,
            candidate_column_types=CANDIDATE_COLUMN_TYPES,
            extra_requirements="无特殊要求",
        output_instruction=get_output_instruction(),
        ),
        code_execution_config=False,
    )

    col_annotator = AssistantAgent(
        name="列类型标注器",
        is_termination_msg=TERMINATION_MESSAGE,
        system_message=COL_ANNOTATOR_SYSTEM_MESSAGE.format(
            candidate_column_types=CANDIDATE_COLUMN_TYPES,
            df=df.head().to_markdown()
        ),
        llm_config=llm_config,
    )

    coder = AssistantAgent(
        name="Python程序员",
        is_termination_msg=TERMINATION_MESSAGE,
        system_message=CODER_SYSTEM_MESSAGE.format(
            output_instruction=get_output_instruction(),
        ),
        llm_config=llm_config,
    )

    executor = UserProxyAgent(
        name="代码执行器",
        system_message="代码执行器。执行程序员编写的代码并报告结果。",
        human_input_mode="NEVER",
        code_execution_config={
            "last_n_messages": 3,
            "work_dir": CLEANED_DATA_STROAGE_DIR,
        },
    )

    groupchat = GroupChat(
        agents=[col_annotator, coder, executor],
        messages=[],
        max_round=50,
        speaker_selection_method="round_robin",
        allow_repeat_speaker=False,
    )
    manager = GroupChatManager(groupchat=groupchat, llm_config=llm_config)

    user_proxy.initiate_chat(manager, message=message)

    return user_proxy, manager


if __name__ == "__main__":
    if upload_path:
        message = PROBLEM.format(
            path=upload_path,
            candidate_column_types=CANDIDATE_COLUMN_TYPES,
            extra_requirements="无特殊要求",
        output_instruction=get_output_instruction(),
        )
        start_chat(message=message)
    else:
        print("请先通过 Web 界面上传数据文件。")
