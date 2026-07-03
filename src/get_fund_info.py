"""
基金止盈止损告警工具

用法: python fund/get_fund_info.py <输入Excel文件路径>

输入 Excel 包含列: 基金代码、基金名字、止盈阈值百分比、止损阈值百分比、成本净值、最高净值、最高净值日期、最高收益率
输出 Excel 与输入同目录，文件名: fund_info_YYYYMMDD.xlsx
"""

import sys
import os
from datetime import datetime

import efinance as ef
import pandas as pd
from openpyxl import load_workbook

# 配置常量
HISTORY_DAYS = 30  # 获取的历史数据天数


def format_date(date_value):
    """统一日期格式为 YYYY-MM-DD"""
    if pd.isna(date_value):
        return ''

    # 如果是 Timestamp 或 datetime 对象
    if isinstance(date_value, (pd.Timestamp, datetime)):
        return date_value.strftime('%Y-%m-%d')

    # 如果是字符串，尝试解析并标准化
    date_str = str(date_value).strip()
    try:
        # 尝试解析常见日期格式
        parsed = pd.to_datetime(date_str)
        return parsed.strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        # 如果解析失败，返回原始字符串
        return date_str


def load_input(filepath):
    """读取输入 Excel 文件"""
    if not os.path.isfile(filepath):
        print(f"错误: 文件不存在 - {filepath}")
        sys.exit(1)

    df = pd.read_excel(filepath, dtype={'基金代码': str})
    required_cols = ['基金代码', '基金名字', '止盈阈值百分比', '止损阈值百分比', '成本净值', '最高净值', '最高净值日期', '最高收益率']
    for col in required_cols:
        if col not in df.columns:
            print(f"错误: 输入文件缺少列 - {col}")
            sys.exit(1)
    return df


def fetch_latest_navs(fund_codes):
    """批量获取基金最新净值，返回 {基金代码: (最新日期, 最新净值, 30交易日的最高净值，30交易日的最高净值日期)}"""
    result = {}
    if not fund_codes:
        return result
    try:
        history_dict = ef.fund.get_quote_history_multi(fund_codes, pz=30)
    except Exception as e:
        print(f"错误: 获取基金净值失败 - {e}")
        sys.exit(1)

    for code, df in history_dict.items():
        if df is None or df.empty:
            print(f"警告: 基金 {code} 未获取到净值数据，已跳过")
            continue
        latest_date = format_date(df.iloc[0]['日期'])
        latest_nav = float(df.iloc[0]['单位净值'])
        highest_nav = float(df['单位净值'].dropna().max())
        highest_date = format_date(df['日期'][df['单位净值'] == highest_nav].iloc[0])
        result[code] = (latest_date, latest_nav, highest_nav, highest_date)

    return result


def process_funds(input_df, latest_navs):
    """
    处理每个基金，计算止盈/止损告警，更新最高净值和最高净值日期。
    返回: (输出 DataFrame, 止盈告警列表, 止损告警列表)
    """
    output_rows = []
    take_profit_alerts = []
    stop_loss_alerts = []

    for _, row in input_df.iterrows():
        fund_code = str(row['基金代码'])
        fund_name = row['基金名字']
        take_profit_pct = float(row['止盈阈值百分比'])
        stop_loss_pct = float(row['止损阈值百分比'])
        cost_nav = float(row['成本净值'])
        highest_nav_raw = row['最高净值']
        highest_date_raw = row['最高净值日期']
        max_profit_rate_raw = row['最高收益率']

        # 验证阈值合理性（可选，仅打印警告）
        if take_profit_pct > 0:
            print(f"提示: 基金 {fund_code} 止盈阈值为正数 ({take_profit_pct:.2%})，通常为负数表示从最高点回撤阈值，转换为负数")
            take_profit_pct = -take_profit_pct

        if stop_loss_pct > 0:
            print(f"提示: 基金 {fund_code} 止损阈值为正数 ({stop_loss_pct:.2%})，通常为负数表示亏损阈值，转换为负数")
            stop_loss_pct = -stop_loss_pct

        # 验证输入数据有效性
        if cost_nav <= 0:
            print(f"警告: 基金 {fund_code} 成本净值无效 ({cost_nav})，已跳过")
            output_rows.append({
                '基金代码': fund_code,
                '基金名字': fund_name,
                '止盈阈值百分比': take_profit_pct,
                '止损阈值百分比': stop_loss_pct,
                '成本净值': cost_nav,
                '最高净值': '' if pd.isna(highest_nav_raw) else float(highest_nav_raw),
                '最高收益率': '' if pd.isna(max_profit_rate_raw) else float(max_profit_rate_raw),
                '最高净值日期': format_date(highest_date_raw),
            })
            continue

        if fund_code not in latest_navs:
            # 未获取到净值，原样输出
            output_rows.append({
                '基金代码': fund_code,
                '基金名字': fund_name,
                '止盈阈值百分比': take_profit_pct,
                '止损阈值百分比': stop_loss_pct,
                '成本净值': cost_nav,
                '最高净值': '' if pd.isna(highest_nav_raw) else float(highest_nav_raw),
                '最高收益率': '' if pd.isna(max_profit_rate_raw) else float(max_profit_rate_raw),
                '最高净值日期': format_date(highest_date_raw),
            })
            continue

        latest_date, latest_nav, highest_nav30day, highest_date30day = latest_navs[fund_code]

        if pd.isna(highest_nav_raw):
            # 最高净值或最高净值日期为空，用30日最高值初始化
            highest_nav = highest_nav30day
            highest_date = highest_date30day
            max_profit_rate = (highest_nav - cost_nav) / cost_nav
        elif highest_nav30day > float(highest_nav_raw):
            # 如果30日内的最高值更高，则更新
            highest_nav = highest_nav30day
            highest_date = highest_date30day
            max_profit_rate = (highest_nav - cost_nav) / cost_nav
        else:
            highest_nav = float(highest_nav_raw)
            highest_date = format_date(highest_date_raw)
            # 最高净值未更新，优先用输入的最高收益率，为空则计算
            if not pd.isna(max_profit_rate_raw):
                max_profit_rate = float(max_profit_rate_raw)
            else:
                max_profit_rate = (highest_nav - cost_nav) / cost_nav

        # 计算盈亏率
        profit_rate = (latest_nav - cost_nav) / cost_nav

        if latest_nav > cost_nav:
            # 盈利基金
            if latest_nav >= highest_nav:
                highest_nav = latest_nav
                highest_date = latest_date
                max_profit_rate = (highest_nav - cost_nav) / cost_nav
                max_drawdown = 0
            else:
                max_drawdown = (latest_nav - highest_nav) / highest_nav

            if max_drawdown <= take_profit_pct:
                take_profit_alerts.append({
                    '基金代码': fund_code,
                    '基金名字': fund_name,
                    '盈亏': profit_rate,
                    '最高收益率': max_profit_rate,
                    '最大回撤': max_drawdown,
                    '止盈阈值百分比': take_profit_pct,
                })

        elif latest_nav < cost_nav:
            # 亏损基金
            if profit_rate <= stop_loss_pct:
                stop_loss_alerts.append({
                    '基金代码': fund_code,
                    '基金名字': fund_name,
                    '亏损': profit_rate,
                    '止损阈值百分比': stop_loss_pct,
                })

        # else: 成本净值 == 最新净值，跳过

        output_rows.append({
            '基金代码': fund_code,
            '基金名字': fund_name,
            '止盈阈值百分比': take_profit_pct,
            '止损阈值百分比': stop_loss_pct,
            '成本净值': cost_nav,
            '最高净值': highest_nav,
            '最高收益率': max_profit_rate,
            '最高净值日期': highest_date,
            '最新净值': latest_nav,
            '最新净值日期': latest_date,
            '盈亏率': profit_rate,
        })

    output_df = pd.DataFrame(output_rows, columns=[
        '基金代码', '基金名字', '止盈阈值百分比', '止损阈值百分比',
        '成本净值', '最高净值', '最高收益率', '最高净值日期', '最新净值', '最新净值日期', '盈亏率'
    ])
    return output_df, take_profit_alerts, stop_loss_alerts


def save_output(output_df, input_filepath):
    """将结果写入输出 Excel"""
    input_dir = os.path.dirname(os.path.abspath(input_filepath))
    today = datetime.now().strftime('%Y%m%d')
    output_path = os.path.join(input_dir, f'fund_info_{today}.xlsx')

    # 先写入Excel
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        output_df.to_excel(writer, index=False, sheet_name="基金信息")
    
    # 再打开文件设置格式
    wb = load_workbook(output_path)
    ws = wb['基金信息']
    pct_cols = ['最高收益率', '盈亏率']
    for col_name in pct_cols:
        col_idx = list(output_df.columns).index(col_name) + 1  # openpyxl 列从1开始
        for row in range(2, len(output_df) + 2):
            cell = ws.cell(row=row, column=col_idx)
            cell.number_format = '0.00%'
    wb.save(output_path)
    print(f"输出文件已保存: {output_path}")


def print_alerts(take_profit_alerts, stop_loss_alerts):
    """打印止盈和止损告警信息"""
    print("\n===== 止盈告警 =====")
    if take_profit_alerts:
        for alert in take_profit_alerts:
            print(f"基金代码: {alert['基金代码']}  "
                  f"基金名字: {alert['基金名字']}  "
                  f"盈利: {alert['盈亏']:.2%}  "
                  f"最高收益率: {alert['最高收益率']:.2%}  "
                  f"最大回撤: {alert['最大回撤']:.2%}  "
                  f"止盈回撤阈值: {alert['止盈阈值百分比']:.2%}")
    else:
        print("无")

    print("\n===== 止损告警 =====")
    if stop_loss_alerts:
        for alert in stop_loss_alerts:
            print(f"基金代码: {alert['基金代码']}  "
                  f"基金名字: {alert['基金名字']}  "
                  f"亏损: {alert['亏损']:.2%}  "
                  f"止损阈值百分比: {alert['止损阈值百分比']:.2%}")
    else:
        print("无")


def main():
    if len(sys.argv) < 2:
        print("用法: python fund/get_fund_info.py <输入Excel文件路径>")
        sys.exit(1)

    input_filepath = sys.argv[1]
    input_df = load_input(input_filepath)

    fund_codes = input_df['基金代码'].tolist()
    latest_navs = fetch_latest_navs(fund_codes)

    output_df, take_profit_alerts, stop_loss_alerts = process_funds(input_df, latest_navs)

    save_output(output_df, input_filepath)
    print_alerts(take_profit_alerts, stop_loss_alerts)


if __name__ == '__main__':
    main()