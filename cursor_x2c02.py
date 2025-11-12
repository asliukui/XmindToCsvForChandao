# -*- coding: utf-8 -*-
import xmindparser
import pandas as pd
from datetime import datetime
import os
import sys
import argparse
import re

def parse_xmind_to_excel(xmind_file, excel_file, root_filter=None):
    """将XMind文件转换为Excel格式的测试用例
    
    Args:
        xmind_file: XMind文件路径
        excel_file: 输出文件名前缀
        root_filter: 指定要解析的根目录名称，如果为None则解析所有根目录
    """
    try:
        # 解析XMind文件
        data = xmindparser.xmind_to_dict(xmind_file)
        
        # 定义列顺序
        columns = [
            "所属系统", "所属产品", "所属模块", "所属项目", "所属阶段", 
            "相关研发需求", "用例标题", "前置条件", "步骤", "预期", 
            "关键词", "优先级", "用例类型", "适用阶段", "自动化分类", "用例描述"
        ]
        
        # 模块码值映射
        module_code_map = {
            "首页": "#13975",
            "组合查询": "#13976",
            "流量流向": "#13977",
            "报告模板管理": "#13978",
            "分析报告": "#13979",
            "报告模板管理-辅助编辑器": "#13980"
        }

        # 使用列表推导式收集测试用例
        test_cases = []
        for sheet in data:
            module_name = sheet["topic"]["title"]
            
            # 如果指定了根目录过滤，且当前根目录不匹配，则跳过
            if root_filter and module_name != root_filter:
                continue
                
            if "topics" not in sheet["topic"]:
                continue
                
            for precondition_topic in sheet["topic"]["topics"]:
                precondition = precondition_topic["title"]
                
                if "topics" not in precondition_topic:
                    continue
                    
                for submodule_topic in precondition_topic["topics"]:
                    submodule = submodule_topic["title"]
                    module_code = module_code_map.get(submodule, "")
                    
                    if "topics" not in submodule_topic:
                        continue
                        
                    for case_topic in submodule_topic["topics"]:
                        # 处理优先级
                        priority = "低"
                        if "makers" in case_topic:
                            priority_map = {"1": "高", "2": "中", "3": "低"}
                            for maker in case_topic["makers"]:
                                if maker.startswith("priority-"):
                                    priority = priority_map.get(maker.split("-")[1], "低")
                                    break
                        
                        # 收集步骤和预期结果
                        steps = []
                        all_results = []
                        
                        if "topics" in case_topic:
                            for step_idx, step_topic in enumerate(case_topic["topics"], 1):
                                step = f"{step_idx}、{step_topic['title']}"
                                steps.append(step)
                                
                                if "topics" in step_topic:
                                    results = []
                                    for r in step_topic["topics"]:
                                        if r['title']:
                                            # 处理预期结果文本中的编号格式
                                            result_text = r['title']
                                            # 先处理顿号的情况
                                            result_text = re.sub(r'(\d+)、', r'\1)', result_text)
                                            # 处理点号的情况，但只处理后面不跟数字的情况
                                            result_text = re.sub(r'(\d+)\.(?!\d)', r'\1)', result_text)
                                            # 添加步骤编号
                                            results.append(f"{step_idx}、{result_text}")
                                    all_results.extend(results)
                        
                        # 如果没有步骤，使用用例标题
                        if not steps:
                            steps = [f"1、{case_topic['title']}"]
                        
                        # 构建测试用例
                        test_case = {
                            "所属系统": "支付信息统计分析系统PISAS(#314)",
                            "所属产品": "支付信息统计分析系统服务端软件(#1380)",
                            "所属模块": f"/{module_name}/{submodule}({module_code})",
                            "所属项目": "2024年支付信息统计分析系统优化改造项目(#22854)",
                            "所属阶段": "",
                            "相关研发需求": "",
                            "用例标题": case_topic["title"],
                            "前置条件": precondition,
                            "步骤": "\n".join(steps),
                            "预期": "\n".join(all_results),
                            "关键词": precondition,
                            "优先级": priority,
                            "用例类型": "功能测试",
                            "适用阶段": "迭代测试",
                            "自动化分类": "",
                            "用例描述": ""
                        }
                        test_cases.append(test_case)

        # 创建DataFrame
        df = pd.DataFrame(test_cases, columns=columns)
        
        # 生成输出文件名
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), 
                                 f"{excel_file}_{timestamp}.xlsx")
        
        # 分sheet保存
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            for i in range(0, len(df), 50):
                sheet_name = f"Sheet{i//50 + 1}"
                df.iloc[i:i+50].to_excel(writer, sheet_name=sheet_name, index=False)
        
        print(f"测试用例已成功保存到: {output_file}")
        print(f"共生成 {(len(df)-1)//50 + 1} 个sheet页，每页最多 50 条数据")
        
        # 打印预览
        print("\n生成的测试用例预览:")
        print("所属模块\t用例标题\t优先级\t步骤数")
        print("-" * 60)
        for _, row in df.iterrows():
            steps_count = row['步骤'].count('\n') + 1 if row['步骤'] else 0
            print(f"{row['所属模块']}\t{row['用例标题']}\t{row['优先级']}\t{steps_count}")

    except Exception as e:
        print(f"处理数据时出错: {str(e)}")
        raise

def main():
    try:
        # 创建命令行参数解析器
        parser = argparse.ArgumentParser(description='将XMind文件转换为测试用例CSV文件')
        
        # 获取脚本所在目录
        script_dir = os.path.dirname(os.path.abspath(__file__))
        default_file = os.path.join(script_dir, "支付信息统计分析系统-系统管理平台-分析平台-测试要点.xmind")
        
        parser.add_argument('input_file', nargs='?', default=default_file,
                          help='输入的XMind文件路径 (默认: 支付信息统计分析系统-系统管理平台-分析平台-测试要点.xmind)')
        parser.add_argument('-o', '--output', default="禅道测试用例导入模板",
                          help='输出文件名前缀 (默认: 禅道测试用例导入模板)')
        parser.add_argument('-r', '--root', default="信息分析平台",
                          help='指定要解析的根目录名称 (默认: 信息分析平台)')
        
        # 解析命令行参数
        args = parser.parse_args()
        
        # 检查输入文件是否存在
        if not os.path.exists(args.input_file):
            print(f"错误：找不到文件 {args.input_file}")
            return
            
        # 处理XMind文件并生成Excel
        parse_xmind_to_excel(args.input_file, args.output, args.root)
        
    except Exception as e:
        print(f"程序执行出错: {str(e)}")

if __name__ == "__main__":
    main()
