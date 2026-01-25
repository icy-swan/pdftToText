'''
@Project ：PycharmProjects
@File    ：词频分析_Pro_v4.py
@Date    ：2023/10/xx
@Optimization: 
1. 文本提取：严格以关键词开头、关键词结尾。
2. 频次去重：同一片段不再重复计数。
3. 输出美化：多行输出时增加“～～～～～～～～～～”分割。
'''
import os
import re
import jieba
import openpyxl
import bisect
import time
from multiprocessing import Pool, cpu_count, freeze_support

# ================= 配置区 =================
start_year = "2013"
end_year = "2013"
steps = [5, 10, 15, 20]
work_path = "/Users/bl/git/pdftToText/reports" 
result_name = "海外资产_关联性分析_去重版.xlsx"

# 分割线常量
DIVIDER = "～～～～～～～～～～"

keywordsGroup = [
    ["境外", "全球", "脱钩", "断链", "国际", "外贸", "贸易", "战争", "一带一路", "冲突", "武装", "军事", "金融战", "FDI", "地缘", "海外", "离岸", "近岸", "友岸", "回岸", "跨国", "外国", "国外", "汇率", "外币", "外汇", "外资", "美元", "美联储", "对外", "世界", "跨境", "自贸", "联合国", "世贸"],
    ['资产'],
    ["波动", "突变", "不可控", "不可预测", "不可预料", "不可预期", "动荡", "振荡", "复杂", "改变", "多变", "变数", "变幻", "变化", "矛盾突出", "变动", "震荡", "风险", "未知", "无常", "不确定", "不稳", "很难", "难以", "无法", "徘徊", "挑战", "上行", "下行", "降低", "凸显", "减少", "增多", "负面", "困境", "困难", "困扰", "流失", "垄断", "难题", "失衡", "突发", "危机", "考验", "冲击", "低迷", "薄弱", "不利", "不足", "恶化", "压力", "严峻", "隐患", "争端", "中断", "矛盾", "打击", "紧张", "不平衡", "缺少", "短缺", "危险", "混乱", "下降", "下滑", "减弱", "不旺", "不振", "涌现", "出现", "突显"]
]

# ================= 逻辑处理区 =================

def check_chain_recursive(group_idx, current_min, current_max, step, all_groups_indices):
    """递归检查链式关联，并返回最终覆盖的索引范围"""
    if group_idx >= len(all_groups_indices):
        return True, current_min, current_max

    target_indices = all_groups_indices[group_idx]
    if not target_indices:
        return False, None, None

    search_min = current_min - step
    search_max = current_max + step
    
    # 在目标组中寻找符合当前范围上下浮动 step 的词
    start_pos = bisect.bisect_left(target_indices, search_min)

    for i in range(start_pos, len(target_indices)):
        idx = target_indices[i]
        if idx > search_max:
            break
        
        # 只要在这个范围内，就更新总的 min 和 max
        new_min = min(current_min, idx)
        new_max = max(current_max, idx)
        
        res, final_min, final_max = check_chain_recursive(group_idx + 1, new_min, new_max, step, all_groups_indices)
        if res:
            return True, final_min, final_max
            
    return False, None, None

def process_single_file(file_info):
    root, filename, year, keywordsGroup_local = file_info
    full_path = os.path.join(root, filename)
    
    result = {
        'status': 'success', 'filename': filename, 'year': year,
        'stock_code': '', 'company_name': '', 'total_words': 0,
        'keywordsgroup_counts': [], 'related_words_counts': [],
        'keywordsgroup_item': [], 'full_text_steps': []
    }

    try:
        # 解析文件名
        match = re.match(r'^(\d{6})_(.*?)_(\d{4})\.txt$', filename)
        if match:
            result['stock_code'], result['company_name'] = match.group(1), match.group(2)

        with open(full_path, 'r', encoding='utf-8') as f:
            content = f.read()

        # 分词处理
        for group in keywordsGroup_local:
            for kw in group: jieba.add_word(kw)

        raw_words = list(jieba.cut(content))
        # indexed_words 存储：(该词在原始列表的物理位置, 词内容)
        indexed_words = [(i, w) for i, w in enumerate(raw_words) if w.strip()]
        result['total_words'] = len(indexed_words)

        # 构建位置字典
        words_dict = {}
        for pos_in_indexed, (pos_in_raw, word) in enumerate(indexed_words):
            if word not in words_dict: words_dict[word] = []
            words_dict[word].append(pos_in_indexed)

        # 1. 统计各组基础词频
        kg_indices = [[] for _ in range(len(keywordsGroup_local))]
        kg_counts = [0] * len(keywordsGroup_local)
        kg_items = [set() for _ in range(len(keywordsGroup_local))]

        for j, group in enumerate(keywordsGroup_local):
            for keyword in group:
                if keyword in words_dict:
                    matches = words_dict[keyword]
                    kg_counts[j] += len(matches)
                    kg_indices[j].extend(matches)
                    kg_items[j].add(keyword)
            kg_indices[j].sort()

        # 2. 关联性计算 (核心去重逻辑)
        related_counts = []
        step_texts = []
        
        for step in steps:
            # 使用 set 来存储片段，实现“相同内容不重复计数”
            unique_snippets = set()
            
            if len(kg_indices) >= 2:
                # 遍历基准组
                for base_idx in kg_indices[0]:
                    found, f_min, f_max = check_chain_recursive(1, base_idx, base_idx, step, kg_indices)
                    if found:
                        # 映射回原始 raw_words 的物理索引进行切片
                        raw_start = indexed_words[f_min][0]
                        raw_end = indexed_words[f_max][0]
                        # 提取：关键词开头 -> 关键词结尾
                        snippet = "".join(raw_words[raw_start : raw_end + 1]).strip()
                        # 过滤掉由于特殊字符可能导致的空字符串
                        if snippet:
                            unique_snippets.add(snippet)
            
            # 这里的计数基于去重后的片段数量
            related_counts.append(len(unique_snippets))
            
            # 格式化输出文本
            if not unique_snippets:
                step_texts.append("")
            elif len(unique_snippets) == 1:
                step_texts.append(list(unique_snippets)[0])
            else:
                # 多行时，先写分割线
                sorted_snippets = sorted(list(unique_snippets), key=len)
                text_content = f"\n{DIVIDER}\n" + f"\n{DIVIDER}\n".join(sorted_snippets)
                step_texts.append(text_content)

        result['related_words_counts'] = related_counts
        result['keywordsgroup_counts'] = kg_counts
        result['keywordsgroup_item'] = [','.join(s) for s in kg_items]
        result['full_text_steps'] = step_texts

    except Exception as e:
        result['status'] = 'error'
        result['error_msg'] = str(e)
    return result

def collect_files(folder_path, start_year, end_year):
    task_list = []
    for root, dirs, files in os.walk(folder_path):
        if 'temp' in dirs: dirs.remove('temp')
        path_parts = os.path.normpath(root).split(os.sep)
        year = next((p for p in reversed(path_parts) if re.match(r'^(19|20)\d{2}$', p)), None)
        if year and (not start_year or int(year) >= int(start_year)) and (not end_year or int(year) <= int(end_year)):
            for f in files:
                if f.endswith('.txt') and re.match(r'\d{6}_', f):
                    task_list.append((root, f, year, keywordsGroup))
    return task_list

if __name__ == '__main__':
    freeze_support()
    tasks = collect_files(work_path, start_year, end_year)
    total_files = len(tasks)
    
    if total_files == 0:
        print("未找到文件，请检查路径。")
        exit()

    num_cores = max(1, cpu_count() - 1)
    results = []
    start_time = time.time()
    
    print(f"分析启动 | 核心数: {num_cores} | 任务总数: {total_files}")
    
    with Pool(processes=num_cores) as pool:
        for i, res in enumerate(pool.imap_unordered(process_single_file, tasks), 1):
            results.append(res)
            # 运行时控制台输出优化
            percent = (i / total_files) * 100
            elapsed = time.time() - start_time
            # 格式：[进度%] 年份 | 文件名 | 已处理/总数
            print(f"\r[{percent:6.2f}%] {res['year']}年 | {res['filename'][:25]:<25} | {i}/{total_files}", end='', flush=True)

    print("\n\n正在导出 Excel 报告...")
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "去重关联分析"
    
    headers = ['股票代码', '公司简称', '年份', '总字数']
    headers += [f'组{j+1}词频' for j in range(len(keywordsGroup))]
    headers += [f'关联Step_{s}频次(去重)' for s in steps]
    headers += [f'全文提取_Step_{s}' for s in steps]
    headers += [f'匹配明细_{j+1}' for j in range(len(keywordsGroup))]
    ws.append(headers)

    for res in results:
        if res['status'] == 'error': continue
        row = [res['stock_code'], res['company_name'], res['year'], res['total_words']]
        row += res['keywordsgroup_counts']
        row += res['related_words_counts']
        row += res['full_text_steps']
        row += res['keywordsgroup_item']
        ws.append(row)
        
    wb.save(result_name)
    print(f"任务圆满完成！总用时: {time.time()-start_time:.1f}s")
    print(f"结果文件已生成: {result_name}")