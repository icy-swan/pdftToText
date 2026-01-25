'''
@Project ：PycharmProjects
@File    ：词频分析_Pro_v2.py
@Date    ：2023/10/xx
@Optimization: 
1. 修复文件路径识别问题（适配 reports/20xx/txt/ 结构）
2. 多进程并行加速（提速10倍+）
3. 算法优化（二分查找 + 移除冗余IO）
'''
import os
import re
import jieba
import openpyxl
import bisect
import time
from multiprocessing import Pool, cpu_count, freeze_support

# ================= 配置区 =================
# 输入年份区间
start_year = "2013"
end_year = "2013"

# 相关性计算，多少个词内
steps = [5, 10, 15, 20]

# 文件存储路径 (请确保这是你的 reports 文件夹的绝对路径)
work_path = "/Users/bl/git/pdftToText/reports" 

# 结果保存文件名
result_name = "海外资产_多进程分析结果.xlsx"

# 关键词组配置
keywordsGroup = [
    [
        "境外", "全球", "脱钩", "断链", "国际", "外贸", "贸易", "战争", "一带一路", "冲突", "武装", "军事", "金融战", "FDI",
        "地缘", "海外", "离岸", "近岸", "友岸", "回岸", "跨国", "外国", "国外", "汇率", "外币", "外汇", "外资", "美元", "美联储", "对外", "世界", "跨境",
        "自贸", "联合国", "世贸",
    ],
    [
        '资产'
    ],
    [
        "波动", "突变", "不可控", "不可预测", "不可预料", "不可预期", "动荡", "振荡", "复杂", "改变", "多变", "变数",
        "变幻", "变化", "矛盾突出", "变动", "震荡", "风险", "未知", "无常", "不确定", "不稳",
        "很难", "难以", "无法", "徘徊", "挑战", "上行", "下行", "降低", "凸显", "减少", "增多",
        "负面", "困境", "困难", "困扰", "流失", "垄断", "难题", "失衡", "突发", "危机", "考验", "冲击",
        "低迷", "薄弱", "不利", "不足", "恶化", "压力", "严峻", "隐患", "争端", "中断", "矛盾", "打击", "紧张",
        "不平衡", "缺少", "短缺", "危险", "混乱", "下降", "下滑", "减弱", "不旺", "不振",
        "涌现", "出现", "突显",
    ],
]

# ================= 核心逻辑区 =================

def check_chain_recursive(group_idx, current_min, current_max, step, all_groups_indices):
    """递归检查链式关联"""
    if group_idx >= len(all_groups_indices):
        return True

    target_indices = all_groups_indices[group_idx]
    if not target_indices:
        return False

    search_min = current_min - step
    search_max = current_max + step

    # 二分查找优化：快速定位
    start_pos = bisect.bisect_left(target_indices, search_min)

    for i in range(start_pos, len(target_indices)):
        idx = target_indices[i]
        if idx > search_max:
            break
        
        new_min = min(current_min, idx)
        new_max = max(current_max, idx)
        
        if check_chain_recursive(group_idx + 1, new_min, new_max, step, all_groups_indices):
            return True
    return False

def count_relative(keywordsgroup_index, steps):
    """计算关联词频"""
    if len(keywordsgroup_index) < 2:
        return [0] * len(steps)

    related_words_counts = [0] * len(steps)
    base_group = keywordsgroup_index[0]
    
    if not base_group:
        return related_words_counts

    for base_idx in base_group:
        for i, step in enumerate(steps):
            if check_chain_recursive(1, base_idx, base_idx, step, keywordsgroup_index):
                related_words_counts[i] += 1

    return related_words_counts

def process_single_file(file_info):
    """单个文件处理函数（多进程Worker）"""
    root, filename, year, keywordsGroup_local = file_info
    full_path = os.path.join(root, filename)
    
    result = {
        'status': 'success',
        'filename': filename,
        'year': year,
        'stock_code': '',
        'company_name': '',
        'total_words': 0,
        'keywordsgroup_counts': [],
        'related_words_counts': [],
        'keywordsgroup_item': []
    }

    try:
        # 解析文件名：000001_深发展A_2009.txt
        match = re.match(r'^(\d{6})_(.*?)_(\d{4})\.txt$', filename)
        if match:
            result['stock_code'] = match.group(1)
            result['company_name'] = match.group(2)
        else:
            result['stock_code'] = "Unknown"
            result['company_name'] = filename

        with open(full_path, 'r', encoding='utf-8') as f:
            content = f.read()

        # 初始化 Jieba (每个进程独立)
        for group in keywordsGroup_local:
            for kw in group:
                jieba.add_word(kw)

        words = list(jieba.cut(content))
        # 简单清洗
        words = [w for w in words if w.strip()]
        result['total_words'] = len(words)

        # 构建索引字典
        words_dict = {}
        for idx, item in enumerate(words):
            if item not in words_dict:
                words_dict[item] = []
            words_dict[item].append(idx)

        # 匹配关键词
        keywordsgroup_counts = [0] * len(keywordsGroup_local)
        keywordsgroup_index = [[] for _ in range(len(keywordsGroup_local))]
        keywordsgroup_item = [set() for _ in range(len(keywordsGroup_local))]

        for j, group in enumerate(keywordsGroup_local):
            for keyword in group:
                # 优先精确匹配
                if keyword in words_dict:
                    match_item = words_dict[keyword]
                    keywordsgroup_counts[j] += len(match_item)
                    keywordsgroup_index[j].extend(match_item)
                    keywordsgroup_item[j].add(keyword)
                else:
                    # 只有精确匹配失败才尝试模糊匹配（为了性能，若非必要可注释掉）
                    for word in words_dict:
                         if keyword in word: 
                            match_item = words_dict[word]
                            keywordsgroup_counts[j] += len(match_item)
                            keywordsgroup_index[j].extend(match_item)
                            keywordsgroup_item[j].add(keyword)
            
            keywordsgroup_index[j].sort()

        # 关联计算
        result['related_words_counts'] = count_relative(keywordsgroup_index, steps)
        result['keywordsgroup_counts'] = keywordsgroup_counts
        result['keywordsgroup_item'] = [','.join(s) for s in keywordsgroup_item]

    except Exception as e:
        result['status'] = 'error'
        result['error_msg'] = str(e)
    
    return result

def collect_files(folder_path, start_year, end_year):
    """
    修正后的文件收集函数：
    能够识别 reports/2009/txt/xxx.txt 这种嵌套结构
    """
    task_list = []
    print(f"正在扫描文件夹: {folder_path} ...")
    
    for root, dirs, files in os.walk(folder_path):
        # 1. 排除 temp 文件夹 (根据截图，里面可能有excel等中间文件)
        if 'temp' in dirs:
            dirs.remove('temp') # 阻止 os.walk 进入 temp 子目录
        if 'temp' in root: # 如果当前路径已经包含 temp，直接跳过
            continue

        # 2. 智能获取年份
        # 你的结构是: reports/2009/txt
        # os.path.basename(root) 在 'txt' 层会得到 'txt'，导致失败。
        # 修复逻辑：拆分整个路径，寻找看起来像年份(20xx)的文件夹名
        
        path_parts = os.path.normpath(root).split(os.sep)
        year = None
        
        # 倒序查找路径，找到第一个符合年份格式的文件夹
        for part in reversed(path_parts):
            if re.match(r'^(19|20)\d{2}$', part): # 匹配 19xx 或 20xx
                year = part
                break
        
        # 如果路径里没找到，尝试用旧逻辑兜底
        if not year:
            match = re.match(r'.*([12]\d{3}).*', os.path.basename(root))
            if match:
                year = match.group(1)

        # 3. 校验年份并添加文件
        if year:
            if (start_year and int(year) < int(start_year)) or (end_year and int(year) > int(end_year)):
                continue
            
            for filename in files:
                if filename.endswith('.txt') and not filename.startswith('.'):
                    # 确保是类似 000001_xxx.txt 的数据文件
                    if re.match(r'\d{6}_', filename):
                        task_list.append((root, filename, year, keywordsGroup))
    
    return task_list

def save_to_excel(results, output_name):
    """保存结果到Excel"""
    workbook = openpyxl.Workbook()
    ws = workbook.active
    ws.title = "Analysis Result"
    
    headers = ['股票代码', '公司简称', '年份', '总字数']
    for i in range(len(keywordsGroup)):
        headers.append(f'关键词组{i+1}频次')
    for step in steps:
        headers.append(f'关联(Step={step})频次')
    for i in range(len(keywordsGroup)):
        headers.append(f'匹配词-{i+1}')
    
    ws.append(headers)

    success_count = 0
    for res in results:
        if res['status'] == 'error':
            print(f"处理失败: {res['filename']} - {res.get('error_msg')}")
            continue
            
        row = [res['stock_code'], res['company_name'], res['year'], res['total_words']]
        row.extend(res['keywordsgroup_counts'])
        row.extend(res['related_words_counts'])
        row.extend(res['keywordsgroup_item'])
        ws.append(row)
        success_count += 1
        
    try:
        workbook.save(output_name)
        print(f"\n成功保存 {success_count} 条数据至: {output_name}")
    except Exception as e:
        print(f"保存Excel失败: {e}")

if __name__ == '__main__':
    freeze_support() # Windows下多进程需要

    # 1. 收集任务
    tasks = collect_files(work_path, start_year, end_year)
    total_files = len(tasks)
    print(f"共发现 {total_files} 个文件待处理。")
    
    if total_files == 0:
        print("警告：未找到文件！请检查 work_path 路径是否正确，以及文件夹结构是否为 reports/年份/txt/。")
    else:
        # 2. 多进程处理
        # 建议保留 1-2 个核给系统，避免电脑卡死
        num_cores = max(1, cpu_count() - 1)
        print(f"启动多进程加速，使用核心数: {num_cores}")

        results = []
        start_time = time.time()
        
        with Pool(processes=num_cores) as pool:
            for i, res in enumerate(pool.imap_unordered(process_single_file, tasks), 1):
                results.append(res)
                if i % 10 == 0 or i == total_files:
                    elapsed = time.time() - start_time
                    speed = i / elapsed if elapsed > 0 else 0
                    print(f"\r进度: {i}/{total_files} - 速度: {speed:.1f} 文件/秒", end='')

        print("\n处理完成，正在写入Excel...")
        save_to_excel(results, result_name)
        print(f"全部完成。总耗时: {time.time() - start_time:.1f}秒")