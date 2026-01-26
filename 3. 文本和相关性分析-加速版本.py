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
start_year = "2009"
end_year = "2024"
steps = [5, 10, 15, 20]
work_path = "/Users/bl/git/pdftToText/reports" 
result_name = "海外资产_关联性分析_去重版2009-2015.xlsx"

# 分割线常量
DIVIDER = "～～～～～～～～～～"

keywordsGroup = [
    [
    "美国", "欧洲", "欧盟", "德国", "英国", "越南", "印度", "俄罗斯", "韩国", "中东", "日本","各国", "所在国家", "国内外", "原产国", "发达国家", "新兴国家", "发展中国家", "金砖", "WTO", "贸易国", "出口国", "进口国", "东道国", "目的国", "开放", "RCEP", "东盟", "亚洲", "东亚", "北美","美洲", 
    "走出去", "出口", "进口", "进出口","外销","南美", "EU",  
    "境外", "全球", "国际", "外贸", "一带一路", "海外", "离岸", "近岸", "友岸", "回岸",
    "跨国", "外国", "国外", "汇率", "外汇", "外资", "美元",  "世界", "跨境", "世贸",
    "阿尔巴尼亚", "阿尔及利亚", "阿富汗", "阿根廷", "阿联酋",  "阿鲁巴",
    "阿曼", "阿塞拜疆", "埃及", "埃塞俄比亚", "爱尔兰", "爱沙尼亚", "安道尔", "安哥拉",
    "安提瓜和巴布达", "奥地利", "澳大利亚", "巴巴多斯", "巴布亚新几内亚", "巴哈马", "巴基斯坦",
    "巴拉圭", "巴勒斯坦", "巴林", "巴拿马", "巴西", "白俄罗斯", "百慕大", "保加利亚",
    "马其顿", "贝宁", "比利时", "冰岛", "波多黎各", "波黑", "波兰", "伯利兹", "博茨瓦纳",
    "不丹", "布基纳法索", "布隆迪", "朝鲜", "赤道几内亚", "丹麦", "东帝汶", "多哥",
    "多米尼加共和国", "多米尼克", "玻利维亚", "厄瓜多尔", "厄立特里亚", "法国",
    "法罗群岛", "法属波利尼西亚", "法属圭亚那", "梵蒂冈城国", "菲律宾", "斐济", "芬兰",
    "佛得角", "冈比亚", "刚果",  "哥伦比亚", "哥斯达黎加", "格林纳达",
    "格陵兰", "格鲁吉亚", "古巴", "瓜德罗普", "圭亚那", "哈萨克斯坦", "海地", "荷兰",
    "安的列斯", "黑山", "洪都拉斯", "基里巴斯", "吉布提", "吉尔吉斯斯坦", "几内亚",
    "几内亚比绍", "加拿大", "加纳", "加蓬", "柬埔寨", "捷克", "津巴布韦", "喀麦隆",
    "卡塔尔", "开曼", "科摩罗", "科特迪瓦", "科威特", "克罗地亚", "肯尼亚",
    "库克群岛", "拉脱维亚", "莱索托", "老挝", "黎巴嫩", "立陶宛", "利比里亚", "利比亚",
    "列支敦士登", "留尼汪", "卢森堡", "卢旺达", "罗马尼亚", "马达加斯加", "马尔代夫",
    "马耳他", "马拉维", "马来西亚", "马里", "马绍尔群岛", "马提尼克", "马约特",
    "毛里求斯", "毛里塔尼亚", "蒙古", "蒙特塞拉特", "孟加拉国", "秘鲁",
    "密克罗尼西亚", "缅甸", "摩尔多瓦", "摩洛哥", "摩纳哥", "莫桑比克", "墨西哥",
    "纳米比亚", "南非", "瑙鲁", "尼泊尔", "尼加拉瓜", "尼日尔", "尼日利亚", "挪威",
    "诺福克岛", "帕劳", "葡萄牙", "瑞典", "瑞士", "萨尔瓦多", "萨摩亚", "塞尔维亚",
    "塞拉利昂", "塞内加尔", "塞浦路斯", "塞舌尔", "阿拉伯","沙特",
    "斯里兰卡", "斯洛伐克", "斯洛文尼亚", "斯威士兰", "苏丹", "苏里南",
    "所罗门", "索马里", "塔吉克斯坦", "台澎金马关税区", "泰国", "坦桑尼亚",
    "汤加",  "突尼斯", "图瓦卢",
    "土耳其", "土库曼斯坦","瓦努阿图", "危地马拉",
    "委内瑞拉", "文莱", "乌干达", "乌克兰", "乌拉圭", "乌兹别克斯坦",
    "西班牙", "西撒哈拉", "希腊", "新加坡", "新喀里多尼亚", "新西兰",
    "匈牙利", "叙利亚", "牙买加", "亚美尼亚", "也门", "伊拉克", "伊朗",
    "以色列", "意大利", "印度尼西亚", "维尔京", "约旦", "赞比亚",
    "乍得", "直布罗陀", "智利", "中非"],

    [ "生产", "仓储", "办公", "门店", "运输", "材料", "半成品", "中间品", "设施","分公司", "市场", "价值", "市值", "经济", "需求", "产品", "客户", "供应", "货物", "资源", "经销", "合作", "代理", "销售",
    "OFDI", "FDI", "股权", "证券",  "物业", "厂", "房", "仓", "子公司","采购",
    "办事处", "设备", "股份", "现金", "存款", "股票", "债券", "基金",
    "贷款", "信贷", "账款", "债权", "数据",
    "劳工", "劳动力", "雇员",
    "资本", "资金", "产权", "商标", "名誉", "商誉", "品牌", "形象", "声誉",
    "不动产", "资产"],

    [ "制裁", "安全", "灾害", "合规", "合法", "法律","税","减值", "减持", "冻结", "撤离", "撤消", "注销", "撤回", "回收", "反倾销", "限制", "禁止", "低速", "不足", "不高", "冲击", "壁垒", "用工难", 
    "地缘", "战争", "冲突", "武装", "军事", "金融战","跟踪","评估","控制","分散","化为","转化","化解","应对措施","及时反馈","谈判","预警","测算","评价","降减","保障","保证","确保","保护","维护","维持","完善","健全",
    "没收", "征用", "征收", "审查",  "监管", "监查", "处罚", "罚没", "立案","案件","罚金",
    "仲裁", "诉讼", "国有化", "拒付", "强制",  "赎买", "强卖", "强买",
    "吞并", "侵占", "损失", "损害", "分割", "侵害",
    "通胀", "贬值",  "断供", "脱钩", "实体清单", "封锁", "舆情",  "罢工", "停工", "同行竞争", "激烈", "波动", "竞争压力", "竞争劣势", "竞争对手", "价格战", "摩擦", "反垄断",
    "不利", "停产", "败诉", "流失", "违约", "问题", "规避", "避险", "保护",
    "过剩",  "考验", "隐患", "依赖", "威胁", "不良", "纠纷",
    "停止", "异常", "亏损", "不善",
    "突变", "不可控", "风险","无常", "不确定", "不稳", "很难", "难以",
    "挑战", "下行", "降低", "减少", "负面", "困境", "困难", "困扰",
    "垄断", "难题", "失衡", "突发", "危机", "冲击", "低迷", "薄弱",
    "不足", "恶化", "压力", "严峻", "争端", "中断", "矛盾", "打击", "紧张",
    "缺少", "短缺", "危险", "混乱", "下降", "下滑", "减弱", "不旺", "不振"]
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
                        snippet = clean_excel_text("".join(raw_words[raw_start : raw_end + 1]).strip())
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

def clean_excel_text(text):
    """
    移除Excel不允许的控制字符
    """
    if not isinstance(text, str):
        return text
    # 过滤掉 0-31 之间的非法字符，保留换行符(\n)和回车(\r)
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)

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