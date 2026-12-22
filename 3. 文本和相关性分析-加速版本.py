'''
@Project ：PycharmProjects
@File    ：词频分析_Pro_v6_Ordered_Logger.py
@Optimization: 
1. 强制顺序：任务按年份和文件名升序排列，并按序返回结果。
2. 智能进度条：增加处理速度 (Files/s) 和预估剩余时间 (ETA)。
3. 健壮性：保留非法字符过滤，防止导出 Excel 报错。
'''
import argparse
from pathlib import Path
import os
import re
import jieba
import openpyxl
import bisect
import time
from multiprocessing import Pool, cpu_count, freeze_support

# ================= 配置区 =================
start_year = "2009"
end_year = "2025"
steps = [5, 10, 15, 20]
base_dir = Path(__file__).resolve().parent
work_path = base_dir / "reports"
result_name = f"贸易不确定性第二组1223_{start_year}-{end_year}_有序进度版.xlsx"

# 分割线常量
DIVIDER = "～～～～～～～～～～"

keywordsGroup = [
   [ "非关税", "技术壁垒", "绿色壁垒", "原产地规则", "进口限制",
    "出口限制", "进口配额", "出口配额", "进口许可", "出口许可",
    "进口禁令", "出口禁令", "通关限制", "反倾销", "反补贴",
    "双反调查", "双反措施", "贸易救济", "贸易保障", "特保调查",
    "反规避", "301调查", "232调查", "337调查", "进口管制",
    "出口管制", "进口管控", "出口管控", "禁运", "贸易禁令",
    "贸易制裁", "贸易封锁", "实体清单", "进口补贴", "出口补贴",
    "出口退税", "出口信贷", "海关监管", "通关政策", "海关政策",
    "CBAM", "付汇限制", "收汇限制", "购汇限制"
    "外汇管制", "外汇控制", "外汇限制", "外汇配额", "汇率管制",
    "汇率控制", "多重汇率", "差别汇率", "购汇限制", "付汇限制",
    "结汇限制", "收汇限制", "跨境支付限制", "跨境结算限制",
    "金融制裁", "金融封锁", "金融战", "货币战", "科技战",
    "技术封锁", "技术制裁", "科技制裁", "科技封锁", "技术脱钩",
    "科技脱钩", "经济制裁", "经济封锁", "出口奖励", "技术壁垒",




],
[
     # 1. 变化性及多变性
    "突变", "多变", "变数", "变幻", "无常", "限制","管制","控制","制裁","封锁","壁垒","脱钩","脱离","脱节","脱轨","脱落","脱离","脱身",
    "瞬息万变", "变化莫测", "频繁变化", "不断变化",
    "变化频繁", "剧烈变化", "反复变化", "频繁调整",
    "频繁变动", "剧烈变动", "反复变动",

    # 2. 波动性及不稳定性
    "波动", "动荡", "振荡", "震荡", "不稳",

    # 3. 不确定性及不可预测性
    "不确定", "未知", "不明确", "不明朗", "未明朗",
    "尚未确定", "尚无定论", "有待明确", "有待确定",
    "尚待明确", "不可预测", "不可预料", "不可预期",
    "不可预见", "难以预测", "难以预料", "难以预期",
    "难以确定", "难以预见", "难以捉摸", "难以判断",
    "难以预计", "难以估计", "难以评估", "难以把握",
    "难以估量", "无法预测", "无法预料", "无法预期",
    "无法确定", "无法预见", "无法判断", "无法预计",
    "无法估计", "无法评估", "无法把握", "无法估量",
    "很难预测", "很难预料", "很难预期", "很难确定",
    "很难判断", "很难预见", "难料",

    # 4. 不可控性及难以保障
    "不可控", "很难保障", "很难保证", "难以保障",
    "难以保证", "难以控制", "无法保障", "无法保证",
    "无法控制", "无法得到保证", "无法得到保障",
    "很难得到保证", "很难得到保障",
    "难以得到保证", "难以得到保障",

    # 5. 风险性及潜在威胁
    "风险", "危机", "隐患", "威胁", "危险"
]
]


# ================= 工具函数 =================

def clean_excel_text(text):
    """移除Excel不允许的控制字符，防止导出报错"""
    if not isinstance(text, str):
        return text
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)

def format_time(seconds):
    """将秒数转化为 H:M:S 格式"""
    m, s = divmod(int(seconds), 60)
    h, m = divmod(m, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"

# ================= 逻辑处理区 =================

def check_chain_recursive(group_idx, current_min, current_max, step, all_groups_indices):
    if group_idx >= len(all_groups_indices):
        return True, current_min, current_max
    target_indices = all_groups_indices[group_idx]
    if not target_indices: return False, None, None
    search_min, search_max = current_min - step, current_max + step
    start_pos = bisect.bisect_left(target_indices, search_min)
    for i in range(start_pos, len(target_indices)):
        idx = target_indices[i]
        if idx > search_max: break
        res, f_min, f_max = check_chain_recursive(group_idx + 1, min(current_min, idx), max(current_max, idx), step, all_groups_indices)
        if res: return True, f_min, f_max
    return False, None, None

def process_single_file(file_info):
    root, filename, year, keywordsGroup_local = file_info
    full_path = os.path.join(root, filename)
    result = {'status': 'success', 'filename': filename, 'year': year, 'stock_code': '', 'company_name': '', 
              'total_words': 0, 'keywordsgroup_counts': [], 'related_words_counts': [], 'keywordsgroup_item': [], 'full_text_steps': []}
    try:
        match = re.match(r'^(\d{6})_(.*?)_(\d{4})\.txt$', filename)
        if match: 
            result['stock_code'] = match.group(1)
            result['company_name'] = clean_excel_text(match.group(2))
        with open(full_path, 'r', encoding='utf-8') as f: content = f.read()
        for group in keywordsGroup_local:
            for kw in group: jieba.add_word(kw)
        raw_words = list(jieba.cut(content))
        indexed_words = [(i, w) for i, w in enumerate(raw_words) if w.strip()]
        result['total_words'] = len(indexed_words)
        words_dict = {}
        for pos_idx, (raw_pos, word) in enumerate(indexed_words):
            if word not in words_dict: words_dict[word] = []
            words_dict[word].append(pos_idx)
        kg_indices = [[] for _ in range(len(keywordsGroup_local))]
        kg_counts = [0] * len(keywordsGroup_local)
        kg_items = [set() for _ in range(len(keywordsGroup_local))]
        for j, group in enumerate(keywordsGroup_local):
            for kw in group:
                if kw in words_dict:
                    matches = words_dict[kw]
                    kg_counts[j] += len(matches)
                    kg_indices[j].extend(matches)
                    kg_items[j].add(kw)
            kg_indices[j].sort()
        rel_counts, step_texts = [], []
        for step in steps:
            unique_snippets = set()
            if len(kg_indices) >= 2:
                for b_idx in kg_indices[0]:
                    found, f_min, f_max = check_chain_recursive(1, b_idx, b_idx, step, kg_indices)
                    if found:
                        snip = clean_excel_text("".join(raw_words[indexed_words[f_min][0] : indexed_words[f_max][0] + 1]).strip())
                        if snip: unique_snippets.add(snip)
            rel_counts.append(len(unique_snippets))
            if not unique_snippets: step_texts.append("")
            else:
                prefix = f"{DIVIDER}\n" if len(unique_snippets) > 1 else ""
                step_texts.append(prefix + f"\n{DIVIDER}\n".join(sorted(list(unique_snippets), key=len)))
        result.update({'related_words_counts': rel_counts, 'keywordsgroup_counts': kg_counts, 'keywordsgroup_item': [','.join(s) for s in kg_items], 'full_text_steps': step_texts})
    except Exception as e:
        result.update({'status': 'error', 'error_msg': str(e)})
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
    # --- 1. 任务预排序 (按年份) ---
    task_list.sort(key=lambda x: (x[2], x[1])) 
    return task_list

if __name__ == '__main__':
    freeze_support()
    parser = argparse.ArgumentParser(description="贸易不确定性年报分析")
    parser.add_argument("--limit", type=int, help="仅试跑前 N 份年报，结果单独保存")
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit 必须是正整数")
    print(f"正在扫描年报目录 {work_path}", flush=True)
    tasks = collect_files(work_path, start_year, end_year)
    if args.limit:
        tasks = tasks[:args.limit]
        result_name = f"试跑_{args.limit}份_{result_name}"
    result_name = base_dir / result_name
    if result_name.exists():
        from uuid import uuid4
        result_name = result_name.with_stem(f"{result_name.stem}_{uuid4().hex[:8]}")
    total_files = len(tasks)
    
    if total_files == 0:
        raise SystemExit(f"未找到符合条件的年报，请检查 {work_path}")

    num_cores = min(total_files, max(1, cpu_count() - 1))
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("去重关联分析")
    errors = None
    failed = 0
    headers = ['股票代码', '公司简称', '年份', '总字数'] + [f'组{j+1}词频' for j in range(len(keywordsGroup))] + \
              [f'关联Step_{s}频次' for s in steps] + [f'全文提取_Step_{s}' for s in steps] + [f'匹配明细_{j+1}' for j in range(len(keywordsGroup))]
    ws.append(headers)
    start_time = time.time()
    
    print(f"模式：多核顺序处理 | 核心数: {num_cores} | 总任务: {total_files}")
    print("-" * 80)

    # --- 2. 使用 imap 保持返回顺序 ---
    with Pool(processes=num_cores) as pool:
        for i, res in enumerate(pool.imap(process_single_file, tasks), 1):
            if res['status'] == 'error':
                if errors is None:
                    errors = wb.create_sheet("处理失败")
                    errors.append(["年份", "文件名", "原因"])
                errors.append([res['year'], res['filename'], clean_excel_text(res['error_msg'])])
                failed += 1
            else:
                ws.append([res['stock_code'], res['company_name'], res['year'], res['total_words']] + res['keywordsgroup_counts'] + res['related_words_counts'] + res['full_text_steps'] + res['keywordsgroup_item'])
            
            # --- 3. 增强版进度 Log ---
            elapsed = time.time() - start_time
            speed = i / elapsed  # 核心：计算每秒处理文件数
            eta = (total_files - i) / speed if speed > 0 else 0
            
            # 日志内容：[进度] 年份 | 当前文件名 | 计数 | 速度 | 已用时 | 剩余时 (ETA)
            log_str = (
                f"\r[{i/total_files:>6.2%}] {res['year']}年 | "
                f"{res['filename'][:20]:<20} | "
                f"{i}/{total_files} | "
                f"{speed:>5.1f} f/s | "
                f"Elapsed: {format_time(elapsed)} | "
                f"ETA: {format_time(eta)}"
            )
            print(log_str, end='', flush=True)

    print("\n" + "-" * 80)
    print("正在导出 Excel 报告...")
    
    wb.save(result_name)
    print(f"成功 {total_files-failed} 份，失败 {failed} 份，总耗时 {format_time(time.time()-start_time)}")
    if failed:
        print("请查看 Excel 中的“处理失败”工作表。")
    print(f"结果文件已生成: {result_name}")