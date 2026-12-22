'''
@Project ：PycharmProjects
@File    ：词频分析.py
@IDE     ：PyCharm
@Date    ：2023/5/30 14:34
@Updated : 2023/10/xx 支持多组关键词链式关联分析

文本和相关性分析的逻辑
1. 待抽取的词分为N个数组
2. 对年报进行分词，成为一个大数组
3. 按照N个数组内的每个词，寻找每个词出现的位置，构建N个位置数组
4. 递归遍历：先找Group1，在step范围内找Group2，更新范围后在step范围内找Group3...直到GroupN
'''
import os
import re
import jieba
import openpyxl
import bisect  # 引入二分查找模块，用于加速索引查找

# 输入年份区间
start_year = "2013"
end_year = "2013"
# 相关性计算，多少个词内
steps = [5, 10, 15, 20]
# 文件存储路径
work_path = "/Users/bl/git/pdftToText/reports"


def clean_excel_text(text):
    """
    移除Excel不允许的控制字符（ASCII 0-31中除\t\n\r外的所有字符）
    """
    if not isinstance(text, str):
        return text

    # 正则表达式：匹配所有非法控制字符
    cleaned = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)
    return cleaned


def check_chain_recursive(group_idx, current_min, current_max, step, all_groups_indices):
    """
    核心递归函数：检查是否存在满足步长条件的关键词链。
    
    :param group_idx: 当前需要查找的关键词组索引 (从1开始，因为0是基准)
    :param current_min: 当前链中已找到关键词的最小索引位置
    :param current_max: 当前链中已找到关键词的最大索引位置
    :param step: 允许的步长
    :param all_groups_indices: 所有关键词组的位置列表 [[idx1, idx2...], [idx1...], ...]
    :return: Boolean 是否找到完整链
    """
    # Base Case: 如果 group_idx 已经等于组的总数，说明所有组都找到了匹配
    if group_idx >= len(all_groups_indices):
        return True

    target_indices = all_groups_indices[group_idx]
    
    # 如果某一类关键词根本没出现过，直接返回False
    if not target_indices:
        return False

    # 确定搜索范围：当前已知范围的 [min-step, max+step]
    search_min = current_min - step
    search_max = current_max + step

    # 优化：使用二分查找(bisect_left)快速定位到第一个 >= search_min 的位置
    # 避免遍历整个 target_indices 数组，大幅提升性能
    start_pos = bisect.bisect_left(target_indices, search_min)

    # 从定位到的位置开始向后遍历
    for i in range(start_pos, len(target_indices)):
        idx = target_indices[i]
        
        # 如果当前索引已经超出了允许的最大范围，后面的肯定也不符合，直接中断
        if idx > search_max:
            break
        
        # 找到了一个符合位置条件的词
        # 更新当前的最小和最大位置范围
        new_min = min(current_min, idx)
        new_max = max(current_max, idx)
        
        # 递归去寻找下一组 (group_idx + 1)
        # 只要找到一条成功的路径，就返回 True
        if check_chain_recursive(group_idx + 1, new_min, new_max, step, all_groups_indices):
            return True
    
    # 如果遍历完范围内所有候选词都没能走通后续的链，返回 False
    return False


# 计算匹配值
def count_relative(keywordsgroup_index, steps):
    """
    计算关联性：支持N组关键词
    逻辑：idx1 -> (step) -> idx2 -> (step based on range idx1,idx2) -> idx3 ...
    """
    # 如果少于2组，无法计算关联，返回0
    if len(keywordsgroup_index) < 2:
        return [0] * len(steps)

    # 统计总相关字出现字数结果
    related_words_counts = [0] * len(steps)
    
    # 第0组作为基准组 (Anchor Group)
    base_group = keywordsgroup_index[0]
    
    # 遍历第0组的每一个出现位置
    for base_idx in base_group:
        # 针对每一个步长设定分别计算
        for i, step in enumerate(steps):
            # 调用递归函数，从第1组开始找
            # 初始的 min 和 max 都是 base_idx
            is_found = check_chain_recursive(1, base_idx, base_idx, step, keywordsgroup_index)
            
            if is_found:
                related_words_counts[i] += 1

    return related_words_counts


# 抽取关键字
def extract_keywords(keywordsGroup, root, file_origin_name):
    filename = os.path.join(root, file_origin_name)

    # 每个分类单独计数
    keywordsgroup_counts = [0] * len(keywordsGroup)
    # 记录查找到的keywords的index，保持有序，用于二分查找
    keywordsgroup_index = [[] for i in range(len(keywordsGroup))]
    # 记录查找到的keywords的key
    keywordsgroup_item = [set() for i in range(len(keywordsGroup))]

    # 统计总字数
    total_words = 0
    # 抽取后的文件的存放路径
    tempPath = os.path.join(root, f"temp")
    
    # 结果初始化
    related_words_counts = [0] * len(steps)

    try:
        with open(filename, 'r', encoding='utf-8') as f:
            content = f.read()

        # 将多个分组的关键词，全部添加到自定义词典
        for keywords in keywordsGroup:
            for keyword in keywords:
                jieba.add_word(keyword)

        # 使用jieba库进行分词
        words = jieba.cut(content)
        words = [word for word in words if word.strip()]
        # 统计总字数
        total_words = len(words)

        # 保存下分词后的数据，主要用于过程检测
        # (这部分代码保持原样，仅做缩进调整)
        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "Alice"
        worksheet.append(["分词结果"])
        
        # 1. 生产一个key与index的字典
        words_dict = {}
        try:
            for idx, item in enumerate(words):
                clean_item = clean_excel_text(item)
                if clean_item == "":
                    continue
                # 写入excel
                worksheet.append([clean_item])
                if clean_item not in words_dict:
                    words_dict[clean_item] = []
                words_dict[clean_item].append(idx)
        except Exception as e:
            print("生产字典错误", str(e))

        try:
            os.makedirs(tempPath, exist_ok=True)
            temp_file_path = f"{tempPath}/{file_origin_name}分词结果.xlsx"
            workbook.save(temp_file_path)
        except Exception as e:
            print(f"创建文件路径错误: {temp_file_path}")

        # 2. 进行遍历匹配
        for j, keywords in enumerate(keywordsGroup):
            for keyword in keywords:
                patten = rf"{keyword}"
                for word in words_dict:
                    if re.search(patten, word):
                        match_item = words_dict[word]
                        # 找到，该分类的统计数据+1
                        keywordsgroup_counts[j] = keywordsgroup_counts[j] + len(match_item)
                        # 记录该分类的index
                        keywordsgroup_index[j].extend(match_item)
                        # 记录匹配的keyword
                        keywordsgroup_item[j].add(keyword)
            
            # 关键步骤：必须对index进行排序，否则后续二分查找会出错
            keywordsgroup_index[j].sort()

        # 进行关联计算 (使用新的递归逻辑)
        related_words_counts = count_relative(keywordsgroup_index, steps)

    except FileNotFoundError:
        print(f"文件不存在: {filename}")
    except PermissionError:
        print(f"没有访问权限: {filename}")
    except Exception as e:
        print(f"从文件中获取关键词失败: {filename}", e)
        print(str(e))

    return related_words_counts, keywordsgroup_counts, total_words, keywordsgroup_item


def count_txt_files(folder_path, start_year=None, end_year=None):
    """
    统计指定文件夹及其子文件夹中符合年份要求的所有txt文件数量。
    """
    total_files = 0

    try:
        # 遍历文件夹中的所有文件和子文件夹
        for root, dirs, files in os.walk(folder_path):
            # 根据文件夹路径获取年份信息
            match = re.match(r'.*([12]\d{3}).*', os.path.basename(root))
            if match:
                year = match.group(1)
                if (start_year is not None and int(year) < int(start_year)) or (
                        end_year is not None and int(year) > int(end_year)):
                    # 如果年份不符合要求，则移除该文件夹，防止遍历其中的文件
                    dirs[:] = []
                    continue

            # 遍历当前文件夹中的所有txt文件
            for filename in files:
                if filename.endswith('.txt'):
                    total_files += 1
    except FileNotFoundError:
        print(f"文件夹不存在: {folder_path}")
    except PermissionError:
        print(f"没有访问权限: {folder_path}")
    except Exception as e:
        print(f"统计文件数量失败: {folder_path}")
        print(str(e))

    return total_files


def process_files(folder_path, keywordsGroup, start_year=None, end_year=None):
    """
    处理指定文件夹及其子文件夹中的所有txt文件，提取关键词并统计词频和总字数，将结果存储到Excel表格中。
    """
    try:
        # 创建Excel工作簿和工作表，使用 openpyxl
        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "alice"
        row = 1  # openpyxl 行索引从 1 开始
        # 添加Excel表头
        headers = ['股票代码', '公司简称', '年份', '总字数']
        for i, keyword in enumerate(keywordsGroup):
            headers.append(f'关键词类别-{i}的次数')
        for i, step in enumerate(steps):
            headers.append(f'关联词step为{step}的次数')
        for i, keywords in enumerate(keywordsGroup):
            headers.append(f'匹配的关键词-{i}')
        for col_num, header in enumerate(headers, 1):
            worksheet.cell(row=row, column=col_num, value=header)
        row += 1

        total_files = count_txt_files(folder_path, start_year, end_year)
        processed_files = 0

        try:
            # 遍历文件夹中的所有文件和子文件夹
            for root, dirs, files in os.walk(folder_path):
                # 根据文件夹路径获取年份信息
                match = re.match(r'.*([12]\d{3}).*', os.path.basename(root))
                if match:
                    year = match.group(1)
                    if (start_year is not None and int(year) < int(start_year)) or (
                            end_year is not None and int(year) > int(end_year)):
                        # 如果年份不符合要求，则移除该文件夹，防止遍历其中的文件
                        dirs[:] = []
                        continue

                # 遍历当前文件夹中的所有txt文件
                for filename in files:
                    if filename.endswith('.txt'):
                        # 解析文件名，提取股票代码、公司简称和年份
                        match = re.match(r'^(\d{6})_(.*?)_(\d{4})\.txt$', filename)
                        if match:
                            stock_code = match.group(1)
                            company_name = match.group(2)

                            # 更新进度
                            progress = (processed_files / total_files) * 100
                            if progress == 0:
                                print(f"开始处理{filename}")
                            else:
                                print(
                                    f"\r进度: {progress:.2f}%，正在处理{filename}, 已处理{processed_files}个文件，总共{total_files}个文件",
                                    end='', flush=True)
                            processed_files += 1

                            # 提取关键词并统计词频和总字数
                            related_words_counts, keywordsgroup_counts, total_words, keywordsgroup_item = extract_keywords(
                                keywordsGroup, root, filename)

                            # 将结果写入Excel表格
                            data = [stock_code, company_name, year, total_words]
                            data.extend(keywordsgroup_counts)
                            data.extend(related_words_counts)
                            for keywords in keywordsgroup_item:
                                data.append(','.join(keywords))
                            for col_num, value in enumerate(data, 1):
                                worksheet.cell(row=row, column=col_num, value=value)
                            row += 1

                            # 每处理指定数目个数据就保存一次Excel文件
                            if processed_files % size == 0:
                                workbook.save(name)
        except FileNotFoundError:
            print(f"文件夹不存在: {folder_path}")
        except PermissionError:
            print(f"没有访问权限: {folder_path}")
        except Exception as e:
            print(f"处理文件失败: {folder_path}")
            print(str(e))

        # 保存Excel文件
        try:
            workbook.save(name)
            print("\nExcel文件保存成功！")
        except FileNotFoundError:
            print(f"保存Excel文件失败: 文件夹不存在")
        except PermissionError:
            print(f"保存Excel文件失败: 没有访问权限")
        except Exception as e:
            print("\n保存Excel文件失败。")
            print(str(e))
    except FileNotFoundError:
        print(f"文件夹不存在: {folder_path}")
    except PermissionError:
        print(f"没有访问权限: {folder_path}")
    except Exception as e:
        print("处理文件失败！")
        print(str(e))


if __name__ == '__main__':
    # 设置要提取的关键词列表
    # 这里定义了3组关键词，用于测试新的算法
    keywordsGroup = [
        [
            "境外", "全球",  "脱钩", "断链", "国际", "外贸", "贸易", "战争", "一带一路","冲突","武装","军事","金融战","FDI",
            "地缘",  "海外", "离岸", "近岸", "友岸", "回岸","跨国", "外国", "国外", "汇率","外币", "外汇",  "外资", "美元",
            "美联储", "对外",  "世界", "跨境", "自贸", "联合国","世贸",
        ],
        [
            '资产'
        ],
        [
            "波动", "突变", "不可控", "不可预测", "不可预料", "不可预期", "动荡", "振荡", "复杂", "改变", "多变", "变数",
            "变幻", "变化", "矛盾突出", "变动", "震荡", "风险", "未知", "无常", "不确定", "不稳",
            "很难", "难以", "无法", "徘徊","挑战","上行","下行","降低","凸显","减少","增多",
            "负面", "困境", "困难", "困扰", "流失", "垄断", "难题", "失衡", "突发", "危机", "考验", "冲击",
            "低迷", "薄弱", "不利", "不足", "恶化", "压力", "严峻", "隐患", "争端", "中断", "矛盾", "打击", "紧张",
            "不平衡", "缺少", "短缺", "危险", "混乱",  "下降", "下滑", "减弱", "不旺", "不振", 
            "涌现", "出现", "突显",

        ],
    ]

    root_folder = f"{work_path}"

    # 输入处理结果的文件名
    name = "海外资产1st-test.xlsx"
    # 暂存数目大小，默认为100，尽量别改太小，否则IO压力很大。
    size = 100
    # 处理文件夹中的所有txt文件，并将结果存储到Excel表格中
    try:
        if start_year > end_year:
            print("起始年份不能大于中止年份！！！！！")
        else:
            process_files(root_folder, keywordsGroup, start_year, end_year)
    except Exception as e:
        print("文件处理失败！！")
        print(str(e))