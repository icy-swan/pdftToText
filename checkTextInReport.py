import os
import sys

def search_keywords_in_reports():
    # 定义要搜索的关键词
    keywords = ["海外资产", "美元资产"]
    
    # 设置reports文件夹路径
    reports_dir = os.path.join(os.getcwd(), "reports")
    
    # 检查reports文件夹是否存在
    if not os.path.exists(reports_dir):
        print(f"错误：找不到reports文件夹，路径：{reports_dir}")
        return
    
    # 获取所有txt文件
    txt_files = []
    for root, dirs, files in os.walk(reports_dir):
        for file in files:
            if file.endswith(".txt"):
                txt_files.append(os.path.join(root, file))
    
    total_files = len(txt_files)
    if total_files == 0:
        print("在reports文件夹中没有找到任何txt文件")
        return
    
    print(f"开始搜索，共找到 {total_files} 个txt文件")
    print(f"搜索关键词：{keywords}")
    print("-" * 50)
    
    # 逐个文件检查
    for i, file_path in enumerate(txt_files, 1):
        # 显示进度
        progress = i / total_files * 100
        print(f"\r进度: {i}/{total_files} ({progress:.1f}%) - 正在检查: {os.path.basename(file_path)}", end="")
        sys.stdout.flush()
        
        try:
            # 尝试用UTF-8编码读取文件
            with open(file_path, 'r', encoding='utf-8') as f:
                content = f.read()
        except UnicodeDecodeError:
            try:
                # 如果UTF-8失败，尝试用GBK编码
                with open(file_path, 'r', encoding='gbk') as f:
                    content = f.read()
            except UnicodeDecodeError:
                # 如果都失败，跳过该文件
                print(f"\n警告：无法读取文件 {file_path}，编码不支持")
                continue
        
        # 检查是否包含关键词
        found_keyword = None
        for keyword in keywords:
            if keyword in content:
                found_keyword = keyword
                break
        
        # 如果找到关键词，输出信息并停止
        if found_keyword:
            print(f"\n\n找到匹配关键词！")
            print(f"关键词：{found_keyword}")
            print(f"文件路径：{file_path}")
            print(f"文件夹：{os.path.dirname(file_path)}")
            print(f"文件名：{os.path.basename(file_path)}")
            return
    
    # 如果没有找到任何匹配
    print(f"\n\n搜索完成，未在任何文件中找到关键词：{keywords}")

if __name__ == "__main__":
    search_keywords_in_reports()