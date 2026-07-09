import fitz  # PyMuPDF
import re
import requests
import os
import glob
import ctypes
from ctypes import Structure, c_wchar_p, c_uint, c_void_p
from ctypes.wintypes import HWND, LPARAM, INT


def get_doi_from_pdf(pdf_path):
    """从PDF提取DOI（智能过滤最后一页参考文献的干扰）"""
    try:
        doc = fitz.open(pdf_path)
        doi_pattern = r'\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b'

        # 1. 优先检查第一页
        if len(doc) > 0:
            text_first = doc[0].get_text()
            match = re.search(doi_pattern, text_first)
            if match:
                doc.close()
                return match.group(1).rstrip('.')

        # 2. 检查第二页（应对很多文献有封面页 Cover Page 的情况）
        if len(doc) > 1:
            text_second = doc[1].get_text()
            match = re.search(doi_pattern, text_second)
            if match:
                doc.close()
                return match.group(1).rstrip('.')

        # 3. 检查 PDF 自带元数据
        metadata = doc.metadata
        if metadata:
            for key in ['subject', 'keywords', 'title']:
                val = metadata.get(key)
                if val:
                    match = re.search(doi_pattern, str(val))
                    if match:
                        doc.close()
                        return match.group(1).rstrip('.')

        # 4. 检查最后一页（启动智能去噪机制）
        if len(doc) > 2:
            text_last = doc[-1].get_text()
            all_dois = re.findall(doi_pattern, text_last)
            unique_dois = list(set(all_dois))  # 去重

            if len(unique_dois) == 1:
                # 如果最后一页全页只有唯一一个DOI，说明不是参考文献列表，可以安全信任
                doc.close()
                return unique_dois[0].rstrip('.')
            elif len(unique_dois) > 1:
                # 如果有多个不同的DOI，说明这一页是参考文献列表
                # 此时本篇文献的DOI只可能出现在页眉或页脚（前3行或后3行）
                lines = [line.strip() for line in text_last.split('\n') if line.strip()]
                if lines:
                    safe_lines = lines[:3] + lines[-3:] if len(lines) > 6 else lines
                    safe_text = '\n'.join(safe_lines)
                    match = re.search(doi_pattern, safe_text)
                    if match:
                        doc.close()
                        return match.group(1).rstrip('.')

        doc.close()
    except Exception as e:
        print(f"  [!] 读取文件受阻: {e}")
    return None


def fetch_metadata_from_crossref(doi):
    """通过 Crossref API 获取文献信息（已加入防代理冲突机制）"""
    url = f"https://api.crossref.org/works/{doi}"
    try:
        # 强制不走系统代理，防止科学上网软件引发 HTTPSConnectionPool 报错
        response = requests.get(url, timeout=10, proxies={"http": None, "https": None})
        if response.status_code == 200:
            data = response.json()['message']

            title = data.get('title', ['Unknown Title'])[0]
            authors = data.get('author', [])
            author = authors[0].get('family', 'Unknown') if authors else 'Unknown'

            year = 'Unknown'
            if 'published-print' in data:
                year = data['published-print']['date-parts'][0][0]
            elif 'published-online' in data:
                year = data['published-online']['date-parts'][0][0]

            journal = data.get('container-title', ['Unknown Journal'])[0]

            return {"author": author, "year": str(year), "journal": journal, "title": title}
    except Exception as e:
        print(f"  [!] API 请求失败或超时: {e}")
    return None


def sanitize_filename(filename):
    """去除文件名中的非法字符，并限制长度"""
    safe_name = re.sub(r'[\\/*?:"<>|\n\r]', '', filename)
    return safe_name[:150].strip()


def get_unique_filepath(directory, base_name):
    """防止文件名冲突：如果已存在，则自动添加 _1, _2 等后缀"""
    new_path = os.path.join(directory, f"{base_name}.pdf")
    counter = 1
    while os.path.exists(new_path):
        new_path = os.path.join(directory, f"{base_name}_{counter}.pdf")
        counter += 1
    return new_path


def select_folder_via_ctypes():
    """使用 Windows 底层 Native API 呼出文件夹选择框 (已彻底修复 64 位指针截断导致的内存违规)"""
    import ctypes
    from ctypes import Structure, c_wchar_p, c_uint, c_void_p
    from ctypes.wintypes import HWND, LPARAM, INT

    class BROWSEINFO(Structure):
        _fields_ = [
            ("hwndOwner", HWND),
            ("pidlRoot", c_void_p),
            ("pszDisplayName", c_wchar_p),
            ("lpszTitle", c_wchar_p),
            ("ulFlags", c_uint),
            ("lpfn", c_void_p),
            ("lParam", LPARAM),
            ("iImage", INT)
        ]

    shell32 = ctypes.windll.shell32
    ole32 = ctypes.windll.ole32

    # =========================================================
    # 【核心修复区】：严格定义 API 的输入和输出类型，防止 64 位指针被截断
    # =========================================================
    shell32.SHBrowseForFolderW.argtypes = [ctypes.POINTER(BROWSEINFO)]
    shell32.SHBrowseForFolderW.restype = c_void_p  # 强制完整接收 64 位地址

    shell32.SHGetPathFromIDListW.argtypes = [c_void_p, c_wchar_p]
    shell32.SHGetPathFromIDListW.restype = ctypes.c_bool

    ole32.CoTaskMemFree.argtypes = [c_void_p]
    ole32.CoTaskMemFree.restype = None
    # =========================================================

    # 初始化 COM 组件
    ole32.CoInitialize(None)

    BIF_RETURNONLYFSDIRS = 0x0001
    BIF_NEWDIALOGSTYLE = 0x0040

    bi = BROWSEINFO()
    bi.hwndOwner = None
    bi.pidlRoot = None

    # 提前在 Python 内存中分配好字符串，防止在 C 语言运行期间被垃圾回收
    display_buffer = ctypes.create_unicode_buffer(260)
    title_buffer = ctypes.create_unicode_buffer("请选择包含 PDF 文献的文件夹")

    bi.pszDisplayName = ctypes.cast(display_buffer, c_wchar_p)
    bi.lpszTitle = ctypes.cast(title_buffer, c_wchar_p)

    bi.ulFlags = BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE
    bi.lpfn = None
    bi.lParam = 0

    # 调用系统弹窗
    pidl = shell32.SHBrowseForFolderW(ctypes.byref(bi))

    folder_path = ""
    if pidl:
        path_buffer = ctypes.create_unicode_buffer(260)
        # 拿着完整无损的 pidl 指针去换取字符串路径
        if shell32.SHGetPathFromIDListW(pidl, ctypes.cast(path_buffer, c_wchar_p)):
            folder_path = path_buffer.value

        # 释放系统内存，防止内存泄漏
        ole32.CoTaskMemFree(pidl)

    ole32.CoUninitialize()
    return folder_path

def batch_rename_pdfs(folder_path):
    """批量处理核心逻辑（两阶段：全自动识别 -> 统一手动补录）"""
    if not os.path.isdir(folder_path):
        print(f"错误：找不到文件夹路径 '{folder_path}'")
        return

    search_pattern = os.path.join(folder_path, '*.pdf')
    pdf_files = glob.glob(search_pattern)

    if not pdf_files:
        print(f"在 '{folder_path}' 中没有找到 PDF 文件。")
        return

    print(f"\n==== 阶段一：开始全自动批量处理，共找到 {len(pdf_files)} 个 PDF 文件 ====\n")

    success_count = 0
    failed_files = []

    # 1. 第一阶段：全自动识别
    for pdf_path in pdf_files:
        original_name = os.path.basename(pdf_path)
        print(f"正在自动处理: {original_name}")

        doi = get_doi_from_pdf(pdf_path)
        if doi:
            print(f"  [-] 成功提取 DOI: {doi}")
            metadata = fetch_metadata_from_crossref(doi)
            if metadata:
                base_name = f"{metadata['author']} ({metadata['year']}) - {metadata['journal']} - {metadata['title']}"
                base_name = sanitize_filename(base_name)

                dir_name = os.path.dirname(pdf_path)
                new_path = get_unique_filepath(dir_name, base_name)
                new_file_name = os.path.basename(new_path)

                try:
                    os.rename(pdf_path, new_path)
                    print(f"  [✓] 自动重命名为: {new_file_name}\n")
                    success_count += 1
                    continue
                except Exception as e:
                    print(f"  [!] 重命名操作失败: {e}\n")
            else:
                print("  [x] 未能从数据库获取到文献信息。\n")
        else:
            print("  [x] 无法自动提取 DOI。\n")

        failed_files.append(pdf_path)

    # 2. 第二阶段：统一集中手动补录
    if failed_files:
        print(f"\n==== 阶段二：自动处理结束。共有 {len(failed_files)} 个文件未成功，开始统一手动补录 ====\n")

        still_failed_count = 0
        for pdf_path in failed_files:
            if not os.path.exists(pdf_path):
                continue

            original_name = os.path.basename(pdf_path)
            print(f"待补录文件: {original_name}")
            user_doi = input("  [?] 请手动输入该文献的 DOI (直接按回车则跳过此文件): ").strip()

            if user_doi:
                print(f"  [-] 正在检索手动输入的 DOI: {user_doi}")
                metadata = fetch_metadata_from_crossref(user_doi)
                if metadata:
                    base_name = f"{metadata['author']} ({metadata['year']}) - {metadata['journal']} - {metadata['title']}"
                    base_name = sanitize_filename(base_name)

                    dir_name = os.path.dirname(pdf_path)
                    new_path = get_unique_filepath(dir_name, base_name)
                    new_file_name = os.path.basename(new_path)

                    try:
                        os.rename(pdf_path, new_path)
                        print(f"  [✓] 手动补录重命名成功: {new_file_name}\n")
                        success_count += 1
                    except Exception as e:
                        print(f"  [!] 重命名操作失败: {e}\n")
                        still_failed_count += 1
                else:
                    print("  [x] 手动输入的 DOI 未能获取到文献信息。\n")
                    still_failed_count += 1
            else:
                print("  [x] 已跳过该文件。\n")
                still_failed_count += 1

        fail_count = still_failed_count
    else:
        fail_count = 0

    print(f"==== 当前文件夹处理完成！成功: {success_count} 个，最终跳过/失败: {fail_count} 个 ====")


# ---------------- 运行程序 ----------------
if __name__ == "__main__":
    while True:
        print("\n" + "=" * 50)
        print("【文献自动重命名工具】")
        print("=" * 50)

        # 调用原生 API 弹窗，实现真正的秒开
        target_folder = select_folder_via_ctypes()

        if target_folder:
            print(f"已锁定文件夹: {target_folder}")
            batch_rename_pdfs(target_folder)
        else:
            print("未选择任何文件夹。")

        print("\n" + "-" * 50)
        user_choice = input("[?] 是否继续处理其他文件夹？(输入 Y 继续，输入其他任意键退出): ").strip().lower()

        if user_choice != 'y':
            print("\n感谢使用！程序即将退出...")
            break

    print("\n" + "=" * 50)
    input("程序运行结束！请按键盘上的回车键 (Enter) 退出程序...")