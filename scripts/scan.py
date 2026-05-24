"""
Scan a folder and output a JSON reorganization plan.
Usage: python scan.py <folder_path> [-o result.json]
"""
import os, sys, json, re, hashlib
from collections import defaultdict

# ============================================================
# 命名质量检测
# ============================================================

def is_fuzzy_name(name_no_ext):
    """
    检测文件名是否不清晰/无意义。
    返回 (is_fuzzy: bool, reason: str|None)
    """
    # 1. 纯数字/符号（如 "1", "2024_01_15"）
    if re.match(r'^[\d_\-\.\s]+$', name_no_ext):
        return True, "纯数字或符号，无法判断内容"

    # 2. 疑似随机哈希（md5/sha1/uuid 等，16-64位十六进制）
    if re.match(r'^[a-f0-9]{16,64}$', name_no_ext, re.IGNORECASE):
        return True, "疑似随机哈希字符串，无法判断内容"

    # 3. 系统自动生成名：含长数字时间戳+文件名过长
    if re.search(r'\d{8,14}', name_no_ext) and len(name_no_ext) > 25:
        return True, "疑似系统自动生成名称（含时间戳）"

    # 4. 过短（<=2 个字符）—— 但纯中文双字词有意义，不标记（如"草图""成本"）
    stripped = name_no_ext.replace('_', '').replace('-', '').replace(' ', '')
    if len(stripped) <= 2:
        # 检查是否全中文（中文双字有意义）
        if not re.match(r'^[一-鿿]{2}$', stripped):
            return True, "文件名过短，无法表达内容"

    # 5. 通用占位名
    generics = {'新建文件夹', '未命名', '文档', '新建', '新建文档', '演示文稿',
                '新建演示文稿', '工作簿', '新建工作簿', '无标题', 'untitled',
                '文档 1', '文档1', '新建 Microsoft Word 文档'}
    if name_no_ext.strip() in generics:
        return True, "通用占位名称，不反映内容"

    # 6. 数字占比远高于文字（如 "20260413025822_102_61"）
    digit_chars = len(re.findall(r'\d', name_no_ext))
    alpha_chars = len(re.findall(r'[a-zA-Z一-鿿]', name_no_ext))
    if digit_chars > 0 and digit_chars >= alpha_chars * 2 and digit_chars > 6:
        return True, "数字占比远超文字，疑似自动生成"

    return False, None


# ============================================================
# 内容提取（用于建议新名称）
# ============================================================

def read_title(path, ext):
    """从文件中提取标题/摘要文本，用于建议文件名。"""
    if ext == 'docx':
        try:
            from docx import Document
            doc = Document(path)
            # 先找 Heading 样式
            for p in doc.paragraphs:
                if p.style and 'Heading' in str(p.style.name) and p.text.strip():
                    t = p.text.strip()
                    if 5 < len(t) < 100:
                        return t[:80]
            # 再找正文前几段
            for p in doc.paragraphs[:5]:
                t = p.text.strip()
                if 8 < len(t) < 120 and not t.startswith('http'):
                    return t[:80]
        except:
            pass
    elif ext == 'pdf':
        try:
            from pypdf import PdfReader
            reader = PdfReader(path)
            for page in reader.pages[:2]:
                text = page.extract_text()
                if text:
                    lines = [l.strip() for l in text.split('\n')
                             if 10 < len(l.strip()) < 120]
                    if lines:
                        return lines[0][:80]
        except:
            pass
    elif ext == 'pptx':
        try:
            from pptx import Presentation
            prs = Presentation(path)
            for slide in prs.slides[:2]:
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        t = shape.text_frame.text.strip()
                        if 8 < len(t) < 120:
                            return t[:80]
        except:
            pass
    elif ext == 'md':
        try:
            with open(path, 'r', encoding='utf-8') as f:
                for line in f:
                    line = line.strip()
                    if line.startswith('# ') and len(line) > 3:
                        return line[2:].strip()[:80]
                    if 10 < len(line) < 120:
                        return line[:80]
        except:
            pass
    elif ext in ('txt', 'bat', 'py'):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                for line in f:
                    line = line.strip()
                    if 10 < len(line) < 120 and not line.startswith('#') and not line.startswith('//'):
                        return line[:80]
        except:
            try:
                with open(path, 'r', encoding='gbk') as f:
                    for line in f:
                        line = line.strip()
                        if 10 < len(line) < 120:
                            return line[:80]
            except:
                pass
    return None


# ============================================================
# 文件名清洗
# ============================================================

def clean_name(name):
    """去除常见冗余标记：副本、(1)、多余分隔符，保留核心语义。"""
    # "xxx - 副本" → "xxx"
    name = re.sub(r'\s*[-–—]\s*副本$', '', name)
    # "xxx (1)" / "xxx（1）" → "xxx"
    name = re.sub(r'\s*[（(]\d+[）)]$', '', name)
    # "xxx - Copy" → "xxx"
    name = re.sub(r'\s*[-–—]\s*[Cc]opy$', '', name)
    # 多余下划线/连字符
    name = re.sub(r'_{2,}', '_', name)
    name = re.sub(r'-{2,}', '-', name)
    return name.strip('_- ')


# ============================================================
# 主扫描
# ============================================================

def scan(folder):
    folder = os.path.abspath(folder)
    all_files = []

    for root, dirs, filenames in os.walk(folder):
        dirs[:] = [d for d in dirs if not d.startswith('.')]
        for f in filenames:
            if f.startswith('~') or f.startswith('.'):
                continue
            full = os.path.join(root, f)
            rel = os.path.relpath(full, folder)
            ext = f.rsplit('.', 1)[-1].lower() if '.' in f else ''
            name_no_ext = f.rsplit('.', 1)[0] if '.' in f else f
            all_files.append({
                'path': full,
                'rel_path': rel,
                'name': f,
                'name_no_ext': name_no_ext,
                'ext': ext,
                'size': os.path.getsize(full),
                'mtime': os.path.getmtime(full),
                'new_name': None,
                'target_folder': None,
                'fuzzy': False,
                'fuzzy_reason': None,
                'fuzzy_suggestion': None,
                'duplicate_of': None,
                'duplicate_reason': None,
            })

    # ---- Step 1: 模糊命名检测 ----
    fuzzy_files = []
    for f in all_files:
        is_fuzzy, reason = is_fuzzy_name(f['name_no_ext'])
        if is_fuzzy:
            f['fuzzy'] = True
            f['fuzzy_reason'] = reason
            title = read_title(f['path'], f['ext'])
            if title:
                safe = re.sub(r'[\\/:*?"<>|]', '', title)
                # 截取合适长度
                if len(safe) > 60:
                    safe = safe[:60]
                f['fuzzy_suggestion'] = safe + '.' + f['ext']
            else:
                # 实在读不出内容，也标记出来
                f['fuzzy_suggestion'] = None
            fuzzy_files.append(f)

    # ---- Step 2: 清洗文件名 ----
    for f in all_files:
        if f['fuzzy']:
            continue  # 模糊文件后面单独处理
        cleaned = clean_name(f['name_no_ext'])
        if cleaned and cleaned != f['name_no_ext']:
            f['new_name'] = cleaned + '.' + f['ext']
        else:
            f['new_name'] = f['name']

    # ---- Step 3: 疑似重复检测 ----
    # 按清洗后的核心名分组（忽略扩展名、版本号）
    name_groups = defaultdict(list)
    for f in all_files:
        base = f['name_no_ext'].lower().strip()
        base = clean_name(base)
        # 去掉末尾版本号（v1, v2.0 等）用于分组匹配
        base = re.sub(r'[-_\s]*v?\d+[\.\d]*$', '', base, flags=re.IGNORECASE)
        base = base.strip('_- ')
        if base:
            name_groups[base].append(f)

    duplicates = []
    for key, group in name_groups.items():
        if len(group) > 1:
            group.sort(key=lambda x: x['size'], reverse=True)
            keep = group[0]
            for f in group[1:]:
                if f['ext'] != keep['ext']:
                    f['duplicate_reason'] = f"同内容不同格式（{f['ext']} vs {keep['ext']}）"
                else:
                    f['duplicate_reason'] = "疑似副本/旧版本"
                f['duplicate_of'] = keep['rel_path']
            duplicates.append({
                'files': [f['rel_path'] for f in group],
                'keep': keep['rel_path'],
                'reason': '文件名高度相似，建议确认后合并或删除',
            })

    # ---- Step 4: 嵌套检测 ----
    # 检测现有子目录中"只含单个子文件夹"的套娃结构
    nesting_issues = []
    for root, dirs, files in os.walk(folder):
        dirs[:] = [d for d in dirs if not d.startswith('.')]
        rel = os.path.relpath(root, folder)
        if rel == '.':
            continue
        subdirs = [d for d in dirs if not d.startswith('.')]
        visible_files = [f for f in files if not f.startswith('~') and not f.startswith('.')]
        # 只有一个子文件夹 + 几乎没有自己的文件 → 套娃
        if len(subdirs) == 1 and len(visible_files) <= 1:
            child_rel = os.path.relpath(os.path.join(root, subdirs[0]), folder)
            nesting_issues.append({
                'container': rel,
                'single_child': child_rel,
                'suggestion': f"'{rel}' 里只有一个子文件夹，建议合并去掉多余层级"
            })

    # ---- Step 5: 汇总 ----
    return {
        'folder': folder,
        'total_files': len(all_files),
        'fuzzy_files': [{
            'rel_path': f['rel_path'],
            'current_name': f['name'],
            'reason': f['fuzzy_reason'],
            'suggested_name': f['fuzzy_suggestion'] or '(无法自动提取内容，需手动命名)',
        } for f in fuzzy_files],
        'duplicates': duplicates,
        'nesting_issues': nesting_issues,
        'files': all_files,
    }


def _is_similar(a, b):
    """Check if two file names are similar (for duplicate detection)."""
    a = clean_name(a.lower())
    b = clean_name(b.lower())
    if a == b:
        return True
    # One is a prefix of the other
    if a.startswith(b) or b.startswith(a):
        return True
    return False


if __name__ == '__main__':
    import argparse
    p = argparse.ArgumentParser()
    p.add_argument('folder', help='Folder path to scan')
    p.add_argument('--output', '-o', help='Output JSON file path (avoids encoding issues)')
    args = p.parse_args()
    result = scan(args.folder)
    json_str = json.dumps(result, ensure_ascii=False, indent=2, default=str)
    if args.output:
        with open(args.output, 'w', encoding='utf-8') as f:
            f.write(json_str)
        print(f"Saved to {args.output}")
    else:
        # Write to file by default to avoid Windows GBK encoding crashes
        out = os.path.join(args.folder, '_scan_result.json')
        with open(out, 'w', encoding='utf-8') as f:
            f.write(json_str)
        print(f"Saved to {out}")
