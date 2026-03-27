import os
import sys
import collections
import re
from concurrent.futures import ProcessPoolExecutor, as_completed
from fontTools.ttLib import TTFont
import opencc
import yitizi


# ==========================================
# 0. 系统环境探测引擎 (新增)
# ==========================================

def get_system_font_dirs():
    """智能探测当前操作系统的所有默认字体安装目录"""
    dirs = []
    if sys.platform.startswith('win'):
        # Windows 系统字体库 和 当前用户安装的字体库
        dirs.append(os.path.join(os.environ.get('WINDIR', 'C:\\Windows'), 'Fonts'))
        dirs.append(os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Microsoft', 'Windows', 'Fonts'))
    elif sys.platform.startswith('darwin'):
        # macOS 字体库
        dirs.extend(['/Library/Fonts', '/System/Library/Fonts', os.path.expanduser('~/Library/Fonts')])
    else:
        # Linux 字体库
        dirs.extend(['/usr/share/fonts', '/usr/local/share/fonts', os.path.expanduser('~/.fonts'),
                     os.path.expanduser('~/.local/share/fonts')])

    # 过滤掉不存在的目录
    return [d for d in dirs if os.path.exists(d)]


# ==========================================
# 1. 终极权威数据双引擎 (Unihan + Yitizi)
# ==========================================

def load_unihan_safe(filepath='Unihan_Variants.txt'):
    unihan_db = collections.defaultdict(set)
    if not os.path.exists(filepath):
        return unihan_db

    valid_keys = {'kSemanticVariant', 'kZVariant', 'kSpecializedSemanticVariant',
                  'kSimplifiedVariant', 'kTraditionalVariant'}

    with open(filepath, 'r', encoding='utf-8') as f:
        for line in f:
            if line.startswith('#') or not line.strip(): continue
            parts = line.strip().split('\t')
            if len(parts) >= 3 and parts[1] in valid_keys:
                base_match = re.search(r'U\+([0-9A-Fa-f]{4,5})', parts[0], re.IGNORECASE)
                if not base_match: continue
                base_char = chr(int(base_match.group(1), 16))

                targets = parts[2].split(' ')
                for t in targets:
                    t_match = re.search(r'U\+([0-9A-Fa-f]{4,5})', t, re.IGNORECASE)
                    if t_match:
                        v_char = chr(int(t_match.group(1), 16))
                        unihan_db[base_char].add(v_char)
                        unihan_db[v_char].add(base_char)
    return unihan_db


def get_combined_authoritative_variants(char, unihan_db, s2t, t2s):
    results = {char}
    base_chars = {char, s2t.convert(char), t2s.convert(char)}
    results.update(base_chars)

    for c in base_chars:
        y_variants = yitizi.get(c)
        if y_variants: results.update(y_variants)
        if c in unihan_db: results.update(unihan_db[c])

    return {c for c in results if len(c) == 1 and ord(c) > 0x3000}


# ==========================================
# 2. 字体扫描核心
# ==========================================

def scan_worker(font_path, target_cp_ints):
    fname = os.path.basename(font_path)
    try:
        with TTFont(font_path, fontNumber=0, lazy=True) as font:
            cmap = font.getBestCmap()
            if not cmap: return fname, []
            supported_set = set(cmap.keys())
            matched_indices = [cp for cp in target_cp_ints if cp in supported_set]
            return fname, matched_indices
    except:
        # 系统目录下可能有些隐藏的或权限受限的字体文件，遇到直接跳过，不崩溃
        return fname, []


# ==========================================
# 3. 高清 HTML 报告引擎
# ==========================================

def generate_html_report(target_char, mapping_table, scan_results, output_file, total_scanned):
    print(f"[*] 渲染高清 HTML 报告...")

    cp_to_fonts = collections.defaultdict(list)
    for fname, matched_cp_list in scan_results.items():
        for cp in matched_cp_list:
            cp_to_fonts[cp].append(fname)

    html_template = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <title>全库异体字支持度 - {target_char}</title>
        <style>
            body {{ font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif; background: #f5f7fa; padding: 40px; color: #333; }}
            .container {{ max-width: 1000px; margin: auto; background: white; border-radius: 16px; padding: 40px; box-shadow: 0 15px 35px rgba(0,0,0,0.1); }}
            h1 {{ color: #1a73e8; text-align: center; border-bottom: 2px solid #f0f2f5; padding-bottom: 10px; margin-bottom: 5px; }}
            .subtitle {{ text-align: center; color: #666; margin-top: 0; padding-bottom: 20px; border-bottom: 2px solid #f0f2f5; }}
            .summary {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin: 30px 0; }}
            .stat-card {{ background: #f8f9fa; padding: 20px; border-radius: 12px; text-align: center; border: 1px solid #edf2f7; }}
            .stat-val {{ display: block; font-size: 28px; font-weight: bold; color: #1a73e8; }}
            .char-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(100px, 1fr)); gap: 10px; margin: 20px 0; }}
            .char-item {{ border: 1px solid #eee; padding: 10px; border-radius: 8px; text-align: center; background: #fff; box-shadow: 0 2px 5px rgba(0,0,0,0.02); }}
            .char-glyph {{ font-size: 36px; font-family: "SimSun", serif; margin-bottom: 5px; }}
            .char-code {{ font-size: 11px; color: #999; }}

            .char-box {{ margin-top: 30px; border: 1px solid #e2e8f0; border-radius: 10px; overflow: hidden; }}
            .char-header {{ background: #edf2f7; padding: 12px 20px; font-weight: bold; font-size: 16px; display: flex; justify-content: space-between; align-items: center; }}
            .char-header-glyph {{ font-size: 26px; font-family: "SimSun", serif; margin-right: 15px; color: #1a73e8; vertical-align: middle; }}
            .font-grid {{ display: flex; flex-wrap: wrap; padding: 15px 15px 5px 15px; gap: 10px; }}
            .font-tag {{ background: #fff; border: 1px solid #1a73e8; color: #1a73e8; padding: 5px 12px; border-radius: 6px; font-size: 13px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }}

            details {{ width: 100%; padding: 0 15px 15px 15px; box-sizing: border-box; }}
            summary {{ cursor: pointer; color: #666; font-size: 13px; font-weight: bold; outline: none; padding: 5px; user-select: none; transition: color 0.2s; }}
            summary:hover {{ color: #1a73e8; }}
            .hidden-grid {{ padding: 10px 0 0 0; }}

            .unsupported-section {{ margin-top: 40px; padding: 25px; background: #fff5f5; border: 1px solid #fed7d7; border-radius: 12px; }}
            .unsupported-title {{ color: #e53e3e; margin-top: 0; margin-bottom: 15px; font-size: 18px; }}
            .unsupported-item {{ border: 1px dashed #feb2b2; padding: 15px; border-radius: 8px; text-align: center; background: #fff; opacity: 0.8; }}
            .unsupported-glyph {{ font-size: 40px; font-family: "SimSun", serif; margin-bottom: 5px; color: #a0aec0; }}
        </style>
    </head>
    <body>
        <div class="container">
            <h1>本地全库检索权威报告</h1>
            <p class="subtitle">共扫描了你电脑中 {total_scanned} 款字体</p>
            <div class="summary">
                <div class="stat-card">核心字符<span class="stat-val">{target_char}</span></div>
                <div class="stat-card">匹配权威变体<span class="stat-val">{len(mapping_table)}</span></div>
            </div>

            <h3>🔍 全景变体字集总览</h3>
            <div class="char-grid">
                {"".join([f"<div class='char-item'><div class='char-glyph'>{m['char']}</div><div class='char-code'>{m['unicode']}</div></div>" for m in mapping_table])}
            </div>
    """

    supported_blocks = []
    unsupported_blocks = []
    # 既然是全系统扫描，字体可能很多，默认展示前10个，剩下的折叠
    VISIBLE_COUNT = 10

    for m in mapping_table:
        cp = m['cp_int']
        supported_fonts = sorted(cp_to_fonts.get(cp, []))

        if supported_fonts:
            visible_fonts = supported_fonts[:VISIBLE_COUNT]
            hidden_fonts = supported_fonts[VISIBLE_COUNT:]

            visible_tags = "".join([f"<span class='font-tag'>{fname}</span>" for fname in visible_fonts])

            details_html = ""
            if hidden_fonts:
                hidden_tags = "".join([f"<span class='font-tag'>{fname}</span>" for fname in hidden_fonts])
                details_html = f"""
                <details>
                    <summary>展开其余 {len(hidden_fonts)} 款支持的字体...</summary>
                    <div class="font-grid hidden-grid">
                        {hidden_tags}
                    </div>
                </details>
                """

            block = f"""
            <div class="char-box">
                <div class="char-header">
                    <div>
                        <span class="char-header-glyph">{m['char']}</span>
                        <span style="color: #666;">({m['unicode']})</span>
                    </div>
                    <span style="color: #1a73e8; font-size: 14px;">共 {len(supported_fonts)} 款字体支持</span>
                </div>
                <div class="font-grid">
                    {visible_tags}
                </div>
                {details_html}
            </div>
            """
            supported_blocks.append(block)
        else:
            block = f"<div class='unsupported-item'><div class='unsupported-glyph'>{m['char']}</div><div class='char-code'>{m['unicode']}</div></div>"
            unsupported_blocks.append(block)

    html_template += "<h3>📂 变体字所在字体详情</h3>"
    if not supported_blocks:
        html_template += "<p style='text-align:center; color:#999; margin-top:30px;'>当前字库未命中任何变体字。</p>"
    else:
        html_template += "".join(supported_blocks)

    if unsupported_blocks:
        html_template += f"""
            <div class="unsupported-section">
                <h3 class="unsupported-title">❌ 缺失警告：以下变体字无任何字体支持</h3>
                <div class="char-grid" style="margin-bottom: 0;">
                    {"".join(unsupported_blocks)}
                </div>
            </div>
        """

    html_template += "</div></body></html>"
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html_template)


# ==========================================
# 4. 主程序控制流
# ==========================================

def main():
    # ================= 配置区 =================
    TARGET_CHAR = '龙'

    # 【新增功能】开启全盘扫描！
    SCAN_SYSTEM_FONTS = True

    # 你的自定义测试文件夹（如果没有，留空字符串 "" 即可）
    CUSTOM_FONTS_DIR = "D:/pycharm/project/font_variant_scanner/fonts_to_scan"
    # ==========================================

    WORKERS = max(1, (os.cpu_count() or 4) - 1)

    print("=" * 60)
    print(f"[*] 启动全系统双引擎雷达扫描模式 | 进程数: {WORKERS}")

    s2t = opencc.OpenCC('s2t')
    t2s = opencc.OpenCC('t2s')

    unihan_db = load_unihan_safe('Unihan_Variants.txt')
    print(f"[*] 正在生成 '{TARGET_CHAR}' 的权威图谱...")
    all_variants = get_combined_authoritative_variants(TARGET_CHAR, unihan_db, s2t, t2s)

    mapping_table = []
    target_cp_ints = []
    for v in sorted(all_variants, key=lambda x: ord(x)):
        cp = ord(v)
        target_cp_ints.append(cp)
        mapping_table.append({'char': v, 'unicode': f"U+{hex(cp)[2:].upper().zfill(4)}", 'cp_int': cp})

    # 【新增】收集所有要扫描的目录
    dirs_to_scan = []
    if CUSTOM_FONTS_DIR and os.path.exists(CUSTOM_FONTS_DIR):
        dirs_to_scan.append(CUSTOM_FONTS_DIR)
        print(f"[*] 已添加自定义目录: {CUSTOM_FONTS_DIR}")

    if SCAN_SYSTEM_FONTS:
        sys_dirs = get_system_font_dirs()
        dirs_to_scan.extend(sys_dirs)
        print(f"[*] 已嗅探到系统字体库，共加载 {len(sys_dirs)} 个系统目录")

    # 遍历收集所有字体文件（使用 set 自动去重，防止重复扫描）
    print(f"[*] 正在收集字体文件，请稍候...")
    font_paths_set = set()
    for d in dirs_to_scan:
        for root, _, files in os.walk(d):
            for f in files:
                if f.lower().endswith(('.ttf', '.otf', '.ttc')):
                    # 使用绝对路径以防不同文件夹同名
                    font_paths_set.add(os.path.join(root, f))

    font_paths = list(font_paths_set)
    total_scanned = len(font_paths)

    print(f"\n[*] 成功检索到 {len(mapping_table)} 个权威变体字！")
    print(f"[*] 惊人！共发现 {total_scanned} 个字体文件准备接受检阅...")

    raw_results = {}
    with ProcessPoolExecutor(max_workers=WORKERS) as executor:
        futures = {executor.submit(scan_worker, path, target_cp_ints): path for path in font_paths}
        count = 0
        for future in as_completed(futures):
            count += 1
            fname, matched_indices = future.result()
            if matched_indices:  # 只有该字体包含目标变体时，才存入结果，节省内存
                raw_results[fname] = matched_indices

            if count % 50 == 0 or count == total_scanned:
                print(f"    系统扫描进度: {count}/{total_scanned} (当前: {fname[:20]}...)")

    output_html = f"System_Radar_Report_{TARGET_CHAR}.html"
    generate_html_report(TARGET_CHAR, mapping_table, raw_results, output_html, total_scanned)
    print(f"\n[√] 伟大的工程完成了！雷达报告已生成: {output_html}")
    os.startfile(output_html)


if __name__ == "__main__":
    # Windows 多进程防弹衣
    try:
        main()
    except Exception as e:
        print(f"\n[!] 运行崩溃: {e}")