import os
import sys
import hashlib
from ppt_extractor import run_extraction_task
from ppt_strict_filler import PPTStrictFiller


def print_sep(): print("-" * 60)


def get_input(prompt, default=None):
    if default:
        val = input(f"{prompt} [默认: {default}]: ").strip()
        return val if val else default
    else:
        while True:
            val = input(f"{prompt}: ").strip()
            if val: return val
            print("输入不能为空，请重试。")


def get_cache_filename(template_path):
    """
    [智能缓存] 根据模板文件名生成对应的 JSON 缓存文件名。
    例如: "ProjectA.pptx" -> "ProjectA_analysis.json"
    这样更换模板时，就不会错误地读取旧缓存了。
    """
    base_name = os.path.splitext(os.path.basename(template_path))[0]
    # 为了防止文件名中有非法字符，也可以加个 hash，但这里直接用文件名更直观
    return f"{base_name}_analysis.json"


def main():
    print_sep()
    print("AI PPT REMAKER ENGINE (v8.0 Smart Cache)")
    print_sep()

    # --- Step 1: 模板提取 (修复了缓存死锁问题) ---
    print("\n[STEP 1] 模板解析")
    while True:
        tpl_path = get_input("请输入PPT模板路径", "template.pptx")
        if os.path.exists(tpl_path):
            break
        print(f"错误: 找不到文件 '{tpl_path}'，请重新输入。")

    # 自动生成与模板绑定的缓存文件名
    json_path = get_cache_filename(tpl_path)

    # 检查缓存是否存在
    need_scan = True
    if os.path.exists(json_path):
        print(f"\n发现该模板的缓存数据: {json_path}")
        refresh = input("是否重新扫描模板? (y/n) [默认 n]: ").strip().lower()
        if refresh != 'y':
            need_scan = False
            print("[INFO] 使用现有缓存数据 (跳过扫描)。")

    if need_scan:
        print(f"[INFO] 正在扫描模板 '{tpl_path}' ...")
        try:
            # 这里的 run_extraction_task 来自 ppt_extractor.py
            # 它可以正确提取 rich_details (前提是你更新了 extractor)
            run_extraction_task(tpl_path, json_path)
        except Exception as e:
            print(f"[FATAL] 扫描失败: {e}")
            return

    # --- Step 2: 配置参数 ---
    print("\n[STEP 2] 生成配置")
    topic = get_input("请输入演示文稿主题 (Topic)")

    print("\n[目标语言] 1.中文 2.English 3.Russian 4.Japanese")
    l_map = {"1": "Chinese", "2": "English", "3": "Russian", "4": "Japanese"}
    lang_choice = input("请选择 [1]: ").strip()
    lang = l_map.get(lang_choice, "Chinese")

    # --- Step 3: 大纲来源 ---
    print("\n[STEP 3] 大纲来源")
    print("1. 读取本地 Markdown 文件")
    print("2. AI 自动生成大纲")
    mode = input("请选择 [1]: ").strip()

    md_file = None
    ai_instr = ""

    if mode == "2":
        ai_instr = input("请输入 AI 生成指令 (可选): ").strip()
    else:
        while True:
            f = get_input("Markdown 文件路径", "outline.md")
            if os.path.exists(f):
                md_file = f
                break
            print("找不到该文件，请重试。")

    # --- Step 4: 输出设置 ---
    default_out = f"{topic}.pptx" if topic else "final_output.pptx"
    # 注意：这里我们只接收一个基础文件名，具体的重名处理 (v1, v2) 交给 Filler 内部处理
    out_file = get_input("输出文件名", default_out)

    # --- Step 5: 执行生成 ---
    print("\n[STEP 4] 启动生成引擎...")
    try:
        # 初始化填充器 (使用之前的 Pure White Mode + Smart Save 版本)
        filler = PPTStrictFiller(tpl_path, json_path)

        # 运行生成
        filler.run(topic, lang, out_file, md_file, ai_instr)

    except Exception as e:
        print(f"\n[FATAL] 程序崩溃: {e}")
        import traceback
        traceback.print_exc()
        print("\n建议: 请尝试删除所有的 .json 缓存文件后重试。")


if __name__ == "__main__":
    main()