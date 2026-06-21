import os
import json
import re
import requests
import urllib3
import time
from io import BytesIO
from PIL import Image  # 必须安装: pip install pillow
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from shared_config import Config, PromptLoader, AIUtils, client, logger

# 屏蔽 SSL 证书校验相关的警告
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


class PPTStrictFiller:
    def __init__(self, template_path, structure_path):
        """
        [Pure White Mode 核心初始化]
        template_path: 仅作为接口参数保留，不读取其内容，防止旧模板坏基因污染。
        structure_path: 存储了 template_extractor 解析出来的 JSON 结构数据。
        """
        # 1. 内存中新建全新 PPT
        self.prs = Presentation()
        # 2. 设置标准宽屏比例 16:9 (13.333 x 7.5 英寸)
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)

        # 3. 加载解析后的结构数据
        with open(structure_path, 'r', encoding='utf-8') as f:
            self.structure_data = json.load(f)
            # 严格按照 slide_index 排序，确保生成顺序正确
            self.structure_data.sort(key=lambda x: x.get("index", 0))

    # ==========================================
    #  核心安全修复模块 (防范文件损坏)
    # ==========================================

    def _clean_text(self, text):
        """
        [致命伤修复] 过滤非法 XML 字符。
        AI 生成内容经常包含 XML 1.0 不允许的低位控制字符（如 \x08, \x0b 等）。
        这些字符进入 .rels 或 slide.xml 会导致 PowerPoint 报错“文件损坏”。
        """
        if not text: return ""
        text = str(text)
        # 允许的字符：\n (0A), \r (0D), \t (09)，其余 00-1F 范围的控制字符全部剔除
        return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)

    def _is_valid_image(self, data):
        """
        [核心校验] 验证二进制流是否为真实有效的图片。
        防止搜索结果下载到 403 错误的 HTML 页面并强行存入 PPT 导致压缩包损坏。
        """
        try:
            img = Image.open(BytesIO(data))
            img.verify()
            return True
        except:
            return False

    # ==========================================
    #  图片增强模块 (Super Image Fetcher)
    # ==========================================

    def _fetch_image(self, query):
        """
        [增强版] 搜图逻辑：
        1. 尝试原图 -> 2. PIL 校验 -> 3. 失败则尝试 Google 快照 -> 4. 校验 -> 5. 轮询下一张
        """
        if not Config.SERPER_KEY or not query: return None
        try:
            url = "https://google.serper.dev/images"
            # 拿到 5 张图作为弹药库
            payload = json.dumps({"q": query, "num": 5, "aspect_ratio": "16:9"})
            headers = {'X-API-KEY': Config.SERPER_KEY, 'Content-Type': 'application/json'}
            res = requests.post(url, headers=headers, data=payload, timeout=10).json()

            # 伪装 Chrome 浏览器请求头
            download_headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36"
            }

            if "images" in res and res["images"]:
                for img_item in res["images"]:
                    # --- Plan A: 尝试原图 ---
                    try:
                        img_url = img_item["imageUrl"]
                        r = requests.get(img_url, headers=download_headers, timeout=5, verify=False)
                        if r.status_code == 200 and self._is_valid_image(r.content):
                            return r.content
                    except:
                        pass

                    # --- Plan B: 尝试谷歌快照 (极其稳定) ---
                    try:
                        if "thumbnailUrl" in img_item:
                            thumb_url = img_item["thumbnailUrl"]
                            r = requests.get(thumb_url, headers=download_headers, timeout=5, verify=False)
                            if r.status_code == 200 and self._is_valid_image(r.content):
                                return r.content
                    except:
                        pass
                print(f"      [WARN] 5张搜索结果均下载失败或格式非法: {query}")
        except Exception as e:
            logger.error(f"Serper API 请求异常: {e}")
        return None

    # ==========================================
    #  大纲与辅助逻辑 (完全复原)
    # ==========================================

    def _parse_markdown(self, filepath):
        """解析 Markdown 文件中的层级大纲"""
        titles = []
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                for line in f:
                    # 匹配 # 1. 标题 这种带层级的格式
                    match = re.search(r'^#+.*?(?:\d+).*?[:：-]\s*(.*)', line.strip())
                    if match:
                        titles.append(match.group(1).strip())

            # 兜底：如果第一种正则失效，提取所有 # 开头的行
            if not titles:
                with open(filepath, 'r', encoding='utf-8') as f:
                    for line in f:
                        if line.strip().startswith("#"):
                            titles.append(line.strip().lstrip("#").strip())
        except Exception as e:
            logger.error(f"Markdown 解析失败: {e}")
        return titles

    def _generate_ai_outline(self, topic, instructions, language, count):
        """调用 AI 生成演示文稿大纲"""
        prompt = PromptLoader.load(Config.FILE_GEN, "outline_planner", slide_count=count, language=language)
        user_msg = f"TOPIC: {topic}\nEXTRA: {instructions}"
        try:
            res = client.chat.completions.create(
                model=Config.MODEL_NAME,
                messages=[{"role": "system", "content": prompt}, {"role": "user", "content": user_msg}],
                temperature=0.7, response_format={"type": "json_object"}
            )
            data = AIUtils.safe_json_parse(res.choices[0].message.content)
            if isinstance(data, list): return data
            if isinstance(data, dict): return list(data.values())[0]
            return []
        except Exception as e:
            logger.error(f"AI 大纲生成失败: {e}")
            return []

    def _adapt_outline(self, raw, target):
        """确保大纲长度与提取到的幻灯片数量对齐"""
        if not raw: return [f"Part {i + 1}" for i in range(target)]
        if len(raw) >= target:
            return raw[:target]
        else:
            return raw + [f"Appendix {i + 1}" for i in range(len(raw), target)]

    # ==========================================
    #  核心渲染引擎 (Absolute Rebuild)
    # ==========================================

    def _parse_original_styles(self, rich_details):
        """[恢复] 将扁平的 rich_details 映射回按段落组织的样式结构"""
        paragraphs_styles = []
        current_para = []
        for item in rich_details:
            if item["type"] == "NEWLINE":
                paragraphs_styles.append(current_para)
                current_para = []
            elif item["type"] == "TEXT":
                if "style" in item:
                    current_para.append(item["style"])

        # 处理最后一段
        if current_para or (not paragraphs_styles):
            paragraphs_styles.append(current_para)
        return paragraphs_styles

    def _add_clean_slide(self):
        """[Pure White Mode] 寻找空白布局并强制清理所有占位符"""
        try:
            # 尝试寻找索引为 6 的空白布局 ( python-pptx 默认模版中 6 通常是 Blank)
            layout = self.prs.slide_layouts[6] if len(self.prs.slide_layouts) > 6 else self.prs.slide_layouts[0]
        except:
            layout = self.prs.slide_layouts[0]

        slide = self.prs.slides.add_slide(layout)

        # 暴力清理：移除页面上所有自带的形状、框、页码等，保证纯白背景
        for shape in list(slide.shapes):
            try:
                sp_element = shape.element
                if sp_element.getparent() is not None:
                    sp_element.getparent().remove(sp_element)
            except:
                pass
        return slide

    def _reconstruct_text_block(self, slide, element, ai_content):
        """绝对坐标画框 + 样式逐行克隆 + 字符清洗安全化"""
        rect = element.get("geometry", [0, 0, 0, 0])
        # 过滤掉非法的几何信息
        if rect == [0, 0, 0, 0]: return

        # 绝对坐标转换 + 几何尺寸保护 (防止 0 宽高导致渲染崩溃)
        l = self.prs.slide_width * rect[0]
        t = self.prs.slide_height * rect[1]
        w = max(Inches(0.1), self.prs.slide_width * rect[2])
        h = max(Inches(0.1), self.prs.slide_height * rect[3])

        txBox = slide.shapes.add_textbox(l, t, w, h)
        tf = txBox.text_frame
        tf.word_wrap = True  # 开启自动换行防止内容溢出损坏页面

        # 提取并分段样式
        rich_details = element.get("rich_details", [])
        original_styles = self._parse_original_styles(rich_details)

        tf.clear()

        # [核心修复] 清洗并分行文本
        clean_content = self._clean_text(ai_content)
        lines = [line.strip() for line in clean_content.split('\n') if line.strip()]
        if not lines: lines = [clean_content]

        for i, line_text in enumerate(lines):
            # 第一个段落由 TextFrame 自带，之后的用 add_paragraph
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = line_text

            # 样式映射逻辑 (样式索引保护)
            style_idx = min(i, len(original_styles) - 1)
            if style_idx >= 0 and original_styles:
                para_styles = original_styles[style_idx]
                base_style = para_styles[0] if para_styles else {}

                try:
                    # 1. 字号安全保护
                    raw_size = base_style.get("size", 18.0)
                    p.font.size = Pt(max(6, min(100, float(raw_size))))

                    # 2. 字形克隆
                    p.font.bold = bool(base_style.get("bold", False))
                    p.font.italic = bool(base_style.get("italic", False))

                    # 3. 字体名保护 (防止 'Default' 这种非标准名称导致报错)
                    fam = base_style.get("family", "Arial")
                    if not fam or fam.lower() in ["default", "body", "none"]:
                        fam = "Arial"
                    p.font.name = fam

                    # 4. 强制黑字 (Pure White Mode 核心设定)
                    p.font.color.rgb = RGBColor(0, 0, 0)

                    # 5. 对齐方式恢复
                    if "alignment" in base_style:
                        amap = {"CENTER": PP_ALIGN.CENTER, "RIGHT": PP_ALIGN.RIGHT, "JUSTIFY": PP_ALIGN.JUSTIFY}
                        if base_style["alignment"] in amap:
                            p.alignment = amap[base_style["alignment"]]
                except Exception as e:
                    # 样式设置失败时不应中断生成
                    pass

    # ==========================================
    #  主执行流程
    # ==========================================

    def run(self, topic, language, output_file, outline_file=None, ai_instructions=""):
        slide_count = len(self.structure_data)

        # 1. 确定大纲来源
        if outline_file:
            raw = self._parse_markdown(outline_file)
            print(f"[INFO] 已从本地 Markdown 文件成功导入大纲。")
        else:
            raw = self._generate_ai_outline(topic, ai_instructions, language, slide_count)
            print(f"[INFO] AI 大纲生成任务已完成。")

        outline = self._adapt_outline(raw, slide_count)
        prompt_tpl = PromptLoader.load(Config.FILE_GEN, "strict_filler")

        print(f"\n[INFO] 正在启动重建引擎 (Smart Security v8.8)...")

        # 2. 逐页重建
        for i, slide_data in enumerate(self.structure_data):
            sub_topic = outline[i]
            print(f"   进度: [{i + 1}/{slide_count}] 正在重写: {sub_topic}...", end="\r")

            # 创建一张洗白后的空白页
            slide = self._add_clean_slide()

            # 文本与视觉元素分类
            text_elements = slide_data.get("text_elements", [])
            visuals = slide_data.get("visual_elements", [])
            has_visuals = len(visuals) > 0

            # 构造 AI 约束槽位
            text_slots = []
            for el in text_elements:
                orig_t = el.get("text", "")
                text_slots.append({
                    "id": el["id"],
                    "limit_desc": f"EXACTLY {len(orig_t)} characters. Role: {el.get('structure', {}).get('rank', 3)}",
                    "target_len": len(orig_t)
                })

            # AI 内容生成逻辑
            ai_resp = {}
            if text_slots or has_visuals:
                # 失败重试机制
                for attempt in range(3):
                    try:
                        sys_prompt = prompt_tpl.replace("{topic}", topic).replace("{language}", language).replace(
                            "{sub_topic}", sub_topic)
                        payload = {"text_slots": text_slots}
                        if has_visuals: payload["image_instruction"] = "Generate precise English search query."

                        res = client.chat.completions.create(
                            model=Config.MODEL_NAME,
                            messages=[{"role": "system", "content": sys_prompt},
                                      {"role": "user", "content": json.dumps(payload)}],
                            temperature=0.7, response_format={"type": "json_object"}
                        )
                        temp_resp = AIUtils.safe_json_parse(res.choices[0].message.content)
                        if temp_resp:
                            ai_resp = temp_resp
                            break
                    except:
                        time.sleep(1)  # 短暂重试延迟

            # --- 阶段 A: 重构文本 ---
            updates = ai_resp.get("text_slots", {})
            for el in text_elements:
                sid = el["id"]
                # 即使 AI 没返回，也清洗提取到的原始文本，确保文件不损坏
                final_content = updates.get(sid) or el.get("text", " ")
                self._reconstruct_text_block(slide, el, final_content)

            # --- 阶段 B: 重构图片 (带有 PIL 验证的增强搜索) ---
            img_query = ai_resp.get("image_query")
            if has_visuals and img_query:
                img_bytes = self._fetch_image(img_query)
                if img_bytes:
                    v_el = visuals[0]  # 默认处理页面第一个视觉容器
                    geo = v_el.get("geometry", [0, 0, 0.5, 0.5])
                    try:
                        slide.shapes.add_picture(
                            BytesIO(img_bytes),
                            self.prs.slide_width * geo[0],
                            self.prs.slide_height * geo[1],
                            self.prs.slide_width * geo[2],
                            self.prs.slide_height * geo[3]
                        )
                    except Exception as e:
                        logger.warning(f"图片插入失败 (跳过): {e}")

        # 3. 智能保存 (解决文件被占用问题)
        base_name, ext = os.path.splitext(output_file)
        counter = 0
        while True:
            current_path = output_file if counter == 0 else f"{base_name}_{counter}{ext}"
            try:
                self.prs.save(current_path)
                print(f"\n[SUCCESS] 生成完毕！安全保存至: {current_path}")
                break
            except PermissionError:
                counter += 1
                print(f"\n[WARN] 目标文件被占用，尝试生成副本: {base_name}_{counter}{ext}")
            except Exception as e:
                print(f"\n[FATAL] 保存过程中遇到无法恢复的错误: {e}")
                break