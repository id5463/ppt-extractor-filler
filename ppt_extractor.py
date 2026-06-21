import os
import json
import zipfile
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from shared_config import Config, PromptLoader, AIUtils, client, logger


class PPTProposer:
    def __init__(self, path):
        if not os.path.exists(path): raise FileNotFoundError(path)
        if not zipfile.is_zipfile(path):
            raise ValueError(f"文件 '{path}' 不是有效的PPTX文件（ZIP格式错误）")
        self.prs = Presentation(path)
        self.W = self.prs.slide_width.pt
        self.H = self.prs.slide_height.pt

    def _get_norm_rect(self, shape):
        """Get [x, y, w, h] normalized to 0.0-1.0"""
        try:
            return [
                round(shape.left / self.W, 4), round(shape.top / self.H, 4),
                round(shape.width / self.W, 4), round(shape.height / self.H, 4)
            ]
        except:
            return [0.0, 0.0, 0.0, 0.0]

    def _extract_font_details(self, run):
        """
        [关键] 提取详细的字体样式
        """
        size = run.font.size.pt if run.font.size else 18.0
        return {
            "family": run.font.name or "Default",
            "size": round(size, 1),
            "bold": bool(run.font.bold),
            "italic": bool(run.font.italic),
            # 颜色我们提取出来，但现在的Filler为了配合白底可能会强制改黑，这没事
            "color": str(run.font.color.rgb) if (run.font.color and run.font.color.type == 1) else "Auto"
        }

    def _iter_recursive(self, shapes):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from self._iter_recursive(shape.shapes)
            else:
                yield shape

    def get_slide_context(self, idx):
        slide = self.prs.slides[idx]
        data = {"slide_index": idx, "text_objects": [], "visual_objects": []}

        txt_counter = 0
        img_counter = 0

        for shape in self._iter_recursive(slide.shapes):
            rect = self._get_norm_rect(shape)

            # --- Text Objects ---
            if shape.has_text_frame and shape.text.strip():
                full_text = ""
                rich_content = []

                # 安全获取段落
                paragraphs = getattr(shape.text_frame, 'paragraphs', [])
                for p_idx, p in enumerate(paragraphs):
                    for r in p.runs:
                        t = r.text
                        if not t: continue
                        full_text += t
                        style = self._extract_font_details(r)
                        token_type = "SPACE" if t.strip() == "" else "TEXT"
                        rich_content.append({"type": token_type, "content": t, "style": style})

                    if p_idx < len(paragraphs) - 1:
                        rich_content.append({"type": "NEWLINE", "content": "\n"})
                        full_text += "\n"

                if full_text.strip():
                    data["text_objects"].append({
                        "id": f"txt_{txt_counter}",
                        "raw_text": full_text,
                        "geometry": rect,
                        "rich_details": rich_content # 必须保留，供Filler使用
                    })
                    txt_counter += 1

            # --- Table Objects ---
            elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                t_txt = []
                try:
                    t_txt = [cell.text_frame.text.strip() for row in shape.table.rows for cell in row.cells if
                             cell.text_frame.text.strip()]
                except:
                    pass

                if t_txt:
                    data["text_objects"].append({
                        "id": f"txt_{txt_counter}",
                        "raw_text": " | ".join(t_txt),
                        "geometry": rect,
                        "rich_details": [{"type": "TABLE", "content": "Table Data"}]
                    })
                    txt_counter += 1

            # --- Visual Objects ---
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE or \
                    (shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.PICTURE):

                data["visual_objects"].append({
                    "id": f"img_{img_counter}",
                    "geometry": rect,
                    "is_placeholder": shape.is_placeholder
                })
                img_counter += 1

        return data

    def count(self):
        return len(self.prs.slides)


class SlideAuditor:
    def audit(self, context):
        if not context["text_objects"]: return {"page_type": "EMPTY", "blocks": {}}
        prompt = PromptLoader.load(Config.FILE_EXT, "slide_analysis")

        payload = []
        for obj in context["text_objects"]:
            details = obj.get("rich_details", [])
            ref_size = details[0].get("style", {}).get("size", 18.0) if details else 18.0

            payload.append({
                "id": obj["id"],
                "text": obj["raw_text"][:100],
                "avg_size": ref_size,
                "geometry": obj["geometry"]
            })

        try:
            res = client.chat.completions.create(
                model=Config.MODEL_NAME,
                messages=[{"role": "system", "content": prompt}, {"role": "user", "content": json.dumps(payload)}],
                temperature=0.0, response_format={"type": "json_object"}
            )
            return AIUtils.safe_json_parse(res.choices[0].message.content) or {}
        except Exception as e:
            logger.error(f"Audit Error: {e}")
            return {}


def run_extraction_task(ppt_path, output_json_path):
    print(f"[INFO] Initializing Rich-Text Scanner: {ppt_path}")
    proposer = PPTProposer(ppt_path)
    auditor = SlideAuditor()
    results = []

    total = proposer.count()
    for i in range(total):
        print(f"[INFO] Scanning Slide {i + 1}/{total}...", end="\r")
        ctx = proposer.get_slide_context(i)
        ai_res = auditor.audit(ctx)

        page_type = ai_res.get("page_type", "CONTENT_LIST")
        ai_blocks = ai_res.get("blocks", {})

        final_text = []
        for obj in ctx["text_objects"]:
            rank = ai_blocks.get(obj["id"], {}).get("rank", 3)
            final_text.append({
                "id": obj["id"],
                "text": obj["raw_text"],
                "structure": {"rank": rank},
                "geometry": obj["geometry"],

                "rich_details": obj["rich_details"]
            })

        results.append({
            "index": i,
            "type": page_type,
            "text_elements": final_text,
            "visual_elements": ctx["visual_objects"]
        })

    print(f"\n[SUCCESS] Extraction complete. Saved to {output_json_path}")
    with open(output_json_path, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)