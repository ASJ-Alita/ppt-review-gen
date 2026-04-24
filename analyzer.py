#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT智能点评系统 - 核心分析引擎
负责PPT解析、内容分析、评分计算、报告生成
"""

import json
import os
import re
from datetime import datetime
from config import (
    ANALYSIS_DIMENSIONS, DEFAULT_WEIGHTS, TYPE_WEIGHTS,
    EVALUATION_RULES, DEMO_REVIEWS, COLORS, get_score_color
)


class PPTAnalyzer:
    """PPT分析器类"""

    def __init__(self, data_dir="data"):
        """初始化分析器"""
        self.data_dir = data_dir
        self.reviews_file = os.path.join(data_dir, "reviews.json")
        self.ensure_data_dir()

    def ensure_data_dir(self):
        """确保数据目录存在"""
        if not os.path.exists(self.data_dir):
            os.makedirs(self.data_dir)

    def load_reviews(self):
        """加载历史点评"""
        if os.path.exists(self.reviews_file):
            try:
                with open(self.reviews_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                return []
        return []

    def save_reviews(self, reviews):
        """保存点评记录"""
        try:
            with open(self.reviews_file, 'w', encoding='utf-8') as f:
                json.dump(reviews, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"保存失败: {e}")
            return False

    def parse_ppt(self, file_path):
        """解析PPT文件

        Args:
            file_path: PPT文件路径

        Returns:
            解析结果字典
        """
        result = {
            "success": False,
            "title": "",
            "slide_count": 0,
            "slides": [],
            "images_count": 0,
            "tables_count": 0,
            "charts_count": 0,
            "total_text_length": 0,
            "texts_per_slide": [],
            "has_cover": False,
            "has_toc": False,
            "has_summary": False,
            "structure_issues": [],
            "content_issues": [],
            "design_issues": [],
            "error": None
        }

        try:
            # 尝试导入python-pptx
            from pptx import Presentation
            from pptx.util import Inches, Pt
            from pptx.enum.shapes import MSO_SHAPE_TYPE

            # 打开PPT
            prs = Presentation(file_path)

            result["success"] = True
            result["slide_count"] = len(prs.slides)
            result["title"] = os.path.basename(file_path)

            # 分析每一页
            for i, slide in enumerate(prs.slides):
                slide_info = {
                    "index": i + 1,
                    "title": "",
                    "text_content": "",
                    "images": 0,
                    "tables": 0,
                    "charts": 0,
                    "text_length": 0,
                    "shape_count": len(slide.shapes)
                }

                # 提取文本和形状
                text_parts = []
                for shape in slide.shapes:
                    # 获取标题
                    if shape.has_text_frame:
                        if not slide_info["title"] and shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
                            if shape.placeholder_format.type == 1:  # TITLE
                                slide_info["title"] = shape.text_frame.text.strip()

                        # 收集文本
                        for paragraph in shape.text_frame.paragraphs:
                            for run in paragraph.runs:
                                if run.text.strip():
                                    text_parts.append(run.text.strip())

                    # 统计图表类型
                    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        slide_info["images"] += 1
                        result["images_count"] += 1
                    elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                        slide_info["tables"] += 1
                        result["tables_count"] += 1
                    elif hasattr(shape, 'chart') and shape.chart:
                        slide_info["charts"] += 1
                        result["charts_count"] += 1

                # 合并文本
                slide_info["text_content"] = " ".join(text_parts)
                slide_info["text_length"] = len(slide_info["text_content"])
                result["total_text_length"] += slide_info["text_length"]
                result["texts_per_slide"].append(slide_info["text_length"])

                # 检查页面类型
                slide_title = slide_info["title"].lower()

                # 封面检测
                if i == 0 or "封面" in slide_title or "首页" in slide_title:
                    result["has_cover"] = True

                # 目录检测
                if "目录" in slide_title or "agenda" in slide_title or "议程" in slide_title:
                    result["has_toc"] = True

                # 总结页检测
                if "总结" in slide_title or "回顾" in slide_title or "谢谢" in slide_title:
                    result["has_summary"] = True

                result["slides"].append(slide_info)

            # 分析结构问题
            if not result["has_cover"]:
                result["structure_issues"].append("缺少封面页")
            if not result["has_toc"]:
                result["structure_issues"].append("缺少目录/议程页")
            if not result["has_summary"]:
                result["structure_issues"].append("缺少总结页")

            if result["slide_count"] < 5:
                result["structure_issues"].append("幻灯片数量偏少，建议增加内容深度")
            elif result["slide_count"] > 50:
                result["structure_issues"].append("幻灯片数量较多，建议精简")

            # 分析内容问题
            avg_text = result["total_text_length"] / max(result["slide_count"], 1)
            if avg_text > 300:
                result["content_issues"].append("部分页面文字量偏多，建议提炼要点")

            # 检查图片使用
            if result["images_count"] < result["slide_count"] / 3:
                result["design_issues"].append("建议增加图片、图标等视觉元素")

            return result

        except ImportError:
            result["error"] = "请先安装 python-pptx 库：pip install python-pptx"
            return result
        except Exception as e:
            result["error"] = f"解析失败: {str(e)}"
            return result

    def analyze(self, parse_result, ppt_type="其他"):
        """分析PPT

        Args:
            parse_result: 解析结果
            ppt_type: PPT类型

        Returns:
            分析结果
        """
        if not parse_result["success"]:
            return {
                "success": False,
                "error": parse_result.get("error", "解析失败")
            }

        # 获取权重
        weights = TYPE_WEIGHTS.get(ppt_type, DEFAULT_WEIGHTS)

        # 计算各项分数
        scores = self._calculate_scores(parse_result, weights)

        # 生成总结
        summary = self._generate_summary(scores, parse_result)

        # 生成优势
        strengths = self._generate_strengths(scores, parse_result)

        # 生成建议
        suggestions = self._generate_suggestions(scores, parse_result)

        # 计算总分
        overall_score = sum(scores[k] * weights[k] for k in scores)

        return {
            "success": True,
            "ppt_type": ppt_type,
            "scores": scores,
            "weights": weights,
            "overall_score": round(overall_score, 1),
            "summary": summary,
            "strengths": strengths,
            "suggestions": suggestions,
            "slide_count": parse_result["slide_count"],
            "structure_issues": parse_result.get("structure_issues", []),
            "content_issues": parse_result.get("content_issues", []),
            "design_issues": parse_result.get("design_issues", [])
        }

    def _calculate_scores(self, parse_result, weights):
        """计算各项分数"""
        scores = {}

        # 1. 结构设计分数
        structure_score = 70
        if parse_result["has_cover"]:
            structure_score += 5
        if parse_result["has_toc"]:
            structure_score += 5
        if parse_result["has_summary"]:
            structure_score += 5

        # 根据幻灯片数量调整
        slide_count = parse_result["slide_count"]
        if 10 <= slide_count <= 30:
            structure_score += 5
        elif slide_count < 10:
            structure_score -= 5

        # 检查章节过渡
        has_transitions = any(
            "过渡" in s.get("title", "").lower() or
            "section" in s.get("title", "").lower()
            for s in parse_result["slides"][1:-1]
        )
        if has_transitions:
            structure_score += 5

        scores["structure"] = min(100, structure_score)

        # 2. 内容质量分数
        content_score = 70

        # 检查平均文字量
        avg_text = parse_result["total_text_length"] / max(slide_count, 1)
        if avg_text < 150:
            content_score += 10
        elif avg_text > 300:
            content_score -= 10

        # 检查标题质量
        titled_slides = sum(1 for s in parse_result["slides"] if s.get("title"))
        if titled_slides / slide_count > 0.8:
            content_score += 5

        # 检查数据支撑
        if parse_result["tables_count"] + parse_result["charts_count"] > 0:
            content_score += 10

        scores["content"] = min(100, content_score)

        # 3. 视觉设计分数
        design_score = 70

        # 图片丰富度
        image_ratio = parse_result["images_count"] / max(slide_count, 1)
        if image_ratio > 0.5:
            design_score += 10
        elif image_ratio > 0.2:
            design_score += 5

        # 文字量控制
        if avg_text < 200:
            design_score += 5
        elif avg_text > 400:
            design_score -= 5

        # 形状使用
        shapes_per_slide = sum(s["shape_count"] for s in parse_result["slides"]) / slide_count
        if shapes_per_slide > 5:
            design_score += 5

        scores["design"] = min(100, design_score)

        # 4. 数据呈现分数
        data_score = 70

        if parse_result["charts_count"] > 0:
            data_score += 10
        if parse_result["tables_count"] > 0:
            data_score += 5

        # 数据页占比
        data_pages = parse_result["tables_count"] + parse_result["charts_count"]
        if data_pages / slide_count > 0.2:
            data_score += 5

        scores["data"] = min(100, data_score)

        # 5. 演讲辅助分数
        delivery_score = 70

        # 适当的幻灯片数量
        if 10 <= slide_count <= 40:
            delivery_score += 10
        elif slide_count > 50:
            delivery_score -= 10

        # 每页文字量适中
        if 50 < avg_text < 200:
            delivery_score += 10

        # 有关键信息突出
        has_bullets = sum(1 for s in parse_result["slides"]
                          if s["text_length"] > 0 and s["text_length"] < 300)
        if has_bullets / slide_count > 0.7:
            delivery_score += 5

        scores["delivery"] = min(100, delivery_score)

        # 四舍五入
        for k in scores:
            scores[k] = round(scores[k])

        return scores

    def _generate_summary(self, scores, parse_result):
        """生成总结"""
        overall = sum(scores.values()) / len(scores)
        slide_count = parse_result["slide_count"]

        summaries = []

        if overall >= 85:
            summaries.append("整体表现优秀，PPT结构完整、内容充实、设计精美。")
        elif overall >= 75:
            summaries.append("整体表现良好，结构清晰、内容合理，可进一步优化。")
        elif overall >= 60:
            summaries.append("整体表现一般，建议在结构和内容上加强。")
        else:
            summaries.append("整体表现有待提升，建议全面优化PPT设计。")

        if slide_count < 10:
            summaries.append(f"当前共{slide_count}页，内容相对精简。")
        elif slide_count > 40:
            summaries.append(f"当前共{slide_count}页，内容较为丰富，建议考虑精简。")
        else:
            summaries.append(f"当前共{slide_count}页，数量适中。")

        return " ".join(summaries)

    def _generate_strengths(self, scores, parse_result):
        """生成优势"""
        strengths = []

        # 检查高分项
        if scores["structure"] >= 80:
            if parse_result["has_cover"]:
                strengths.append("✅ 封面设计完整专业")
            if parse_result["has_toc"]:
                strengths.append("✅ 目录/议程页清晰")
            if parse_result["has_summary"]:
                strengths.append("✅ 总结页完善")
            if not parse_result["structure_issues"]:
                strengths.append("✅ 结构完整，逻辑清晰")

        if scores["content"] >= 80:
            if parse_result["tables_count"] + parse_result["charts_count"] > 0:
                strengths.append("✅ 内容有数据支撑")
            strengths.append("✅ 内容精炼，要点突出")

        if scores["design"] >= 80:
            if parse_result["images_count"] > parse_result["slide_count"] / 3:
                strengths.append("✅ 视觉元素丰富")
            strengths.append("✅ 页面设计美观大方")

        if scores["data"] >= 80:
            if parse_result["charts_count"] > 0:
                strengths.append("✅ 图表使用恰当专业")
            if parse_result["tables_count"] > 0:
                strengths.append("✅ 数据表格清晰易读")

        if scores["delivery"] >= 80:
            strengths.append("✅ 适合演讲者使用")
            strengths.append("✅ 节奏把控合理")

        # 默认优势
        if not strengths:
            strengths.append("📋 基本框架完整")
            if parse_result["slide_count"] > 0:
                strengths.append("📝 内容覆盖面广")

        return strengths[:5]  # 最多5条

    def _generate_suggestions(self, scores, parse_result):
        """生成建议"""
        suggestions = []

        # 根据低分项生成建议
        if scores["structure"] < 80:
            if not parse_result["has_cover"]:
                suggestions.append("💡 建议增加封面页，包含标题、副标题、日期等信息")
            if not parse_result["has_toc"]:
                suggestions.append("💡 建议增加目录页，帮助观众了解整体框架")
            if not parse_result["has_summary"]:
                suggestions.append("💡 建议增加总结页，回顾核心要点")
            suggestions.append("💡 建议增加章节过渡页，让演讲更流畅")

        if scores["content"] < 80:
            avg_text = parse_result["total_text_length"] / max(parse_result["slide_count"], 1)
            if avg_text > 200:
                suggestions.append("💡 建议精简每页文字，提炼核心要点")
            if parse_result["tables_count"] + parse_result["charts_count"] == 0:
                suggestions.append("💡 建议增加数据图表，让内容更有说服力")
            suggestions.append("💡 建议统一标题风格，增强可读性")

        if scores["design"] < 80:
            if parse_result["images_count"] < parse_result["slide_count"] / 3:
                suggestions.append("💡 建议增加图片、图标等视觉元素")
            suggestions.append("💡 注意配色统一，避免过于花哨")
            suggestions.append("💡 保持适当的留白，不要堆砌过多内容")

        if scores["data"] < 75:
            if parse_result["charts_count"] == 0:
                suggestions.append("💡 建议增加图表，让数据更直观")
            if parse_result["tables_count"] == 0:
                suggestions.append("💡 可以用表格呈现对比性内容")
            suggestions.append("💡 复杂图表建议配合解读说明")

        if scores["delivery"] < 75:
            if parse_result["slide_count"] > 40:
                suggestions.append("💡 建议精简内容，控制演讲时间")
            suggestions.append("💡 每页突出1-2个核心观点即可")
            suggestions.append("💡 关键数据建议配合口头解读")

        # 默认建议
        if not suggestions:
            suggestions.append("💡 继续保持当前优点")
            suggestions.append("💡 可考虑增加互动环节设计")

        return suggestions[:5]  # 最多5条

    def save_review(self, title, ppt_type, analysis_result, file_name=""):
        """保存点评记录"""
        reviews = self.load_reviews()

        review = {
            "id": datetime.now().strftime("%Y%m%d%H%M%S"),
            "title": title,
            "type": ppt_type,
            "file_name": file_name,
            "slide_count": analysis_result["slide_count"],
            "scores": analysis_result["scores"],
            "overall_score": analysis_result["overall_score"],
            "summary": analysis_result["summary"],
            "strengths": analysis_result["strengths"],
            "suggestions": analysis_result["suggestions"],
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M")
        }

        reviews.insert(0, review)

        # 只保留最近100条
        if len(reviews) > 100:
            reviews = reviews[:100]

        self.save_reviews(reviews)
        return review

    def delete_review(self, review_id):
        """删除点评记录"""
        reviews = self.load_reviews()
        reviews = [r for r in reviews if r.get("id") != review_id]
        return self.save_reviews(reviews)

    def get_review(self, review_id):
        """获取单条点评"""
        reviews = self.load_reviews()
        for r in reviews:
            if r.get("id") == review_id:
                return r
        return None

    def inject_demo_data(self):
        """注入演示数据"""
        reviews = self.load_reviews()

        # 检查是否已有演示数据
        existing_ids = [r.get("id") for r in reviews]
        demo_ids = [d["id"] for d in DEMO_REVIEWS]

        # 如果演示数据已存在，不重复添加
        if any(did in existing_ids for did in demo_ids):
            return False, "演示数据已存在"

        # 添加演示数据
        for demo in DEMO_REVIEWS:
            reviews.insert(0, demo)

        self.save_reviews(reviews)
        return True, f"成功注入 {len(DEMO_REVIEWS)} 条演示数据"

    def generate_html_report(self, analysis_result, title="PPT智能点评报告"):
        """生成HTML报告"""
        scores = analysis_result["scores"]
        weights = analysis_result["weights"]

        # 雷达图数据
        dimensions = ["结构设计", "内容质量", "视觉设计", "数据呈现", "演讲辅助"]
        score_values = [scores["structure"], scores["content"], scores["design"],
                        scores["data"], scores["delivery"]]

        # 雷达图SVG
        radar_svg = self._generate_radar_svg(dimensions, score_values)

        html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{title}</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{
            font-family: "Microsoft YaHei", "PingFang SC", -apple-system, sans-serif;
            background: #f5f7fa;
            color: #1f2937;
            line-height: 1.6;
            padding: 20px;
        }}
        .container {{ max-width: 900px; margin: 0 auto; }}
        .header {{
            background: linear-gradient(135deg, #2563EB, #1D4ED8);
            color: white;
            padding: 30px;
            border-radius: 12px 12px 0 0;
            text-align: center;
        }}
        .header h1 {{ font-size: 24px; margin-bottom: 10px; }}
        .header .subtitle {{ opacity: 0.9; font-size: 14px; }}
        .card {{
            background: white;
            margin-bottom: 20px;
            border-radius: 12px;
            padding: 24px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.08);
        }}
        .score-overview {{
            display: flex;
            align-items: center;
            gap: 30px;
        }}
        .main-score {{
            text-align: center;
            padding: 20px;
        }}
        .main-score .number {{
            font-size: 56px;
            font-weight: bold;
            color: {get_score_color(analysis_result["overall_score"])};
        }}
        .main-score .label {{ color: #6B7280; font-size: 14px; }}
        .score-bars {{ flex: 1; }}
        .score-bar {{
            margin-bottom: 12px;
        }}
        .score-bar .label {{
            display: flex;
            justify-content: space-between;
            margin-bottom: 4px;
            font-size: 13px;
        }}
        .score-bar .bar {{
            height: 8px;
            background: #E5E7EB;
            border-radius: 4px;
            overflow: hidden;
        }}
        .score-bar .fill {{
            height: 100%;
            border-radius: 4px;
            transition: width 0.5s ease;
        }}
        .radar-section {{
            display: flex;
            gap: 30px;
            align-items: center;
        }}
        .radar-chart {{
            flex: 0 0 280px;
        }}
        .dimensions {{
            flex: 1;
        }}
        .dimension-item {{
            display: flex;
            align-items: center;
            gap: 12px;
            padding: 12px 0;
            border-bottom: 1px solid #f3f4f6;
        }}
        .dimension-item:last-child {{ border-bottom: none; }}
        .dimension-icon {{ font-size: 20px; }}
        .dimension-info {{ flex: 1; }}
        .dimension-name {{ font-weight: 500; }}
        .dimension-desc {{ font-size: 12px; color: #9CA3AF; }}
        .dimension-score {{
            font-size: 18px;
            font-weight: bold;
            color: {get_score_color(0)};
        }}
        .section-title {{
            font-size: 16px;
            font-weight: 600;
            margin-bottom: 16px;
            display: flex;
            align-items: center;
            gap: 8px;
        }}
        .strengths, .suggestions {{
            list-style: none;
        }}
        .strengths li, .suggestions li {{
            padding: 10px 12px;
            margin-bottom: 8px;
            border-radius: 8px;
            font-size: 14px;
        }}
        .strengths li {{
            background: #ECFDF5;
            color: #065F46;
            border-left: 3px solid #10B981;
        }}
        .suggestions li {{
            background: #FEF3C7;
            color: #92400E;
            border-left: 3px solid #F59E0B;
        }}
        .summary-text {{
            background: #F3F4F6;
            padding: 16px;
            border-radius: 8px;
            font-size: 14px;
            line-height: 1.8;
        }}
        .issues-list {{
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
        }}
        .issue-tag {{
            padding: 6px 12px;
            border-radius: 20px;
            font-size: 13px;
            background: #FEE2E2;
            color: #991B1B;
        }}
        .footer {{
            text-align: center;
            color: #9CA3AF;
            font-size: 12px;
            padding: 20px;
        }}
        @media print {{
            body {{ background: white; padding: 0; }}
            .card {{ box-shadow: none; border: 1px solid #E5E7EB; }}
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>{title}</h1>
            <div class="subtitle">由 PPT智能点评系统 自动生成 | {datetime.now().strftime("%Y-%m-%d %H:%M")}</div>
        </div>

        <div class="card">
            <div class="score-overview">
                <div class="main-score">
                    <div class="number">{analysis_result["overall_score"]}</div>
                    <div class="label">综合评分</div>
                </div>
                <div class="score-bars">
                    <div class="score-bar">
                        <div class="label">
                            <span>结构设计 ({weights["structure"]*100:.0f}%)</span>
                            <span>{scores["structure"]}分</span>
                        </div>
                        <div class="bar"><div class="fill" style="width:{scores['structure']}%;background:{get_score_color(scores['structure'])}"></div></div>
                    </div>
                    <div class="score-bar">
                        <div class="label">
                            <span>内容质量 ({weights["content"]*100:.0f}%)</span>
                            <span>{scores["content"]}分</span>
                        </div>
                        <div class="bar"><div class="fill" style="width:{scores['content']}%;background:{get_score_color(scores['content'])}"></div></div>
                    </div>
                    <div class="score-bar">
                        <div class="label">
                            <span>视觉设计 ({weights["design"]*100:.0f}%)</span>
                            <span>{scores["design"]}分</span>
                        </div>
                        <div class="bar"><div class="fill" style="width:{scores['design']}%;background:{get_score_color(scores['design'])}"></div></div>
                    </div>
                    <div class="score-bar">
                        <div class="label">
                            <span>数据呈现 ({weights["data"]*100:.0f}%)</span>
                            <span>{scores["data"]}分</span>
                        </div>
                        <div class="bar"><div class="fill" style="width:{scores['data']}%;background:{get_score_color(scores['data'])}"></div></div>
                    </div>
                    <div class="score-bar">
                        <div class="label">
                            <span>演讲辅助 ({weights["delivery"]*100:.0f}%)</span>
                            <span>{scores["delivery"]}分</span>
                        </div>
                        <div class="bar"><div class="fill" style="width:{scores['delivery']}%;background:{get_score_color(scores['delivery'])}"></div></div>
                    </div>
                </div>
            </div>
        </div>

        <div class="card">
            <div class="section-title">📊 五维雷达图</div>
            <div class="radar-section">
                <div class="radar-chart">
                    {radar_svg}
                </div>
                <div class="dimensions">
                    <div class="dimension-item">
                        <span class="dimension-icon">🏗️</span>
                        <div class="dimension-info">
                            <div class="dimension-name">结构设计</div>
                            <div class="dimension-desc">PPT整体框架与逻辑结构</div>
                        </div>
                        <span class="dimension-score" style="color:{get_score_color(scores['structure'])}">{scores["structure"]}</span>
                    </div>
                    <div class="dimension-item">
                        <span class="dimension-icon">📝</span>
                        <div class="dimension-info">
                            <div class="dimension-name">内容质量</div>
                            <div class="dimension-desc">文字内容、信息完整度</div>
                        </div>
                        <span class="dimension-score" style="color:{get_score_color(scores['content'])}">{scores["content"]}</span>
                    </div>
                    <div class="dimension-item">
                        <span class="dimension-icon">🎨</span>
                        <div class="dimension-info">
                            <div class="dimension-name">视觉设计</div>
                            <div class="dimension-desc">排版布局、配色方案</div>
                        </div>
                        <span class="dimension-score" style="color:{get_score_color(scores['design'])}">{scores["design"]}</span>
                    </div>
                    <div class="dimension-item">
                        <span class="dimension-icon">📈</span>
                        <div class="dimension-info">
                            <div class="dimension-name">数据呈现</div>
                            <div class="dimension-desc">图表使用、数据可视化</div>
                        </div>
                        <span class="dimension-score" style="color:{get_score_color(scores['data'])}">{scores["data"]}</span>
                    </div>
                    <div class="dimension-item">
                        <span class="dimension-icon">🎤</span>
                        <div class="dimension-info">
                            <div class="dimension-name">演讲辅助</div>
                            <div class="dimension-desc">对演讲者的帮助程度</div>
                        </div>
                        <span class="dimension-score" style="color:{get_score_color(scores['delivery'])}">{scores["delivery"]}</span>
                    </div>
                </div>
            </div>
        </div>

        <div class="card">
            <div class="section-title">📝 综合评语</div>
            <div class="summary-text">{analysis_result["summary"]}</div>
        </div>

        <div class="card">
            <div class="section-title">💪 优势亮点</div>
            <ul class="strengths">
                {"".join(f"<li>{s}</li>" for s in analysis_result["strengths"])}
            </ul>
        </div>

        <div class="card">
            <div class="section-title">💡 优化建议</div>
            <ul class="suggestions">
                {"".join(f"<li>{s}</li>" for s in analysis_result["suggestions"])}
            </ul>
        </div>

        <div class="footer">
            PPT智能点评系统 v1.0 | 分析时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
        </div>
    </div>
</body>
</html>"""

        return html

    def _generate_radar_svg(self, dimensions, values):
        """生成雷达图SVG"""
        # 雷达图参数
        cx, cy = 120, 120
        max_r = 90
        num_axes = len(dimensions)
        angle_step = 360 / num_axes

        # 计算每个点的位置
        points = []
        for i, v in enumerate(values):
            angle = (angle_step * i - 90) * 3.14159 / 180  # 从顶部开始
            r = (v / 100) * max_r
            x = cx + r * 3.14159.cos(angle)
            y = cy + r * 3.14159.sin(angle)
            points.append((x, y))

        # 生成网格线
        grid_lines = []
        for level in [25, 50, 75, 100]:
            level_points = []
            for i in range(num_axes):
                angle = (angle_step * i - 90) * 3.14159 / 180
                r = (level / 100) * max_r
                x = cx + r * 3.14159.cos(angle)
                y = cy + r * 3.14159.sin(angle)
                level_points.append(f"{x},{y}")
            grid_lines.append(f'<polygon points="{" ".join(level_points)}" fill="none" stroke="#E5E7EB" stroke-width="1"/>')

        # 生成轴线
        axis_lines = []
        for i in range(num_axes):
            angle = (angle_step * i - 90) * 3.14159 / 180
            x = cx + max_r * 3.14159.cos(angle)
            y = cy + max_r * 3.14159.sin(angle)
            axis_lines.append(f'<line x1="{cx}" y1="{cy}" x2="{x}" y2="{y}" stroke="#E5E7EB" stroke-width="1"/>')

        # 生成数据区域
        data_points = " ".join([f"{x},{y}" for x, y in points])
        data_polygon = f'<polygon points="{data_points}" fill="rgba(37, 99, 235, 0.2)" stroke="#2563EB" stroke-width="2"/>'

        # 生成数据点
        data_dots = []
        for x, y in points:
            data_dots.append(f'<circle cx="{x}" cy="{y}" r="4" fill="#2563EB"/>')

        # 生成标签
        labels = []
        for i, dim in enumerate(dimensions):
            angle = (angle_step * i - 90) * 3.14159 / 180
            label_r = max_r + 20
            x = cx + label_r * 3.14159.cos(angle)
            y = cy + label_r * 3.14159.sin(angle)
            anchor = "middle"
            if x < cx - 10:
                anchor = "end"
            elif x > cx + 10:
                anchor = "start"
            labels.append(f'<text x="{x}" y="{y}" text-anchor="{anchor}" font-size="12" fill="#6B7280">{dim}</text>')

        return f"""
        <svg viewBox="0 0 240 240" width="240" height="240">
            {''.join(grid_lines)}
            {''.join(axis_lines)}
            {data_polygon}
            {''.join(data_dots)}
            {''.join(labels)}
        </svg>"""

    def export_report(self, analysis_result, title, filename="ppt_review_report.html"):
        """导出报告为HTML文件"""
        html = self.generate_html_report(analysis_result, title)
        try:
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(html)
            return True, filename
        except Exception as e:
            return False, str(e)
