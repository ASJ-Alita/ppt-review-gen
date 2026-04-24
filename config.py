#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT智能点评系统 - 配置文件
包含分析维度、评分标准、演示数据
"""

# 分析维度
ANALYSIS_DIMENSIONS = [
    ("结构设计", "structure", "PPT整体框架与逻辑结构"),
    ("内容质量", "content", "文字内容、信息完整度"),
    ("视觉设计", "design", "排版布局、配色方案"),
    ("数据呈现", "data", "图表使用、数据可视化"),
    ("演讲辅助", "delivery", "对演讲者的帮助程度")
]

# 评分等级
SCORE_LEVELS = {
    "excellent": ("优秀", "🌟", "90-100分"),
    "good": ("良好", "👍", "75-89分"),
    "average": ("一般", "💪", "60-74分"),
    "poor": ("较差", "📝", "60分以下")
}

# PPT类型
PPT_TYPES = [
    "商务汇报",
    "教学培训",
    "产品介绍",
    "项目提案",
    "方案设计",
    "述职报告",
    "培训课件",
    "其他"
]

# 点评维度权重（可根据PPT类型调整）
DEFAULT_WEIGHTS = {
    "structure": 0.25,  # 结构设计
    "content": 0.25,    # 内容质量
    "design": 0.20,    # 视觉设计
    "data": 0.15,      # 数据呈现
    "delivery": 0.15   # 演讲辅助
}

# 各类型的推荐权重
TYPE_WEIGHTS = {
    "商务汇报": {"structure": 0.30, "content": 0.25, "design": 0.15, "data": 0.20, "delivery": 0.10},
    "教学培训": {"structure": 0.25, "content": 0.30, "design": 0.15, "data": 0.10, "delivery": 0.20},
    "产品介绍": {"structure": 0.20, "content": 0.25, "design": 0.30, "data": 0.15, "delivery": 0.10},
    "项目提案": {"structure": 0.30, "content": 0.20, "design": 0.15, "data": 0.20, "delivery": 0.15},
    "方案设计": {"structure": 0.30, "content": 0.25, "design": 0.15, "data": 0.15, "delivery": 0.15},
    "述职报告": {"structure": 0.25, "content": 0.30, "design": 0.15, "data": 0.20, "delivery": 0.10},
    "培训课件": {"structure": 0.25, "content": 0.30, "design": 0.15, "data": 0.10, "delivery": 0.20},
    "其他": DEFAULT_WEIGHTS.copy()
}

# 评估规则
EVALUATION_RULES = {
    "structure": [
        {"check": "是否有封面页", "weight": 1, "type": "presence"},
        {"check": "是否有目录/议程页", "weight": 1, "type": "presence"},
        {"check": "章节是否清晰", "weight": 2, "type": "quality"},
        {"check": "是否有过渡页", "weight": 1, "type": "presence"},
        {"check": "是否有总结页", "weight": 1, "type": "presence"},
        {"check": "逻辑是否连贯", "weight": 3, "type": "quality"}
    ],
    "content": [
        {"check": "标题是否清晰", "weight": 1, "type": "quality"},
        {"check": "内容是否精炼", "weight": 2, "type": "quality"},
        {"check": "是否有数据支撑", "weight": 2, "type": "evidence"},
        {"check": "案例是否恰当", "weight": 1, "type": "quality"},
        {"check": "避免大段文字", "weight": 2, "type": "quality"}
    ],
    "design": [
        {"check": "风格统一", "weight": 2, "type": "consistency"},
        {"check": "配色协调", "weight": 2, "type": "quality"},
        {"check": "留白适当", "weight": 1, "type": "quality"},
        {"check": "字体规范", "weight": 1, "type": "quality"},
        {"check": "对齐整洁", "weight": 1, "type": "quality"}
    ],
    "data": [
        {"check": "图表使用恰当", "weight": 2, "type": "quality"},
        {"check": "图表清晰易读", "weight": 1, "type": "quality"},
        {"check": "数据标注完整", "weight": 1, "type": "quality"},
        {"check": "避免信息过载", "weight": 1, "type": "quality"}
    ],
    "delivery": [
        {"check": "关键点突出", "weight": 2, "type": "quality"},
        {"check": "便于记忆", "weight": 1, "type": "quality"},
        {"check": "时间把控提示", "weight": 1, "type": "presence"},
        {"check": "便于演讲者发挥", "weight": 1, "type": "quality"}
    ]
}

# 演示数据（模拟的点评报告）
DEMO_REVIEWS = [
    {
        "id": "demo1",
        "title": "2026年Q1工作汇报",
        "type": "述职报告",
        "file_name": "q1_work_report.pptx",
        "slide_count": 15,
        "scores": {
            "structure": 82,
            "content": 78,
            "design": 85,
            "data": 80,
            "delivery": 75
        },
        "overall_score": 80.4,
        "summary": "整体结构清晰，逻辑递进合理。封面设计简洁专业，目录页完整。数据图表使用得当。建议加强演讲者备注和关键点提炼。",
        "strengths": [
            "📊 数据呈现丰富，使用了多种图表类型",
            "📋 结构完整：封面→目录→章节→总结",
            "🎨 视觉设计统一，配色专业"
        ],
        "suggestions": [
            "💡 建议增加过渡页，让章节切换更流畅",
            "💡 部分页面文字较多，可进一步提炼",
            "💡 建议为复杂图表增加解读说明"
        ],
        "created_at": "2026-04-24 09:00"
    },
    {
        "id": "demo2",
        "title": "AI技术培训课件",
        "type": "培训课件",
        "file_name": "ai_training.pptx",
        "slide_count": 32,
        "scores": {
            "structure": 88,
            "content": 85,
            "design": 80,
            "data": 75,
            "delivery": 82
        },
        "overall_score": 83.2,
        "summary": "作为培训课件整体表现优秀，知识点拆解清晰，案例丰富。符合ADDIE教学设计模型。建议优化部分页面的视觉层次。",
        "strengths": [
            "📚 知识体系完整，从基础到进阶",
            "✅ 每个知识点配有练习或案例",
            "🎯 学习目标明确，符合SMART原则"
        ],
        "suggestions": [
            "💡 部分页面信息量偏大，建议拆分",
            "💡 可增加更多互动环节设计",
            "💡 建议添加知识回顾环节"
        ],
        "created_at": "2026-04-23 14:30"
    },
    {
        "id": "demo3",
        "title": "新产品发布提案",
        "type": "项目提案",
        "file_name": "product_launch.pptx",
        "slide_count": 20,
        "scores": {
            "structure": 75,
            "content": 80,
            "design": 90,
            "data": 78,
            "delivery": 72
        },
        "overall_score": 79.0,
        "summary": "视觉设计非常出色，吸引眼球。但结构逻辑需要优化，核心卖点不够突出。建议重新梳理叙事逻辑。",
        "strengths": [
            "🎨 设计精美，视觉冲击力强",
            "📈 市场分析数据详实",
            "💰 商业模式阐述清晰"
        ],
        "suggestions": [
            "💡 开场需要更强的吸引力",
            "💡 建议增加用户痛点描述",
            "💡 竞争分析部分可更客观"
        ],
        "created_at": "2026-04-22 10:00"
    }
]

# 颜色配置（用于HTML报告）
COLORS = {
    "primary": "#2563EB",      # 蓝色
    "success": "#10B981",      # 绿色
    "warning": "#F59E0B",      # 橙色
    "danger": "#EF4444",       # 红色
    "gray": "#6B7280",         # 灰色
    "light": "#F3F4F6",       # 浅灰
    "dark": "#1F2937"          # 深灰
}

# 评分颜色映射
def get_score_color(score):
    """根据分数返回颜色"""
    if score >= 90:
        return COLORS["success"]
    elif score >= 75:
        return COLORS["primary"]
    elif score >= 60:
        return COLORS["warning"]
    else:
        return COLORS["danger"]
