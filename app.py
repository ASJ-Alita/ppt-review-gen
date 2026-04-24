#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT智能点评系统 - GUI主程序
支持PPT文件上传、智能分析、报告生成
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import os
import webbrowser
from analyzer import PPTAnalyzer
from config import PPT_TYPES, ANALYSIS_DIMENSIONS, get_score_color


class PPTReviewApp:
    """PPT点评应用主类"""

    def __init__(self, root):
        """初始化应用"""
        self.root = root
        self.root.title("PPT智能点评系统 v1.0")
        self.root.geometry("1100x800")
        self.root.minsize(900, 650)

        # 初始化分析器
        self.analyzer = PPTAnalyzer()

        # 当前分析结果
        self.current_result = None
        self.current_file = None

        # 创建界面
        self.create_ui()

        # 加载历史记录
        self.refresh_history()

    def create_ui(self):
        """创建界面"""
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 创建Notebook（标签页）
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # 创建各个Tab
        self.create_analysis_tab()
        self.create_history_tab()

        # 创建底部状态栏
        self.create_status_bar(main_frame)

    def create_analysis_tab(self):
        """创建分析Tab"""
        self.analysis_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.analysis_frame, text="🎯 PPT分析")

        # 左侧：上传和分析设置
        left_frame = ttk.Frame(self.analysis_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        # 文件上传区域
        upload_frame = ttk.LabelFrame(left_frame, text="📁 PPT文件上传", padding="15")
        upload_frame.pack(fill=tk.X, pady=(0, 10))

        self.file_path_var = tk.StringVar(value="未选择文件")
        ttk.Label(upload_frame, textvariable=self.file_path_var,
                  wraplength=250).pack(fill=tk.X, pady=(0, 10))

        btn_frame = ttk.Frame(upload_frame)
        btn_frame.pack(fill=tk.X)
        ttk.Button(btn_frame, text="📂 选择文件",
                   command=self.select_file).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(btn_frame, text="🔄 清空",
                   command=self.clear_file).pack(side=tk.LEFT)

        # PPT类型选择
        type_frame = ttk.LabelFrame(left_frame, text="📋 PPT类型", padding="10")
        type_frame.pack(fill=tk.X, pady=(0, 10))

        self.ppt_type_var = tk.StringVar(value="培训课件")
        type_combo = ttk.Combobox(type_frame, textvariable=self.ppt_type_var,
                                    values=PPT_TYPES, state="readonly",
                                    font=("Microsoft YaHei", 10))
        type_combo.pack(fill=tk.X)

        # 文件信息
        info_frame = ttk.LabelFrame(left_frame, text="📊 解析结果", padding="10")
        info_frame.pack(fill=tk.BOTH, expand=True)

        self.info_text = scrolledtext.ScrolledText(info_frame, height=20,
                                                    font=("Microsoft YaHei", 9))
        self.info_text.pack(fill=tk.BOTH, expand=True)
        self.info_text.config(state="disabled")

        # 分析按钮
        analyze_frame = ttk.Frame(left_frame)
        analyze_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Button(analyze_frame, text="🔍 开始分析",
                   command=self.analyze_ppt,
                   style="Accent.TButton").pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 右侧：分析结果
        right_frame = ttk.Frame(self.analysis_frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # 分数概览
        score_frame = ttk.LabelFrame(right_frame, text="📈 综合评分", padding="15")
        score_frame.pack(fill=tk.X, pady=(0, 10))

        # 主分数
        self.main_score_var = tk.StringVar(value="--")
        score_display = ttk.Frame(score_frame)
        score_display.pack()
        ttk.Label(score_display, textvariable=self.main_score_var,
                 font=("Microsoft YaHei", 48, "bold"),
                 foreground="#2563EB").pack()
        ttk.Label(score_display, text="综合评分").pack()

        # 各项分数
        scores_frame = ttk.Frame(score_frame)
        scores_frame.pack(fill=tk.X, pady=(15, 0))

        self.score_labels = {}
        self.score_vars = {}

        for i, (dim_name, dim_key, _) in enumerate(ANALYSIS_DIMENSIONS):
            row = i // 2
            col = i % 2

            item_frame = ttk.Frame(scores_frame)
            item_frame.grid(row=row, column=col, sticky=tk.W, padx=10, pady=5)

            ttk.Label(item_frame, text=f"{dim_name}:").pack(side=tk.LEFT)
            var = tk.StringVar(value="--分")
            self.score_vars[dim_key] = var
            score_label = ttk.Label(item_frame, textvariable=var, font=("Microsoft YaHei", 12, "bold"))
            score_label.pack(side=tk.LEFT, padx=(5, 0))
            self.score_labels[dim_key] = score_label

        # 详情区域
        detail_frame = ttk.LabelFrame(right_frame, text="📝 详细点评", padding="10")
        detail_frame.pack(fill=tk.BOTH, expand=True)

        self.detail_text = scrolledtext.ScrolledText(detail_frame, height=25,
                                                       font=("Microsoft YaHei", 10))
        self.detail_text.pack(fill=tk.BOTH, expand=True)

        # 操作按钮
        action_frame = ttk.Frame(right_frame)
        action_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Button(action_frame, text="📄 保存记录",
                   command=self.save_result).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(action_frame, text="🌐 导出HTML报告",
                   command=self.export_html).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(action_frame, text="👁 预览报告",
                   command=self.preview_report).pack(side=tk.LEFT)

    def create_history_tab(self):
        """创建历史记录Tab"""
        self.history_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.history_frame, text="📚 历史记录")

        # 搜索框
        search_frame = ttk.Frame(self.history_frame)
        search_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        search_entry.pack(side=tk.LEFT, padx=5)
        search_entry.bind("<KeyRelease>", lambda e: self.refresh_history())

        # 筛选类型
        ttk.Label(search_frame, text="类型:").pack(side=tk.LEFT, padx=(20, 5))
        self.filter_type_var = tk.StringVar(value="全部")
        filter_combo = ttk.Combobox(search_frame, textvariable=self.filter_type_var,
                                     values=["全部"] + PPT_TYPES,
                                     state="readonly", width=12)
        filter_combo.pack(side=tk.LEFT)
        filter_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_history())

        # 历史列表区域
        list_frame = ttk.Frame(self.history_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)

        # 创建Treeview
        columns = ("title", "type", "score", "slides", "created_at")
        self.history_tree = ttk.Treeview(list_frame, columns=columns, show="headings",
                                          height=18)

        self.history_tree.heading("title", text="标题")
        self.history_tree.heading("type", text="类型")
        self.history_tree.heading("score", text="评分")
        self.history_tree.heading("slides", text="页数")
        self.history_tree.heading("created_at", text="创建时间")

        self.history_tree.column("title", width=280)
        self.history_tree.column("type", width=100)
        self.history_tree.column("score", width=80)
        self.history_tree.column("slides", width=80)
        self.history_tree.column("created_at", width=150)

        # 滚动条
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.history_tree.yview)
        self.history_tree.configure(yscrollcommand=scrollbar.set)

        self.history_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定双击事件
        self.history_tree.bind("<Double-1>", lambda e: self.view_history_detail())

        # 操作按钮
        btn_frame = ttk.Frame(self.history_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Button(btn_frame, text="👁 查看详情", command=self.view_history_detail).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="🌐 导出报告", command=self.export_history_report).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="🗑 删除", command=self.delete_history).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="🔄 刷新", command=self.refresh_history).pack(side=tk.LEFT)
        ttk.Button(btn_frame, text="📊 演示数据", command=self.inject_demo).pack(side=tk.RIGHT)

    def create_status_bar(self, parent):
        """创建底部状态栏"""
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(parent, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(fill=tk.X)

    def select_file(self):
        """选择文件"""
        filename = filedialog.askopenfilename(
            title="选择PPT文件",
            filetypes=[
                ("PPT文件", "*.pptx"),
                ("PPT文件", "*.ppt"),
                ("所有文件", "*.*")
            ],
            initialdir=os.path.expanduser("~/Desktop")
        )

        if filename:
            self.current_file = filename
            self.file_path_var.set(os.path.basename(filename))
            self.parse_file()

    def clear_file(self):
        """清空文件"""
        self.current_file = None
        self.file_path_var.set("未选择文件")
        self.update_info_text("")
        self.reset_scores()
        self.detail_text.delete("1.0", tk.END)

    def parse_file(self):
        """解析文件"""
        if not self.current_file:
            return

        self.status_var.set("⏳ 正在解析PPT文件...")
        self.root.update()

        # 解析PPT
        from analyzer import PPTAnalyzer
        analyzer = PPTAnalyzer()
        parse_result = analyzer.parse_ppt(self.current_file)

        if parse_result["error"]:
            messagebox.showerror("解析错误", parse_result["error"])
            self.status_var.set("❌ 解析失败")
            return

        # 显示解析结果
        info_lines = [
            f"📊 文件解析成功",
            f"━━━━━━━━━━━━━━━━━━━━━━",
            f"📄 总页数: {parse_result['slide_count']} 页",
            f"📝 文字内容: {parse_result['total_text_length']} 字符",
            f"🖼️ 图片数量: {parse_result['images_count']}",
            f"📊 表格数量: {parse_result['tables_count']}",
            f"📈 图表数量: {parse_result['charts_count']}",
            f"━━━━━━━━━━━━━━━━━━━━━━",
        ]

        if parse_result["has_cover"]:
            info_lines.append("✅ 封面页: 有")
        else:
            info_lines.append("❌ 封面页: 无")

        if parse_result["has_toc"]:
            info_lines.append("✅ 目录页: 有")
        else:
            info_lines.append("❌ 目录页: 无")

        if parse_result["has_summary"]:
            info_lines.append("✅ 总结页: 有")
        else:
            info_lines.append("❌ 总结页: 无")

        # 显示问题
        if parse_result.get("structure_issues"):
            info_lines.append("")
            info_lines.append("⚠️ 结构问题:")
            for issue in parse_result["structure_issues"]:
                info_lines.append(f"  • {issue}")

        if parse_result.get("content_issues"):
            info_lines.append("")
            info_lines.append("⚠️ 内容问题:")
            for issue in parse_result["content_issues"]:
                info_lines.append(f"  • {issue}")

        if parse_result.get("design_issues"):
            info_lines.append("")
            info_lines.append("⚠️ 设计问题:")
            for issue in parse_result["design_issues"]:
                info_lines.append(f"  • {issue}")

        self.update_info_text("\n".join(info_lines))

        # 保存解析结果供分析使用
        self.parse_result = parse_result
        self.status_var.set(f"✅ 已解析: {parse_result['slide_count']} 页")

    def update_info_text(self, text):
        """更新信息文本"""
        self.info_text.config(state="normal")
        self.info_text.delete("1.0", tk.END)
        self.info_text.insert("1.0", text)
        self.info_text.config(state="disabled")

    def reset_scores(self):
        """重置分数显示"""
        self.main_score_var.set("--")
        for key in self.score_vars:
            self.score_vars[key].set("--分")
            self.score_labels[key].config(foreground="#6B7280")
        self.detail_text.delete("1.0", tk.END)

    def analyze_ppt(self):
        """分析PPT"""
        if not self.current_file:
            messagebox.showwarning("提示", "请先选择PPT文件！")
            return

        if not hasattr(self, "parse_result"):
            messagebox.showwarning("提示", "请先解析PPT文件！")
            return

        self.status_var.set("⏳ 正在进行AI分析...")
        self.root.update()

        # 分析PPT
        ppt_type = self.ppt_type_var.get()
        result = self.analyzer.analyze(self.parse_result, ppt_type)

        if not result["success"]:
            messagebox.showerror("分析错误", result.get("error", "分析失败"))
            self.status_var.set("❌ 分析失败")
            return

        # 保存当前结果
        self.current_result = result

        # 显示分数
        self.main_score_var.set(str(result["overall_score"]))
        main_color = get_score_color(result["overall_score"])

        for key in result["scores"]:
            score = result["scores"][key]
            self.score_vars[key].set(f"{score}分")
            color = get_score_color(score)
            self.score_labels[key].config(foreground=color)

        # 显示详细点评
        detail_lines = [
            "=" * 50,
            "📝 综合评语",
            "=" * 50,
            result["summary"],
            "",
            "=" * 50,
            "💪 优势亮点",
            "=" * 50,
        ]
        for s in result["strengths"]:
            detail_lines.append(s)

        detail_lines.extend([
            "",
            "=" * 50,
            "💡 优化建议",
            "=" * 50,
        ])
        for s in result["suggestions"]:
            detail_lines.append(s)

        self.detail_text.delete("1.0", tk.END)
        self.detail_text.insert("1.0", "\n".join(detail_lines))

        self.status_var.set(f"✅ 分析完成 | 综合评分: {result['overall_score']}")
        messagebox.showinfo("分析完成", f"PPT分析完成！\n综合评分: {result['overall_score']}分")

    def save_result(self):
        """保存结果"""
        if not self.current_result:
            messagebox.showwarning("提示", "请先分析PPT！")
            return

        # 获取标题
        title = os.path.basename(self.current_file) if self.current_file else "未命名"
        title = title.rsplit(".", 1)[0]  # 去掉扩展名

        review = self.analyzer.save_review(
            title=title,
            ppt_type=self.ppt_type_var.get(),
            analysis_result=self.current_result,
            file_name=os.path.basename(self.current_file) if self.current_file else ""
        )

        self.refresh_history()
        self.status_var.set("✅ 已保存点评记录")
        messagebox.showinfo("成功", "已保存点评记录！")

    def export_html(self):
        """导出HTML报告"""
        if not self.current_result:
            messagebox.showwarning("提示", "请先分析PPT！")
            return

        filename = filedialog.asksaveasfilename(
            defaultextension=".html",
            filetypes=[("HTML文件", "*.html"), ("所有文件", "*.*")],
            initialfile=f"PPT点评报告_{os.path.basename(self.current_file).rsplit('.', 1)[0]}.html"
        )

        if filename:
            title = os.path.basename(self.current_file).rssplit(".", 1)[0]
            success, result = self.analyzer.export_report(self.current_result, title, filename)

            if success:
                self.status_var.set(f"✅ 已导出: {result}")
                messagebox.showinfo("成功", f"已导出到:\n{result}")
                # 询问是否打开
                if messagebox.askyesno("打开文件", "是否在浏览器中打开报告？"):
                    webbrowser.open(f"file://{os.path.abspath(result)}")
            else:
                messagebox.showerror("错误", f"导出失败: {result}")

    def preview_report(self):
        """预览报告"""
        if not self.current_result:
            messagebox.showwarning("提示", "请先分析PPT！")
            return

        # 生成临时报告
        title = os.path.basename(self.current_file).rsplit(".", 1)[0] if self.current_file else "PPT点评报告"
        html = self.analyzer.generate_html_report(self.current_result, title)

        # 保存到临时文件
        temp_file = "temp_preview.html"
        with open(temp_file, 'w', encoding='utf-8') as f:
            f.write(html)

        # 在浏览器中打开
        webbrowser.open(f"file://{os.path.abspath(temp_file)}")
        self.status_var.set("✅ 已在浏览器中打开预览")

    def refresh_history(self):
        """刷新历史记录"""
        # 清空现有内容
        for item in self.history_tree.get_children():
            self.history_tree.delete(item)

        # 加载历史记录
        reviews = self.analyzer.load_reviews()

        # 筛选
        search_text = self.search_var.get().lower()
        filter_type = self.filter_type_var.get()

        for review in reviews:
            # 搜索筛选
            if search_text and search_text not in review.get("title", "").lower():
                continue
            # 类型筛选
            if filter_type != "全部" and review.get("type") != filter_type:
                continue

            self.history_tree.insert("", 0, values=(
                review.get("title", ""),
                review.get("type", ""),
                review.get("overall_score", "--"),
                review.get("slide_count", "--"),
                review.get("created_at", "")
            ), tags=(review.get("id"),))

        self.status_var.set(f"📚 历史记录: {len(reviews)} 条")

    def view_history_detail(self):
        """查看历史详情"""
        selection = self.history_tree.selection()
        if not selection:
            messagebox.showwarning("提示", "请选择一条记录！")
            return

        # 获取选中的标题
        item = self.history_tree.item(selection[0])
        values = item.get("values", [])

        # 从历史记录中查找
        reviews = self.analyzer.load_reviews()
        for review in reviews:
            if review.get("title") == values[0] and review.get("created_at") == values[4]:
                # 创建详情窗口
                self.show_detail_window(review)
                return

    def show_detail_window(self, review):
        """显示详情窗口"""
        detail_win = tk.Toplevel(self.root)
        detail_win.title(f"📋 {review.get('title', '点评详情')}")
        detail_win.geometry("700x650")

        # 创建详情内容
        detail_frame = ttk.Frame(detail_win, padding="10")
        detail_frame.pack(fill=tk.BOTH, expand=True)

        # 元信息
        meta_frame = ttk.LabelFrame(detail_frame, text="📋 基本信息", padding="10")
        meta_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(meta_frame, text=f"标题: {review.get('title', '')}").pack(anchor=tk.W)
        ttk.Label(meta_frame, text=f"类型: {review.get('type', '')}").pack(anchor=tk.W)
        ttk.Label(meta_frame, text=f"评分: {review.get('overall_score', '--')}分").pack(anchor=tk.W)
        ttk.Label(meta_frame, text=f"页数: {review.get('slide_count', '--')}页").pack(anchor=tk.W)
        ttk.Label(meta_frame, text=f"创建时间: {review.get('created_at', '')}").pack(anchor=tk.W)

        # 分数概览
        scores_frame = ttk.LabelFrame(detail_frame, text="📊 各项评分", padding="10")
        scores_frame.pack(fill=tk.X, pady=(0, 10))

        scores = review.get("scores", {})
        for dim_name, dim_key, _ in ANALYSIS_DIMENSIONS:
            score = scores.get(dim_key, "--")
            color = get_score_color(score) if isinstance(score, (int, float)) else "#6B7280"
            frame = ttk.Frame(scores_frame)
            frame.pack(fill=tk.X, pady=2)
            ttk.Label(frame, text=f"{dim_name}:").pack(side=tk.LEFT)
            ttk.Label(frame, text=f"{score}分", font=("Microsoft YaHei", 11, "bold"),
                    foreground=color).pack(side=tk.LEFT, padx=(5, 0))

        # 内容
        content_frame = ttk.LabelFrame(detail_frame, text="📝 点评内容", padding="10")
        content_frame.pack(fill=tk.BOTH, expand=True)

        content_text = scrolledtext.ScrolledText(content_frame, font=("Microsoft YaHei", 10))
        content_text.pack(fill=tk.BOTH, expand=True)

        # 填充内容
        content_lines = []
        content_lines.append(f"【综合评语】\n{review.get('summary', '')}\n")
        content_lines.append("【优势亮点】")
        for s in review.get("strengths", []):
            content_lines.append(s)
        content_lines.append("\n【优化建议】")
        for s in review.get("suggestions", []):
            content_lines.append(s)

        content_text.insert("1.0", "\n".join(content_lines))
        content_text.config(state="disabled")

        # 操作按钮
        btn_frame = ttk.Frame(detail_win)
        btn_frame.pack(fill=tk.X, pady=10)

        ttk.Button(btn_frame, text="🌐 导出报告",
                   command=lambda: self._export_review_report(review)).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="🗑 删除",
                   command=lambda: self._delete_and_close(review.get("id"), detail_win)).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="✖ 关闭",
                   command=detail_win.destroy).pack(side=tk.RIGHT, padx=5)

    def _export_review_report(self, review):
        """导出点评报告"""
        # 构造分析结果格式
        result = {
            "success": True,
            "ppt_type": review.get("type", ""),
            "scores": review.get("scores", {}),
            "weights": {},
            "overall_score": review.get("overall_score", 0),
            "summary": review.get("summary", ""),
            "strengths": review.get("strengths", []),
            "suggestions": review.get("suggestions", []),
            "slide_count": review.get("slide_count", 0)
        }

        filename = filedialog.asksaveasfilename(
            defaultextension=".html",
            filetypes=[("HTML文件", "*.html"), ("所有文件", "*.*")],
            initialfile=f"PPT点评报告_{review.get('title', '未知')}.html"
        )

        if filename:
            success, result_path = self.analyzer.export_report(result, review.get("title", ""), filename)
            if success:
                messagebox.showinfo("成功", f"已导出到:\n{result_path}")
                if messagebox.askyesno("打开文件", "是否在浏览器中打开报告？"):
                    webbrowser.open(f"file://{os.path.abspath(result_path)}")

    def _delete_and_close(self, review_id, window):
        """删除并关闭窗口"""
        if messagebox.askyesno("确认", "确定要删除这条记录吗？"):
            self.analyzer.delete_review(review_id)
            self.refresh_history()
            window.destroy()
            messagebox.showinfo("成功", "已删除！")

    def delete_history(self):
        """删除历史记录"""
        selection = self.history_tree.selection()
        if not selection:
            messagebox.showwarning("提示", "请选择一条记录！")
            return

        if not messagebox.askyesno("确认", "确定要删除选中的记录吗？"):
            return

        item = self.history_tree.item(selection[0])
        values = item.get("values", [])

        # 从历史记录中查找并删除
        reviews = self.analyzer.load_reviews()
        for review in reviews:
            if review.get("title") == values[0] and review.get("created_at") == values[4]:
                self.analyzer.delete_review(review.get("id"))
                break

        self.refresh_history()
        self.status_var.set("✅ 已删除记录")
        messagebox.showinfo("成功", "已删除！")

    def export_history_report(self):
        """导出历史报告"""
        selection = self.history_tree.selection()
        if not selection:
            messagebox.showwarning("提示", "请选择一条记录！")
            return

        item = self.history_tree.item(selection[0])
        values = item.get("values", [])

        # 从历史记录中查找
        reviews = self.analyzer.load_reviews()
        for review in reviews:
            if review.get("title") == values[0] and review.get("created_at") == values[4]:
                self._export_review_report(review)
                return

    def inject_demo(self):
        """注入演示数据"""
        success, msg = self.analyzer.inject_demo_data()
        if success:
            self.refresh_history()
            messagebox.showinfo("成功", msg)
        else:
            messagebox.showinfo("提示", msg)


def main():
    """主函数"""
    root = tk.Tk()

    # 设置样式
    style = ttk.Style()
    style.theme_use("clam")

    # 配置颜色
    root.configure(bg="#f5f5f5")

    # 创建应用
    app = PPTReviewApp(root)

    # 运行
    root.mainloop()


if __name__ == "__main__":
    main()
