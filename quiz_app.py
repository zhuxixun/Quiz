#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
刷题应用 - 基于 questions.xlsx 题库
依赖：Python 3 标准库（tkinter, zipfile, xml.etree.ElementTree）
"""

import zipfile
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import ttk, messagebox
from dataclasses import dataclass
from typing import List
import random


# ============== xlsx 解析（纯标准库，无 pandas/openpyxl） ==============

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XLSX_PATH = "/Users/zxx/project/Quiz/questions.xlsx"


def get_shared_strings(z: zipfile.ZipFile) -> List[str]:
    ss_xml = z.read("xl/sharedStrings.xml").decode("utf-8")
    root = ET.fromstring(ss_xml)
    strings = []
    for si in root.findall(f"{{{NS}}}si"):
        t = si.find(f"{{{NS}}}t")
        if t is not None:
            strings.append(t.text or "")
        else:
            parts = [c.text for c in si.iter(f"{{{NS}}}t") if c.text]
            strings.append("".join(parts))
    return strings


def read_sheet(z: zipfile.ZipFile, sheet_file: str, shared_strings: List[str]) -> List[List[str]]:
    xml_data = z.read(sheet_file).decode("utf-8")
    root = ET.fromstring(xml_data)
    rows = []
    for row in root.findall(f".//{{{NS}}}row"):
        row_data = []
        for cell in row.findall(f"{{{NS}}}c"):
            cell_type = cell.get("t", "")
            v = cell.find(f"{{{NS}}}v")
            if v is not None and v.text is not None:
                row_data.append(shared_strings[int(v.text)] if cell_type == "s" else v.text)
            else:
                row_data.append("")
        rows.append(row_data)
    return rows


@dataclass
class Question:
    q_id: str
    answer: str          # 单选 "C", 多选 "ABC"
    text: str
    options: List[str]   # ["A. xxx", "B. xxx", ...]
    is_multi: bool       # True=多选, False=单选


def load_questions(path: str) -> List[Question]:
    questions = []
    with zipfile.ZipFile(path) as z:
        ss = get_shared_strings(z)
        # sheet1=单选题, sheet2=多选题
        for sheet_file, is_multi in [("xl/worksheets/sheet1.xml", False),
                                       ("xl/worksheets/sheet2.xml", True)]:
            rows = read_sheet(z, sheet_file, ss)
            # 跳过表头行
            for row in rows[1:]:
                if not row or not row[0].strip():
                    continue
                q_id = row[0].strip()
                answer = row[1].strip() if len(row) > 1 else ""
                text = row[2].strip() if len(row) > 2 else ""
                # 选项从列3开始，取非空值
                options = [row[i].strip() for i in range(3, len(row)) if i < len(row) and row[i].strip()]
                if text:
                    questions.append(Question(q_id=q_id, answer=answer.upper(),
                                              text=text, options=options, is_multi=is_multi))
    return questions


# ============== Tkinter 界面 ==============

class QuizApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("刷题应用")
        self.root.geometry("700x520")
        self.root.resizable(False, False)

        self.all_questions = load_questions(XLSX_PATH)
        if not self.all_questions:
            messagebox.showerror("错误", "未能加载到题目，请检查 questions.xlsx 路径是否正确")
            return

        self.questions: List[Question] = []
        self.current_idx = 0
        self.answered = False
        self.correct_count = 0
        self.user_answer: List[str] = []   # 用户选择的选项字母列表

        self.mode_var = tk.StringVar(value="single")

        self._build_ui()
        self._start_mode("single")

    def _build_ui(self):
        # 模式选择区
        mode_frame = ttk.Frame(self.root, padding=10)
        mode_frame.pack(fill="x")
        ttk.Label(mode_frame, text="练习模式：", font=("Arial", 11)).pack(side="left")
        for text, val in [("单选题", "single"), ("多选题", "multi"), ("混合", "mixed")]:
            ttk.Radiobutton(mode_frame, text=text, variable=self.mode_var,
                            value=val, command=self._on_mode_change).pack(side="left", padx=5)

        # 进度区
        info_frame = ttk.Frame(self.root, padding=(10, 5))
        info_frame.pack(fill="x")
        self.progress_var = tk.IntVar(value=0)
        self.progress_bar = ttk.Progressbar(info_frame, variable=self.progress_var,
                                             maximum=100, length=300)
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.info_label = ttk.Label(info_frame, text="0 / 0", font=("Arial", 10))
        self.info_label.pack(side="left")
        self.accuracy_label = ttk.Label(info_frame, text="正确率: --", font=("Arial", 10))
        self.accuracy_label.pack(side="right")

        # 题目区
        q_frame = ttk.LabelFrame(self.root, text="题目", padding=15)
        q_frame.pack(fill="both", expand=True, padx=10, pady=5)
        self.q_label = ttk.Label(q_frame, text="", wraplength=660, font=("Arial", 12, "bold"))
        self.q_label.pack(anchor="w", pady=(0, 10))

        self.option_vars: List[tk.StringVar] = []
        self.option_widgets: List[ttk.Widget] = []

        # 答题区
        self.answer_frame = ttk.Frame(q_frame)
        self.answer_frame.pack(fill="both", expand=True)

        # 按钮区
        btn_frame = ttk.Frame(self.root, padding=10)
        btn_frame.pack(fill="x")
        ttk.Button(btn_frame, text="< 上一题", command=self._prev_question).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="随机", command=self._random_jump).pack(side="left", padx=5)
        self.confirm_btn = ttk.Button(btn_frame, text="确定", command=self._confirm_answer)
        self.confirm_btn.pack(side="left", padx=5)
        ttk.Button(btn_frame, text="下一题 >", command=self._next_question).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="重新开始", command=self._restart).pack(side="right", padx=5)

    def _on_mode_change(self):
        self._start_mode(self.mode_var.get())

    def _start_mode(self, mode: str):
        self.mode_var.set(mode)
        if mode == "single":
            self.questions = [q for q in self.all_questions if not q.is_multi]
        elif mode == "multi":
            self.questions = [q for q in self.all_questions if q.is_multi]
        else:
            self.questions = self.all_questions[:]

        random.shuffle(self.questions)
        self.current_idx = 0
        self.answered = False
        self.correct_count = 0
        self._show_question()

    def _show_question(self):
        q = self.questions[self.current_idx]

        # 清空答题区
        for w in self.option_widgets:
            w.destroy()
        self.option_widgets.clear()
        self.option_vars.clear()

        self.q_label.config(text=f"题目 {q.q_id}：{q.text}")
        self.answered = False
        self.user_answer = []
        self.confirm_btn.config(state="normal")

        # 创建选项
        for i, opt in enumerate(q.options):
            if q.is_multi:
                var = tk.StringVar(value="")
                self.option_vars.append(var)
                cb = ttk.Checkbutton(self.answer_frame, text=opt, variable=var,
                                     onvalue=opt[0], offvalue="",
                                     command=self._on_option_click)
            else:
                var = tk.StringVar(value="")
                self.option_vars.append(var)
                rb = ttk.Radiobutton(self.answer_frame, text=opt, variable=var,
                                     value=opt[0],
                                     command=self._on_option_click)
                cb = rb
            cb.pack(anchor="w", pady=3, ipady=4)
            self.option_widgets.append(cb)

        self._update_info()

    def _on_option_click(self):
        if self.answered:
            return
        q = self.questions[self.current_idx]
        if q.is_multi:
            self.user_answer = [v.get() for v in self.option_vars if v.get()]
        else:
            for v in self.option_vars:
                if v.get():
                    self.user_answer = [v.get()]
                    break

    def _confirm_answer(self):
        if self.answered:
            return
        q = self.questions[self.current_idx]
        self._on_option_click()

        if not self.user_answer:
            messagebox.showwarning("提示", "请先选择答案")
            return

        self.answered = True
        correct_answers = set(q.answer.upper())
        user_answers = set(self.user_answer)

        is_correct = correct_answers == user_answers
        if is_correct:
            self.correct_count += 1

        self.confirm_btn.config(state="disabled")

        # 选项颜色反馈：正确=绿色，错误=红色，未选正确选项=橙色
        correct_set = set(q.answer.upper())
        for i, (opt, var) in enumerate(zip(q.options, self.option_vars)):
            letter = opt[0]
            widget = self.option_widgets[i]
            if letter in correct_set:
                widget.configure(foreground="#228B22")   # 森林绿=正确答案
            elif letter in user_answers:
                widget.configure(foreground="#DC143C")   # 深红=选错的
            else:
                widget.configure(foreground="")

        self._update_info()
        status = "✓ 正确" if is_correct else f"✗ 错误（答案：{q.answer.upper()}）"
        self.info_label.config(text=f"{self.current_idx + 1} / {len(self.questions)}  {status}")

    def _update_info(self):
        total = len(self.questions)
        self.progress_var.set(int((self.current_idx + 1) / total * 100))
        self.info_label.config(text=f"{self.current_idx + 1} / {total}")
        if self.current_idx > 0:
            acc = self.correct_count / self.current_idx * 100
            self.accuracy_label.config(text=f"正确率: {acc:.1f}%")
        else:
            self.accuracy_label.config(text="正确率: --")

    def _prev_question(self):
        if self.current_idx > 0:
            self.current_idx -= 1
            self._show_question()

    def _next_question(self):
        if self.current_idx < len(self.questions) - 1:
            self.current_idx += 1
            self._show_question()
        else:
            self._show_summary()

    def _random_jump(self):
        if len(self.questions) <= 1:
            return
        new_idx = random.randint(0, len(self.questions) - 1)
        while new_idx == self.current_idx:
            new_idx = random.randint(0, len(self.questions) - 1)
        self.current_idx = new_idx
        self._show_question()

    def _restart(self):
        self._start_mode(self.mode_var.get())

    def _show_summary(self):
        total = len(self.questions)
        acc = self.correct_count / total * 100 if total > 0 else 0
        msg = f"答题完成！\n\n总题数：{total}\n正确数：{self.correct_count}\n正确率：{acc:.1f}%"
        messagebox.showinfo("答题结果", msg)


def main():
    root = tk.Tk()
    # 设置样式
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass
    app = QuizApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
