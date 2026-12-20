# -*- coding: utf-8 -*-
"""学生管理系统（Tkinter 图形界面 + Excel 导入/导出）。

数据保存在程序所在目录的 students.json 中。
"""

import copy
import datetime
import json
import math
import os
import shutil
import sys
import uuid

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog

# openpyxl 懒加载：启动时不导入，首次使用 Excel 功能时才加载，缩短启动时间
openpyxl = None
Workbook = load_workbook = Font = get_column_letter = None
OPENPYXL_AVAILABLE = None  # None=尚未尝试导入
OPENPYXL_IMPORT_ERROR = ""

INFO_HEADERS = ["学生ID", "姓名", "年龄", "性别", "年级"]
SCORE_HEADERS = ["学生ID", "科目", "分数"]
SEX_OPTIONS = ("男", "女")
MIN_AGE, MAX_AGE = 1, 100
MIN_SCORE, MAX_SCORE = 0.0, 100.0
DATA_FILENAME = "students.json"
MAX_IMPORT_FILE_SIZE = 20 * 1024 * 1024  # Excel 导入文件大小上限（20MB）
MAX_IMPORT_ROWS = 20000  # 每个 Sheet 的数据行数上限
MAX_SUBJECT_LENGTH = 50
MAX_GRADE_LENGTH = 50


def get_base_dir():
    """返回程序所在目录。

    兼容两种运行方式：
    - 直接运行 .py：取脚本所在目录；
    - PyInstaller 打包后的 exe：__file__ 位于临时解包目录，必须改用 exe 所在目录，
      否则会在临时目录里读写 students.json，重启后数据“丢失”。
    """
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def cell_text(value):
    """把单元格/JSON 中的值安全地转成去掉首尾空白的字符串。"""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float):
        # Excel 中的数字型 ID/年龄常被读成 1001.0，这里还原成 1001
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    return str(value).strip()


def parse_number(value):
    """把任意数值/数字字符串解析为 float，非法输入抛 ValueError。"""
    if isinstance(value, bool):
        raise ValueError("不是有效数字")
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        text = cell_text(value)
        if not text:
            raise ValueError("内容为空")
        number = float(text)
    if math.isnan(number) or math.isinf(number):
        raise ValueError("不是有效数字")
    return number


def parse_score(value):
    """解析分数并要求在 0-100 之间，非法输入抛 ValueError。"""
    score = parse_number(value)
    if not (MIN_SCORE <= score <= MAX_SCORE):
        raise ValueError(f"分数必须在 {MIN_SCORE:g}-{MAX_SCORE:g} 之间")
    return score


def parse_age(value):
    """解析年龄并要求为 1-100 的整数，非法输入抛 ValueError。"""
    number = parse_number(value)
    if not number.is_integer():
        raise ValueError("年龄必须是整数")
    age = int(number)
    if not (MIN_AGE <= age <= MAX_AGE):
        raise ValueError(f"年龄必须在 {MIN_AGE}-{MAX_AGE} 之间")
    return age


def safe_excel_text(value):
    """导出文本防 Excel 公式注入：以 = + - @ 等开头的文本前置单引号。"""
    if isinstance(value, str) and value.lstrip()[:1] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + value
    return value


class Student:
    def __init__(self, student_id, name, age, sex, grade):
        self.student_id = cell_text(student_id)
        self.name = cell_text(name)  # setter 同步维护 _name_lower 搜索缓存
        self.age = age
        self.sex = sex
        self.grade = grade
        self.scores = {}  # 存储学生成绩

    @property
    def name(self):
        return self._name

    @name.setter
    def name(self, value):
        self._name = value
        self._name_lower = value.lower() if isinstance(value, str) else ""

    def add_score(self, subject, score):
        subject = cell_text(subject)
        if not subject:
            raise ValueError("科目名称不能为空")
        if len(subject) > MAX_SUBJECT_LENGTH:
            raise ValueError(f"科目名称不能超过 {MAX_SUBJECT_LENGTH} 个字符")
        self.scores[subject] = float(score)

    def modify_score(self, subject, new_score):
        if subject in self.scores:
            self.scores[subject] = float(new_score)
            return True
        return False

    def delete_score(self, subject):
        if subject in self.scores:
            del self.scores[subject]
            return True
        return False

    def get_score_summary(self):
        """获取成绩汇总信息"""
        if not self.scores:
            return "暂无成绩记录", 0.0, 0.0
        total = sum(self.scores.values())
        average = total / len(self.scores)
        score_text = "\n".join([f"{sub}: {score:g}" for sub, score in self.scores.items()])
        return score_text, total, average


class StudentManageSystemGUI:
    def __init__(self, root, data_file=None):
        self.root = root
        self.root.title("学生管理系统")
        self.root.geometry("900x600")
        self.root.resizable(True, True)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        # 数据文件固定放在程序所在目录，避免因“当前工作目录”不同而读写到别的文件
        self.data_file = data_file or os.path.join(get_base_dir(), DATA_FILENAME)
        self.student_list = []
        self._student_by_id = {}  # ID -> Student 索引，查找 O(1)
        self._dirty = False  # 数据是否有未保存修改，无修改时保存直接跳过写盘
        self.load_warning = ""
        self._out_of_range_score_count = 0
        self._lock_file = None
        self._read_only = not self._acquire_data_lock()

        # 初始化数据
        self.load_students()

        # 创建主界面
        self.create_main_interface()

        if self._read_only:
            self.load_warning = (self.load_warning + "\n" if self.load_warning else "") + \
                "检测到另一个程序实例正在使用数据文件，本窗口为只读模式，修改不会保存。"
        if self.load_warning:
            # 等主窗口显示后再提示，避免弹窗出现在空白窗口之前
            self.root.after(100, lambda: messagebox.showwarning("数据加载提示", self.load_warning))

    # ====================== 数据持久化 ======================
    def _student_from_record(self, item):
        """把 JSON 中的一条记录转换成 Student，字段非法时抛 ValueError。"""
        if not isinstance(item, dict):
            raise ValueError("记录不是对象")

        student_id = cell_text(item.get("student_id"))
        name = cell_text(item.get("name"))
        if not student_id:
            raise ValueError("学生ID为空")
        if not name:
            raise ValueError("姓名为空")

        age = parse_age(item.get("age"))
        sex = cell_text(item.get("sex"))
        if sex not in SEX_OPTIONS:
            raise ValueError("性别非法")
        grade = cell_text(item.get("grade"))
        if len(grade) > MAX_GRADE_LENGTH:
            raise ValueError("年级过长")
        student = Student(
            student_id=student_id,
            name=name,
            age=age,
            sex=sex,
            grade=grade,
        )

        raw_scores = item.get("scores") or {}
        if not isinstance(raw_scores, dict):
            raise ValueError("成绩数据格式不正确")
        for subject, value in raw_scores.items():
            subject = cell_text(subject)
            if not subject or len(subject) > MAX_SUBJECT_LENGTH:
                continue
            try:
                # 历史越界成绩保留并计数提示，导出/再导入也不会静默丢弃
                score = parse_number(value)
                if not (MIN_SCORE <= score <= MAX_SCORE):
                    self._out_of_range_score_count += 1
                student.scores[subject] = score
            except ValueError:
                continue
        return student

    def _acquire_data_lock(self):
        """对数据文件加排他锁，防止多开实例互相覆盖；失败时进入只读模式。"""
        try:
            self._lock_file = open(self.data_file + ".lock", "a+")
            try:
                import fcntl
                fcntl.flock(self._lock_file.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except ImportError:
                import msvcrt
                msvcrt.locking(self._lock_file.fileno(), msvcrt.LK_NBLCK, 1)
            return True
        except Exception:
            return False

    def _release_data_lock(self):
        if self._lock_file is not None:
            try:
                self._lock_file.close()
            except Exception:
                pass
            self._lock_file = None

    def _timestamped_backup(self, suffix):
        """生成带时间戳且不覆盖已有文件的备份。"""
        stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        for index in range(1000):
            extra = "" if index == 0 else f"-{index}"
            backup_path = f"{self.data_file}.{suffix}-{stamp}{extra}.bak"
            if not os.path.exists(backup_path):
                try:
                    shutil.copy2(self.data_file, backup_path)
                    return backup_path
                except Exception:
                    return ""
        return ""

    def _backup_broken_data(self):
        """数据文件损坏时做一份带时间戳的备份，绝不覆盖旧备份。"""
        return self._timestamped_backup("broken")

    def load_students(self):
        """从JSON文件加载所有学生数据"""
        self.student_list = []
        self._student_by_id = {}
        self._dirty = False
        self.load_warning = ""

        if not os.path.exists(self.data_file):
            return

        try:
            with open(self.data_file, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception as e:
            backup_path = self._backup_broken_data()
            backup_hint = f"\n原文件已备份为：{backup_path}" if backup_path else ""
            self.load_warning = f"读取数据文件失败：{e}{backup_hint}\n程序将以空数据启动。"
            return

        if not isinstance(data, list):
            backup_path = self._backup_broken_data()
            backup_hint = f"\n原文件已备份为：{backup_path}" if backup_path else ""
            self.load_warning = f"数据文件格式不正确（应为学生列表）。{backup_hint}\n程序将以空数据启动。"
            return

        invalid_count = 0
        duplicate_count = 0
        for item in data:
            try:
                student = self._student_from_record(item)
            except (TypeError, ValueError):
                invalid_count += 1
                continue
            if student.student_id in self._student_by_id:
                duplicate_count += 1
                continue
            self.student_list.append(student)
            self._student_by_id[student.student_id] = student

        problems = []
        if invalid_count:
            problems.append(f"跳过 {invalid_count} 条无效记录")
        if duplicate_count:
            problems.append(f"跳过 {duplicate_count} 条重复ID记录")
        if self._out_of_range_score_count:
            problems.append(f"保留 {self._out_of_range_score_count} 条超出 "
                            f"{MIN_SCORE:g}-{MAX_SCORE:g} 的历史成绩（请核对）")
        if problems:
            backup_hint = ""
            if invalid_count or duplicate_count:
                # 下一次保存前先备份原文件，被跳过的记录不会被静默抹掉
                backup_path = self._timestamped_backup("skipped")
                if backup_path:
                    backup_hint = f"\n原数据文件已备份为：{backup_path}"
            self.load_warning = "数据加载完成，但" + "，".join(problems) + "。" + backup_hint

    def save_students(self, show_message=True):
        """保存所有学生数据到JSON文件（先写临时文件再替换，避免写坏原文件）。"""
        if getattr(self, "_read_only", False):
            messagebox.showerror("保存失败", "另一个程序实例正在使用数据文件，本窗口为只读模式。")
            return False
        # 无修改且数据文件还在时跳过全量重写（手动点“保存数据”不再白写一遍）
        if not getattr(self, "_dirty", True) and os.path.exists(self.data_file):
            if show_message:
                messagebox.showinfo("保存成功", f"数据已保存到:\n{self.data_file}")
            return True
        try:
            data = []
            for student in self.student_list:
                data.append({
                    "student_id": student.student_id,
                    "name": student.name,
                    "age": int(student.age),
                    "sex": student.sex,
                    "grade": student.grade,
                    "scores": {str(subject): float(score)
                               for subject, score in student.scores.items()},
                })

            temp_file = self.data_file + ".tmp"
            with open(temp_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            os.replace(temp_file, self.data_file)
            self._dirty = False

            if show_message:
                messagebox.showinfo("保存成功", f"数据已保存到:\n{self.data_file}")
            return True
        except Exception as e:
            messagebox.showerror("保存失败", f"保存数据失败: {e}")
            return False

    def _snapshot_students(self):
        """全量快照（仅批量导入用）；单条增删改用定向回滚，避免 deepcopy 整个列表。"""
        return copy.deepcopy(self.student_list)

    def _rebuild_index(self):
        self._student_by_id = {s.student_id: s for s in self.student_list}

    def _save_or_rollback(self, snapshot):
        """保存失败时回滚内存数据，返回是否保存成功。

        snapshot 可以是全量列表快照（导入），也可以是定向回滚函数（单条操作）。
        """
        self._dirty = True
        if self.save_students(show_message=False):
            return True
        if callable(snapshot):
            snapshot()
        else:
            self.student_list = snapshot
        self._rebuild_index()
        self._dirty = False  # 文件仍是修改前状态
        self.update_student_tree()
        messagebox.showwarning("已回滚", "保存失败，本次修改已撤销，数据未变更。")
        return False

    # ====================== 界面 ======================
    def create_main_interface(self):
        """创建主界面"""
        # 顶部菜单栏
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)

        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="导入Excel", command=self.import_student_data)
        file_menu.add_command(label="导出Excel", command=self.export_student_data)
        file_menu.add_command(label="导出空白模板", command=self.export_blank_template)
        file_menu.add_separator()
        file_menu.add_command(label="保存数据", command=self.save_students)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self.on_close)

        # 操作菜单
        op_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="操作", menu=op_menu)
        op_menu.add_command(label="添加学生", command=self.add_student_gui)
        op_menu.add_command(label="修改学生信息", command=self.modify_student_gui)
        op_menu.add_command(label="删除学生", command=self.delete_student_gui)
        op_menu.add_command(label="成绩管理", command=self.manage_scores_gui)

        # 查询菜单
        query_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="查询", menu=query_menu)
        query_menu.add_command(label="查看所有学生", command=self.show_all_student_gui)
        query_menu.add_command(label="查询学生", command=self.search_student_gui)
        query_menu.add_command(label="查看成绩单", command=self.show_report_card_gui)

        # 工具栏
        toolbar = ttk.Frame(self.root)
        toolbar.pack(side=tk.TOP, fill=tk.X, padx=5, pady=5)

        # 工具栏按钮
        ttk.Button(toolbar, text="导入Excel", command=self.import_student_data).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="导出Excel", command=self.export_student_data).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="导出空白模板", command=self.export_blank_template).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="添加学生", command=self.add_student_gui).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="修改学生", command=self.modify_student_gui).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="删除学生", command=self.delete_student_gui).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="成绩管理", command=self.manage_scores_gui).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="查看所有学生", command=self.show_all_student_gui).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="查看成绩单", command=self.show_report_card_gui).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="保存数据", command=self.save_students).pack(side=tk.LEFT, padx=2)

        # 主显示区域
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 创建树形视图显示学生信息
        self.tree = ttk.Treeview(main_frame, columns=("ID", "姓名", "年龄", "性别", "年级"), show="headings")
        self.tree.heading("ID", text="学生ID")
        self.tree.heading("姓名", text="姓名")
        self.tree.heading("年龄", text="年龄")
        self.tree.heading("性别", text="性别")
        self.tree.heading("年级", text="年级")

        # 设置列宽
        self.tree.column("ID", width=120)
        self.tree.column("姓名", width=80)
        self.tree.column("年龄", width=60)
        self.tree.column("性别", width=60)
        self.tree.column("年级", width=80)

        # 滚动条
        scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 底部状态栏
        self.status_var = tk.StringVar()
        self.status_var.set(f"当前共有 {len(self.student_list)} 名学生")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        # 初始化树形视图
        self._tree_students = {}
        self._tree_values = {}
        self.update_student_tree()

    def on_close(self):
        """关闭程序（数据在每次增删改时已自动保存）"""
        self._release_data_lock()
        self.root.destroy()

    # ====================== 列表与查找 ======================
    def update_student_tree(self):
        """增量更新学生列表：只增删改变化的行，不再全量重建。

        行 iid 用学生ID（带前缀），Treeview values 经 Tcl 转换后可能变 int，
        因此仍用 _tree_students 映射行与学生对象，比较时统一转字符串。
        """
        if not hasattr(self, "_tree_students"):
            self._tree_students = {}
        if not hasattr(self, "_tree_values"):
            self._tree_values = {}  # iid -> 上次写入的行值缓存
        desired = {}
        for student in self.student_list:
            desired[f"s_{student.student_id}"] = student
        # 删除已不存在的行
        for iid in list(self._tree_students):
            if iid not in desired:
                self.tree.delete(iid)
                del self._tree_students[iid]
                self._tree_values.pop(iid, None)
        # 新增/更新/调整顺序（无变化时零次 Tk 操作）
        current = list(self.tree.get_children())
        for index, student in enumerate(self.student_list):
            iid = f"s_{student.student_id}"
            values = (student.student_id, student.name, student.age,
                      student.sex, student.grade)
            if iid not in self._tree_students:
                self.tree.insert("", index, iid=iid, values=values)
                current.insert(index, iid)
                self._tree_values[iid] = values
            else:
                if self._tree_values.get(iid) != values:
                    self.tree.item(iid, values=values)
                    self._tree_values[iid] = values
                if index < len(current) and current[index] != iid:
                    self.tree.move(iid, "", index)
                    current.remove(iid)
                    current.insert(index, iid)
            self._tree_students[iid] = student
        self.status_var.set(f"当前共有 {len(self.student_list)} 名学生")

    def _get_selected_student(self):
        """返回当前树形视图中选中的学生对象，没有选中时返回 None。"""
        selected = self.tree.selection()
        if not selected:
            return None
        return getattr(self, "_tree_students", {}).get(selected[0])

    def find_student_by_id(self, student_id):
        """通过ID查找学生（统一按字符串比较，避免 1001 与 "1001" 匹配失败）"""
        target = cell_text(student_id)
        if not target:
            return None
        index = getattr(self, "_student_by_id", None)
        if index is not None:
            return index.get(target)
        for student in self.student_list:  # 索引未建时的兜底
            if student.student_id == target:
                return student
        return None

    def find_student_by_name(self, name):
        """通过姓名查找学生"""
        keyword = cell_text(name)
        if not keyword:
            return []
        keyword = keyword.lower()
        return [student for student in self.student_list
                if keyword in student._name_lower]

    def generate_student_id(self):
        """生成一个未被占用的12位学生ID（旧8位ID仍可正常使用）"""
        while True:
            student_id = uuid.uuid4().hex[:12]
            if student_id not in self._student_by_id:
                return student_id

    # ====================== 增删改查 ======================
    def add_student_gui(self):
        """添加学生GUI界面（性别改为下拉框）"""
        # 创建添加学生窗口
        add_window = tk.Toplevel(self.root)
        add_window.title("添加新学生")
        add_window.geometry("400x300")
        add_window.resizable(False, False)
        add_window.transient(self.root)
        add_window.grab_set()

        # 创建表单
        ttk.Label(add_window, text="姓名:").grid(row=0, column=0, padx=10, pady=10, sticky=tk.W)
        name_entry = ttk.Entry(add_window, width=30)
        name_entry.grid(row=0, column=1, padx=10, pady=10)

        ttk.Label(add_window, text="年龄:").grid(row=1, column=0, padx=10, pady=10, sticky=tk.W)
        age_entry = ttk.Entry(add_window, width=30)
        age_entry.grid(row=1, column=1, padx=10, pady=10)

        # 性别下拉框 男/女
        ttk.Label(add_window, text="性别:").grid(row=2, column=0, padx=10, pady=10, sticky=tk.W)
        sex_var = tk.StringVar()
        sex_comb = ttk.Combobox(add_window, width=28, textvariable=sex_var, state="readonly")
        sex_comb["values"] = SEX_OPTIONS
        sex_comb.current(0)  # 默认选中男
        sex_comb.grid(row=2, column=1, padx=10, pady=10)

        ttk.Label(add_window, text="年级:").grid(row=3, column=0, padx=10, pady=10, sticky=tk.W)
        grade_entry = ttk.Entry(add_window, width=30)
        grade_entry.grid(row=3, column=1, padx=10, pady=10)

        def submit_add():
            """提交添加学生"""
            try:
                name = name_entry.get().strip()
                if not name:
                    messagebox.showerror("输入错误", "姓名不能为空", parent=add_window)
                    return

                age_text = age_entry.get().strip()
                if not age_text:
                    messagebox.showerror("输入错误", "年龄不能为空", parent=add_window)
                    return
                age = parse_age(age_text)

                sex = sex_var.get()
                if sex not in SEX_OPTIONS:
                    messagebox.showerror("输入错误", "请选择性别", parent=add_window)
                    return
                grade = grade_entry.get().strip()
                if len(grade) > MAX_GRADE_LENGTH:
                    messagebox.showerror("输入错误", f"年级不能超过 {MAX_GRADE_LENGTH} 个字符", parent=add_window)
                    return

                # 生成唯一ID
                student_id = self.generate_student_id()
                stu = Student(student_id, name, age, sex, grade)
                self.student_list.append(stu)
                self._student_by_id[student_id] = stu
                if not self._save_or_rollback(lambda: self.student_list.remove(stu)):
                    return
                self.update_student_tree()

                messagebox.showinfo("添加成功", f"成功添加学生 {name} (ID: {student_id})", parent=add_window)
                add_window.destroy()
            except ValueError as e:
                messagebox.showerror("输入错误", str(e), parent=add_window)
            except Exception as e:
                messagebox.showerror("添加失败", f"添加失败: {e}", parent=add_window)

        # 提交按钮
        ttk.Button(add_window, text="添加", command=submit_add).grid(row=4, column=0, columnspan=2, pady=20)
        add_window.bind("<Return>", lambda event: submit_add())
        name_entry.focus_set()

    def modify_student_gui(self):
        """修改学生信息GUI界面"""
        # 获取选中的学生
        student = self._get_selected_student()
        if not student:
            messagebox.showwarning("提示", "请先选中要修改的学生")
            return

        student_id = student.student_id

        # 创建修改窗口
        modify_window = tk.Toplevel(self.root)
        modify_window.title(f"修改学生信息 - {student.name}")
        modify_window.geometry("400x300")
        modify_window.resizable(False, False)
        modify_window.transient(self.root)
        modify_window.grab_set()

        # 创建表单
        ttk.Label(modify_window, text="学生ID:").grid(row=0, column=0, padx=10, pady=10, sticky=tk.W)
        ttk.Label(modify_window, text=student_id).grid(row=0, column=1, padx=10, pady=10, sticky=tk.W)

        ttk.Label(modify_window, text="姓名:").grid(row=1, column=0, padx=10, pady=10, sticky=tk.W)
        name_entry = ttk.Entry(modify_window, width=30)
        name_entry.grid(row=1, column=1, padx=10, pady=10)
        name_entry.insert(0, student.name)

        ttk.Label(modify_window, text="年龄:").grid(row=2, column=0, padx=10, pady=10, sticky=tk.W)
        age_entry = ttk.Entry(modify_window, width=30)
        age_entry.grid(row=2, column=1, padx=10, pady=10)
        age_entry.insert(0, str(student.age))

        ttk.Label(modify_window, text="性别:").grid(row=3, column=0, padx=10, pady=10, sticky=tk.W)
        sex_var = tk.StringVar()
        sex_comb = ttk.Combobox(modify_window, width=28, textvariable=sex_var, state="readonly")
        sex_comb["values"] = SEX_OPTIONS
        # 历史性别非法时不默认改成“男”，要求用户重新选择
        sex_var.set(student.sex if student.sex in SEX_OPTIONS else "")
        sex_comb.grid(row=3, column=1, padx=10, pady=10)

        ttk.Label(modify_window, text="年级:").grid(row=4, column=0, padx=10, pady=10, sticky=tk.W)
        grade_entry = ttk.Entry(modify_window, width=30)
        grade_entry.grid(row=4, column=1, padx=10, pady=10)
        grade_entry.insert(0, student.grade)

        def submit_modify():
            """提交修改"""
            try:
                new_name = name_entry.get().strip()
                if not new_name:
                    messagebox.showerror("输入错误", "姓名不能为空", parent=modify_window)
                    return

                new_age_text = age_entry.get().strip()
                if not new_age_text:
                    messagebox.showerror("输入错误", "年龄不能为空", parent=modify_window)
                    return
                new_age = parse_age(new_age_text)

                new_sex = sex_var.get()
                if new_sex not in SEX_OPTIONS:
                    messagebox.showerror("输入错误", "请选择性别", parent=modify_window)
                    return
                new_grade = grade_entry.get().strip()
                if len(new_grade) > MAX_GRADE_LENGTH:
                    messagebox.showerror("输入错误", f"年级不能超过 {MAX_GRADE_LENGTH} 个字符", parent=modify_window)
                    return

                old_values = (student.name, student.age, student.sex, student.grade)
                def rollback_modify():
                    student.name, student.age, student.sex, student.grade = old_values
                # 更新学生信息
                student.name = new_name
                student.age = new_age
                student.sex = new_sex
                student.grade = new_grade

                if not self._save_or_rollback(rollback_modify):
                    return
                self.update_student_tree()
                messagebox.showinfo("修改成功", "学生信息已更新", parent=modify_window)
                modify_window.destroy()
            except ValueError as e:
                messagebox.showerror("输入错误", str(e), parent=modify_window)
            except Exception as e:
                messagebox.showerror("修改失败", f"修改失败: {e}", parent=modify_window)

        # 提交按钮
        ttk.Button(modify_window, text="保存修改", command=submit_modify).grid(row=5, column=0, columnspan=2, pady=20)
        modify_window.bind("<Return>", lambda event: submit_modify())

    def delete_student_gui(self):
        """删除学生GUI界面"""
        # 获取选中的学生
        student = self._get_selected_student()
        if not student:
            messagebox.showwarning("提示", "请先选中要删除的学生")
            return

        student_name = student.name

        # 确认删除
        if messagebox.askyesno("确认删除", f"确定要删除学生 {student_name} 吗？"):
            try:
                position = self.student_list.index(student)
            except ValueError:
                messagebox.showerror("错误", "未找到该学生")
                return
            del self.student_list[position]
            self._student_by_id.pop(student.student_id, None)
            if not self._save_or_rollback(
                    lambda: self.student_list.insert(position, student)):
                return
            self.update_student_tree()
            messagebox.showinfo("删除成功", f"学生 {student_name} 已被删除")

    def show_all_student_gui(self):
        """显示所有学生信息（刷新树形视图）"""
        self.update_student_tree()
        messagebox.showinfo("提示", f"共显示 {len(self.student_list)} 名学生的信息")

    def search_student_gui(self):
        """查询学生GUI界面"""
        keyword = simpledialog.askstring("查询学生", "请输入学生姓名或ID:", parent=self.root)
        if not keyword:
            return

        keyword = keyword.strip()
        if not keyword:
            return

        keyword_lower = keyword.lower()
        results = [student for student in self.student_list
                   if keyword_lower in student._name_lower
                   or keyword == student.student_id]

        if not results:
            messagebox.showinfo("查询结果", "未找到匹配的学生")
            return

        # 创建查询结果窗口
        result_window = tk.Toplevel(self.root)
        result_window.title("查询结果")
        result_window.geometry("600x400")
        result_window.transient(self.root)

        # 创建树形视图
        tree = ttk.Treeview(result_window, columns=("ID", "姓名", "年龄", "性别", "年级"), show="headings")
        tree.heading("ID", text="学生ID")
        tree.heading("姓名", text="姓名")
        tree.heading("年龄", text="年龄")
        tree.heading("性别", text="性别")
        tree.heading("年级", text="年级")

        tree.column("ID", width=120)
        tree.column("姓名", width=80)
        tree.column("年龄", width=60)
        tree.column("性别", width=60)
        tree.column("年级", width=80)

        # 添加结果
        for index, student in enumerate(results):
            tree.insert("", tk.END, iid=f"result_{index}", values=(
                student.student_id,
                student.name,
                student.age,
                student.sex,
                student.grade
            ))

        # 滚动条
        scrollbar = ttk.Scrollbar(result_window, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)

        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=5, pady=5)

        # 状态标签
        ttk.Label(result_window, text=f"找到 {len(results)} 个匹配结果").pack(side=tk.BOTTOM, pady=5)

    def manage_scores_gui(self):
        """成绩管理GUI界面"""
        # 优先使用主列表选中的学生，未选中时才要求输入ID
        student = self._get_selected_student()
        if student is None:
            student_id = simpledialog.askstring("成绩管理", "请输入学生ID:", parent=self.root)
            if student_id is None:
                return
            student_id = student_id.strip()
            if not student_id:
                return
            student = self.find_student_by_id(student_id)
            if not student:
                messagebox.showerror("错误", "未找到该学生")
                return

        # 创建成绩管理窗口
        score_window = tk.Toplevel(self.root)
        score_window.title(f"成绩管理 - {student.name}")
        score_window.geometry("500x400")
        score_window.transient(self.root)
        score_window.grab_set()

        # 显示学生信息
        info_frame = ttk.Frame(score_window)
        info_frame.pack(fill=tk.X, padx=10, pady=10)
        ttk.Label(info_frame, text=f"学生: {student.name} (ID: {student.student_id})").pack(side=tk.LEFT)

        # 成绩操作区域
        op_frame = ttk.Frame(score_window)
        op_frame.pack(fill=tk.X, padx=10, pady=5)

        # 成绩列表
        score_tree = ttk.Treeview(score_window, columns=("科目", "分数"), show="headings", height=8)
        score_tree.heading("科目", text="科目")
        score_tree.heading("分数", text="分数")
        score_tree.column("科目", width=200)
        score_tree.column("分数", width=100)
        score_tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # iid -> 科目名，避免纯数字科目名被 Tcl 转成 int 后查不到
        subject_map = {}

        # 更新成绩列表
        def update_score_tree():
            for item in score_tree.get_children():
                score_tree.delete(item)
            subject_map.clear()
            for index, (subject, score) in enumerate(student.scores.items()):
                iid = f"score_{index}"
                score_tree.insert("", tk.END, iid=iid, values=(subject, f"{score:g}"))
                subject_map[iid] = subject

        update_score_tree()

        # 添加成绩
        def add_score():
            subject = simpledialog.askstring("添加成绩", "请输入科目名称:", parent=score_window)
            if subject is None:
                return
            subject = subject.strip()
            if not subject:
                messagebox.showwarning("提示", "科目名称不能为空", parent=score_window)
                return
            if subject in student.scores:
                messagebox.showwarning("提示", "该科目成绩已存在", parent=score_window)
                return

            score_text = simpledialog.askstring(
                "添加成绩", f"请输入「{subject}」的分数（{MIN_SCORE:g}-{MAX_SCORE:g}）:", parent=score_window)
            if score_text is None:
                return

            try:
                score = parse_score(score_text)
            except ValueError as e:
                messagebox.showerror("错误", f"分数无效：{e}", parent=score_window)
                return

            old_scores = dict(student.scores)
            student.add_score(subject, score)
            if not self._save_or_rollback(
                    lambda: setattr(student, "scores", old_scores)):
                score_window.destroy()
                return
            update_score_tree()
            messagebox.showinfo("成功", f"{subject}成绩已添加", parent=score_window)

        # 修改成绩
        def modify_score():
            selected = score_tree.selection()
            if not selected:
                messagebox.showwarning("提示", "请先选中要修改的科目", parent=score_window)
                return

            subject = subject_map.get(selected[0])
            if subject is None or subject not in student.scores:
                messagebox.showerror("错误", "未找到该科目成绩", parent=score_window)
                return
            current_score = student.scores[subject]

            score_text = simpledialog.askstring(
                "修改成绩",
                f"请输入{subject}的新分数（当前: {current_score:g}，{MIN_SCORE:g}-{MAX_SCORE:g}）:",
                parent=score_window)
            if score_text is None:
                return

            try:
                new_score = parse_score(score_text)
            except ValueError as e:
                messagebox.showerror("错误", f"分数无效：{e}", parent=score_window)
                return

            old_scores = dict(student.scores)
            if student.modify_score(subject, new_score):
                if not self._save_or_rollback(
                        lambda: setattr(student, "scores", old_scores)):
                    score_window.destroy()
                    return
                update_score_tree()
                messagebox.showinfo("成功", f"{subject}成绩已更新", parent=score_window)

        # 删除成绩
        def delete_score():
            selected = score_tree.selection()
            if not selected:
                messagebox.showwarning("提示", "请先选中要删除的科目", parent=score_window)
                return

            subject = subject_map.get(selected[0])
            if subject is None:
                messagebox.showerror("错误", "未找到该科目成绩", parent=score_window)
                return

            if messagebox.askyesno("确认删除", f"确定要删除{subject}的成绩吗？", parent=score_window):
                old_scores = dict(student.scores)
                if student.delete_score(subject):
                    if not self._save_or_rollback(
                            lambda: setattr(student, "scores", old_scores)):
                        score_window.destroy()
                        return
                    update_score_tree()
                    messagebox.showinfo("成功", f"{subject}成绩已删除", parent=score_window)

        # 按钮区域
        btn_frame = ttk.Frame(score_window)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Button(btn_frame, text="添加成绩", command=add_score).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="修改成绩", command=modify_score).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="删除成绩", command=delete_score).pack(side=tk.LEFT, padx=2)

    def show_report_card_gui(self):
        """查看成绩单GUI界面"""
        # 弹窗选择查询方式：1=学生ID  2=姓名
        choice = simpledialog.askinteger("查询方式", "请选择查询类型：\n1 - 学生ID\n2 - 姓名",
                                         parent=self.root, minvalue=1, maxvalue=2)
        if choice is None:
            messagebox.showinfo("提示", "已取消操作")
            return

        student = None
        if choice == 1:
            # 按学生ID查询
            student_id = simpledialog.askstring("按学生ID查询", "请输入学生ID:", parent=self.root)
            if student_id:
                student = self.find_student_by_id(student_id.strip())
        else:
            # 按姓名查询
            name = simpledialog.askstring("按姓名查询", "请输入学生姓名:", parent=self.root)
            if name:
                students = self.find_student_by_name(name.strip())
                if len(students) == 0:
                    messagebox.showinfo("提示", "未找到该学生")
                    return
                elif len(students) > 1:
                    # 显示多个匹配结果
                    names = [f"{i + 1}. {s.name} (ID: {s.student_id})" for i, s in enumerate(students)]
                    choice_idx = simpledialog.askinteger(
                        "选择学生",
                        f"找到{len(students)}个同名学生:\n" + "\n".join(names) + "\n请输入编号:",
                        parent=self.root, minvalue=1, maxvalue=len(students))
                    if choice_idx is None:
                        # 用户取消时不再擅自选择第一个
                        return
                    student = students[choice_idx - 1]
                else:
                    student = students[0]

        if not student:
            messagebox.showinfo("提示", "未找到该学生")
            return

        # 获取成绩信息
        score_text, total, average = student.get_score_summary()

        # 创建成绩单窗口
        report_window = tk.Toplevel(self.root)
        report_window.title(f"成绩单 - {student.name}")
        report_window.geometry("400x400")
        report_window.transient(self.root)

        # 学生基本信息
        info_frame = ttk.Frame(report_window)
        info_frame.pack(fill=tk.X, padx=20, pady=10)
        ttk.Label(info_frame, text=f"学生姓名: {student.name}").pack(anchor=tk.W)
        ttk.Label(info_frame, text=f"学生ID: {student.student_id}").pack(anchor=tk.W)
        ttk.Label(info_frame, text=f"性别: {student.sex}").pack(anchor=tk.W)
        ttk.Label(info_frame, text=f"年级: {student.grade}").pack(anchor=tk.W)

        # 成绩显示区域
        ttk.Label(report_window, text="成绩详情:", font=("Arial", 12, "bold")).pack(anchor=tk.W, padx=20)

        score_frame = ttk.Frame(report_window)
        score_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # 成绩文本框
        score_textbox = tk.Text(score_frame, height=10, width=30)
        score_textbox.insert(tk.END, score_text)
        score_textbox.config(state=tk.DISABLED)
        score_textbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 滚动条
        scrollbar = ttk.Scrollbar(score_frame, orient=tk.VERTICAL, command=score_textbox.yview)
        score_textbox.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 总分和平均分
        if student.scores:
            summary_frame = ttk.Frame(report_window)
            summary_frame.pack(fill=tk.X, padx=20, pady=10)
            ttk.Label(summary_frame, text=f"总分: {total:.2f}", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
            ttk.Label(summary_frame, text=f"平均分: {average:.2f}", font=("Arial", 10, "bold")).pack(side=tk.RIGHT)

    # ====================== Excel 导入 / 导出 ======================
    @staticmethod
    def _read_sheet_header(worksheet):
        """读取第一行表头，忽略尾部空白单元格。"""
        rows = worksheet.iter_rows(min_row=1, max_row=1, values_only=True)
        values = list(next(rows, ()))
        while values and values[-1] is None:
            values.pop()
        return [cell_text(value) for value in values]

    def _require_openpyxl(self):
        """检查 Excel 依赖是否可用（首次调用时才真正导入 openpyxl）。"""
        global openpyxl, Workbook, load_workbook, Font, get_column_letter
        global OPENPYXL_AVAILABLE, OPENPYXL_IMPORT_ERROR
        if OPENPYXL_AVAILABLE is None:
            try:
                import openpyxl as _openpyxl
                from openpyxl import Workbook as _Workbook, load_workbook as _load
                from openpyxl.styles import Font as _Font
                from openpyxl.utils import get_column_letter as _letter
                openpyxl, Workbook, load_workbook = _openpyxl, _Workbook, _load
                Font, get_column_letter = _Font, _letter
                OPENPYXL_AVAILABLE = True
            except ImportError as exc:  # 缺少 openpyxl 时提示安装，不崩溃
                OPENPYXL_AVAILABLE = False
                OPENPYXL_IMPORT_ERROR = str(exc)
        if OPENPYXL_AVAILABLE:
            return True
        messagebox.showerror(
            "缺少 Excel 组件",
            "当前运行环境缺少 openpyxl 库，Excel 导入/导出功能不可用。\n\n"
            "如果运行的是 student.py，请在命令行执行：\n"
            "    pip install openpyxl\n"
            "然后重新启动程序。\n\n"
            f"错误信息：{OPENPYXL_IMPORT_ERROR}",
            parent=self.root,
        )
        return False

    def _check_sheet_header(self, worksheet, expected, sheet_name):
        """校验Sheet表头，不合格时弹窗提示并返回 False。"""
        actual = self._read_sheet_header(worksheet)
        if actual != expected:
            messagebox.showerror(
                "格式错误",
                f"「{sheet_name}」Sheet 表头不符合规范。\n"
                f"要求: {'、'.join(expected)}\n"
                f"实际: {'、'.join(actual) if actual else '（空表头）'}"
            )
            return False
        return True

    @staticmethod
    def _parse_import_students(worksheet):
        """解析“学生信息”Sheet，返回 (学生记录列表, 无效行数)。"""
        students = []
        invalid_count = 0
        index_by_id = {}

        for row in worksheet.iter_rows(min_row=2, values_only=True):
            values = (list(row) + [None] * 5)[:5]
            # 整行为空：跳过，不算错误（原始值快速判断，避免逐格转换）
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in values):
                continue
            student_id = cell_text(values[0])
            name = cell_text(values[1])

            try:
                if not student_id or not name:
                    raise ValueError("学生ID或姓名为空")
                age = parse_age(values[2])
                sex = cell_text(values[3])
                if sex not in SEX_OPTIONS:
                    raise ValueError("性别非法")
                grade = cell_text(values[4])
                if len(grade) > MAX_GRADE_LENGTH:
                    raise ValueError("年级过长")
            except (TypeError, ValueError):
                invalid_count += 1
                continue

            record = {
                "student_id": student_id,
                "name": name,
                "age": age,
                "sex": sex,
                "grade": grade,
            }
            # 同一文件内ID重复时，后出现的记录覆盖前面的，避免重复导入
            if student_id in index_by_id:
                students[index_by_id[student_id]] = record
            else:
                index_by_id[student_id] = len(students)
                students.append(record)

        return students, invalid_count

    @staticmethod
    def _parse_import_scores(worksheet):
        """解析“学生成绩”Sheet。

        返回 (成绩记录, 无效行数, 重复行数, 越界成绩数)。同一学生同一科目
        重复出现时只保留最后一行；越界历史成绩接受导入并计数提示，
        保证导出后再导入不静默丢数据。
        """
        score_map = {}
        invalid_count = 0
        duplicate_count = 0
        out_of_range_count = 0

        for row in worksheet.iter_rows(min_row=2, values_only=True):
            values = (list(row) + [None] * 3)[:3]
            student_id = cell_text(values[0])
            subject = cell_text(values[1])

            if not student_id and not subject and values[2] is None:
                continue

            try:
                if not student_id or not subject:
                    raise ValueError("学生ID或科目为空")
                if len(subject) > MAX_SUBJECT_LENGTH:
                    raise ValueError("科目名称过长")
                score = parse_number(values[2])
            except (TypeError, ValueError):
                invalid_count += 1
                continue

            if not (MIN_SCORE <= score <= MAX_SCORE):
                out_of_range_count += 1
            key = (student_id, subject)
            if key in score_map:
                duplicate_count += 1
            score_map[key] = (student_id, subject, score)

        return list(score_map.values()), invalid_count, duplicate_count, out_of_range_count

    def export_blank_template(self):
        """导出规定格式的空白Excel模板"""
        if not self._require_openpyxl():
            return
        try:
            # 选择保存路径
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx")],
                title="保存空白模板",
                parent=self.root
            )
            if not file_path:
                return

            # 创建工作簿
            wb = Workbook()

            # 1. 学生信息Sheet
            ws_info = wb.active
            ws_info.title = "学生信息"
            # 写入表头
            for col_idx, header in enumerate(INFO_HEADERS, 1):
                cell = ws_info.cell(row=1, column=col_idx, value=header)
                # 表头加粗
                cell.font = Font(bold=True)
                # 列宽适配
                ws_info.column_dimensions[get_column_letter(col_idx)].width = 15

            # 2. 学生成绩Sheet
            ws_score = wb.create_sheet("学生成绩")
            # 写入表头
            for col_idx, header in enumerate(SCORE_HEADERS, 1):
                cell = ws_score.cell(row=1, column=col_idx, value=header)
                cell.font = Font(bold=True)
                ws_score.column_dimensions[get_column_letter(col_idx)].width = 15

            # 保存文件
            wb.save(file_path)
            wb.close()
            messagebox.showinfo("导出成功", f"空白模板已保存至:\n{file_path}")

        except Exception as e:
            messagebox.showerror("导出失败", f"导出空白模板失败: {e}")

    def export_student_data(self):
        """导出系统内学生数据到规定格式Excel"""
        if not self._require_openpyxl():
            return
        try:
            # 选择保存路径
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx")],
                title="导出学生数据",
                parent=self.root
            )
            if not file_path:
                return

            # 创建工作簿
            wb = Workbook()

            # 1. 学生信息Sheet
            ws_info = wb.active
            ws_info.title = "学生信息"
            # 写入表头
            for col_idx, header in enumerate(INFO_HEADERS, 1):
                cell = ws_info.cell(row=1, column=col_idx, value=header)
                cell.font = Font(bold=True)
                ws_info.column_dimensions[get_column_letter(col_idx)].width = 15

            # 写入学生数据（append 顺序追加，比逐格 cell() 定位快）
            for student in self.student_list:
                ws_info.append([
                    safe_excel_text(student.student_id),
                    safe_excel_text(student.name),
                    student.age,
                    safe_excel_text(student.sex),
                    safe_excel_text(student.grade),
                ])

            # 2. 学生成绩Sheet
            ws_score = wb.create_sheet("学生成绩")
            # 写入表头
            for col_idx, header in enumerate(SCORE_HEADERS, 1):
                cell = ws_score.cell(row=1, column=col_idx, value=header)
                cell.font = Font(bold=True)
                ws_score.column_dimensions[get_column_letter(col_idx)].width = 15

            # 写入成绩数据
            score_count = 0
            for student in self.student_list:
                for subject, score in student.scores.items():
                    ws_score.append([
                        safe_excel_text(student.student_id),
                        safe_excel_text(subject),
                        score,
                    ])
                    score_count += 1

            # 保存文件
            wb.save(file_path)
            wb.close()
            messagebox.showinfo(
                "导出成功",
                f"学生数据已导出至:\n{file_path}\n"
                f"共导出 {len(self.student_list)} 名学生，{score_count} 条成绩记录"
            )

        except Exception as e:
            messagebox.showerror("导出失败", f"导出学生数据失败: {e}")

    def import_student_data(self):
        """导入规定格式的Excel文件到系统"""
        if not self._require_openpyxl():
            return
        # 选择文件
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel文件", "*.xlsx")],
            title="选择要导入的Excel文件",
            parent=self.root
        )
        if not file_path:
            return

        try:
            if os.path.getsize(file_path) > MAX_IMPORT_FILE_SIZE:
                messagebox.showerror("导入失败", "Excel文件超过 20MB 上限，已取消导入。")
                return
        except OSError as e:
            messagebox.showerror("导入失败", f"读取Excel文件失败: {e}")
            return

        wb = None
        try:
            # 加载工作簿
            wb = load_workbook(file_path, data_only=True, read_only=True)

            # 校验Sheet是否存在
            required_sheets = ["学生信息", "学生成绩"]
            missing_sheets = [name for name in required_sheets if name not in wb.sheetnames]
            if missing_sheets:
                messagebox.showerror("格式错误", f"Excel文件缺少必要的Sheet: {'、'.join(missing_sheets)}")
                return

            ws_info = wb["学生信息"]
            ws_score = wb["学生成绩"]

            # 先校验两个Sheet的表头，再解析数据
            if not self._check_sheet_header(ws_info, INFO_HEADERS, "学生信息"):
                return
            if not self._check_sheet_header(ws_score, SCORE_HEADERS, "学生成绩"):
                return

            if ws_info.max_row > MAX_IMPORT_ROWS + 1 or ws_score.max_row > MAX_IMPORT_ROWS + 1:
                messagebox.showerror("导入失败", f"Excel数据行数超过 {MAX_IMPORT_ROWS} 行上限，已取消导入。")
                return

            # 先把数据全部解析到临时列表：解析失败时不会影响系统里已有的数据
            student_rows, invalid_students = self._parse_import_students(ws_info)
            score_rows, invalid_scores, duplicate_scores, out_of_range_scores = self._parse_import_scores(ws_score)
        except Exception as e:
            messagebox.showerror("导入失败", f"读取Excel文件失败: {e}")
            return
        finally:
            # 及时关闭工作簿，否则在 Windows 下文件可能一直被占用
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

        snapshot = self._snapshot_students()
        import_count = 0
        overwrite_count = 0
        skip_count = 0
        score_import_count = 0
        score_overwrite_count = 0
        score_skip_count = 0
        student_map = {}

        # 1. 写入学生信息
        for record in student_rows:
            student_id = record["student_id"]
            existing_student = self.find_student_by_id(student_id)
            if existing_student:
                # 询问是否覆盖；选择“否”时保留原信息，但后续仍可为其导入成绩
                if messagebox.askyesno(
                        "重复ID",
                        f"学生ID {student_id} 已存在，是否覆盖该学生信息？",
                        parent=self.root):
                    existing_student.name = record["name"]
                    existing_student.age = record["age"]
                    existing_student.sex = record["sex"]
                    existing_student.grade = record["grade"]
                    overwrite_count += 1
                else:
                    skip_count += 1
                # 已有学生保留其原有成绩，避免“覆盖信息”时把成绩一起清空
                student_map[student_id] = existing_student
                continue

            student = Student(
                record["student_id"],
                record["name"],
                record["age"],
                record["sex"],
                record["grade"],
            )
            self.student_list.append(student)
            self._student_by_id[student_id] = student
            student_map[student_id] = student
            import_count += 1

        # 2. 写入学生成绩：覆盖已有分数前先统一询问
        conflicts = []
        for student_id, subject, score in score_rows:
            student = student_map.get(student_id) or self.find_student_by_id(student_id)
            if student and subject in student.scores and student.scores[subject] != score:
                conflicts.append((student_id, subject))
        overwrite_scores = True
        if conflicts:
            overwrite_scores = messagebox.askyesno(
                "覆盖成绩",
                f"有 {len(conflicts)} 条成绩将覆盖已有分数，是否覆盖？\n"
                "选择“否”将跳过这些成绩，其余成绩正常导入。",
                parent=self.root)
        for student_id, subject, score in score_rows:
            student = student_map.get(student_id) or self.find_student_by_id(student_id)
            if not student:
                score_skip_count += 1
                continue
            if subject in student.scores and student.scores[subject] != score:
                if not overwrite_scores:
                    score_skip_count += 1
                    continue
                score_overwrite_count += 1
            student.add_score(subject, score)
            score_import_count += 1

        # 有变化才保存；保存失败回滚全部导入，不提示成功
        if import_count or overwrite_count or score_import_count:
            if not self._save_or_rollback(snapshot):
                messagebox.showerror("导入失败", "保存失败，本次导入已全部撤销。")
                return
            self.update_student_tree()

        # 导入结果提示
        result_msg = (
            f"导入完成！\n"
            f"- 新增学生: {import_count} 名\n"
            f"- 覆盖更新: {overwrite_count} 名\n"
            f"- 跳过学生: {skip_count} 条（另有 {invalid_students} 条数据无效）\n"
            f"- 成功导入成绩: {score_import_count} 条（其中覆盖已有分数 {score_overwrite_count} 条）\n"
            f"- 跳过成绩: {score_skip_count} 条（另有 {invalid_scores} 条数据无效、"
            f"{duplicate_scores} 条文件内重复已去重、{out_of_range_scores} 条越界成绩已保留请核对）"
        )
        messagebox.showinfo("导入结果", result_msg)


if __name__ == "__main__":
    root = tk.Tk()
    app = StudentManageSystemGUI(root)
    root.mainloop()
