#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
完整版志愿者时长管理系统 - 不使用pandas，用于exe编译
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import json
import hashlib
import os
import csv
from datetime import datetime

try:
    from openpyxl import Workbook, load_workbook
    HAS_OPENPYXL = True
    OPENPYXL_ERROR = None
except ImportError as e:
    HAS_OPENPYXL = False
    OPENPYXL_ERROR = str(e)

# 全局常量配置
USER_DATA_PATH = "users.json"
DATA_FILE_PATH = "all.xlsx"
MAX_TOTAL_HOURS = 60.0
MAX_SINGLE_ENTRY_HOURS = 30.0

class DataManager:
    """数据管理类，支持Excel和JSON格式"""
    
    def __init__(self):
        self.data_file = DATA_FILE_PATH
        self.records = self.load_data()
    
    def load_data(self):
        """加载数据"""
        if not os.path.exists(self.data_file):
            return []
        
        if self.data_file.endswith('.xlsx') and HAS_OPENPYXL:
            return self.load_excel_data()
        else:
            return self.load_json_data()
    
    def load_excel_data(self):
        """从Excel文件加载数据"""
        try:
            wb = load_workbook(self.data_file)
            ws = wb.active
            
            records = []
            # 跳过表头行
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0] is not None:  # 确保学号不为空
                    records.append({
                        'student_id': str(row[0]),
                        'student_name': str(row[1]) if row[1] else '',
                        'hours': float(row[2]) if row[2] else 0,
                        'timestamp': str(row[3]) if len(row) > 3 and row[3] else datetime.now().isoformat()
                    })
            return records
        except Exception as e:
            print(f"Excel读取错误: {e}")
            return []
    
    def load_json_data(self):
        """从JSON文件加载数据（备用方案）"""
        try:
            json_file = self.data_file.replace('.xlsx', '.json')
            if os.path.exists(json_file):
                with open(json_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
        except:
            pass
        return []
    
    def save_data(self):
        """保存数据"""
        if self.data_file.endswith('.xlsx') and HAS_OPENPYXL:
            return self.save_excel_data()
        else:
            return self.save_json_data()
    
    def save_excel_data(self):
        """保存到Excel文件"""
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "志愿时长记录"
            
            # 写入表头
            headers = ['学号', '姓名', '志愿时长', '记录时间']
            for col, header in enumerate(headers, 1):
                ws.cell(row=1, column=col, value=header)
            
            # 写入数据
            for row_idx, record in enumerate(self.records, 2):
                ws.cell(row=row_idx, column=1, value=record['student_id'])
                ws.cell(row=row_idx, column=2, value=record['student_name'])
                ws.cell(row=row_idx, column=3, value=record['hours'])
                ws.cell(row=row_idx, column=4, value=record['timestamp'])
            
            wb.save(self.data_file)
            return True
        except Exception as e:
            print(f"Excel保存错误: {e}")
            return self.save_json_data()  # 备用保存方案
    
    def save_json_data(self):
        """保存到JSON文件（备用方案）"""
        try:
            json_file = self.data_file.replace('.xlsx', '.json')
            with open(json_file, 'w', encoding='utf-8') as f:
                json.dump(self.records, f, ensure_ascii=False, indent=2)
            return True
        except:
            return False
    
    def add_record(self, student_id, student_name, hours):
        """添加记录"""
        record = {
            'student_id': str(student_id),
            'student_name': str(student_name),
            'hours': float(hours),
            'timestamp': datetime.now().isoformat()
        }
        self.records.append(record)
        return self.save_data()
    
    def get_student_totals(self):
        """计算每个学生的总时长"""
        totals = {}
        for record in self.records:
            key = (record['student_id'], record['student_name'])
            if key not in totals:
                totals[key] = 0
            totals[key] += record['hours']
        return totals
    
    def get_completed_students(self):
        """获取已满60小时的学生"""
        totals = self.get_student_totals()
        return {k: v for k, v in totals.items() if v >= MAX_TOTAL_HOURS}
    
    def delete_record(self, record_info):
        """删除指定的记录"""
        try:
            # 将时长转换为浮点数进行比较
            target_hours = float(record_info['志愿时长'])
            
            # 查找匹配的记录
            for i, record in enumerate(self.records):
                if (record['student_id'] == record_info['学号'] and
                    record['student_name'] == record_info['姓名'] and
                    abs(record['hours'] - target_hours) < 0.01 and  # 浮点数比较
                    record['timestamp'].startswith(record_info['日期'][:10])):  # 日期匹配（只比较日期部分）
                    
                    del self.records[i]
                    return True
            
            return False
        except Exception as e:
            print(f"删除记录错误: {e}")
            return False
    
    def import_from_excel(self, file_path):
        """从Excel文件导入数据"""
        try:
            imported_count = 0
            failed_count = 0
            errors = []
            
            if not HAS_OPENPYXL:
                error_msg = f"错误：缺少openpyxl库，无法读取Excel文件"
                if OPENPYXL_ERROR:
                    error_msg += f"\n详细错误：{OPENPYXL_ERROR}"
                error_msg += "\n解决方案："
                error_msg += "\n1. 运行 pip install openpyxl"
                error_msg += "\n2. 或使用源代码版本而非exe版本"
                error_msg += "\n3. 或将Excel文件另存为CSV格式导入"
                return 0, 0, [error_msg]
            
            # 加载Excel文件
            wb = load_workbook(file_path)
            ws = wb.active
            
            # 获取表头行，假设第一行是表头
            headers = []
            for cell in ws[1]:
                if cell.value:
                    headers.append(str(cell.value).strip())
                else:
                    headers.append("")
            
            # 查找列索引
            student_id_col = None
            student_name_col = None
            hours_col = None
            
            for i, header in enumerate(headers):
                if header in ['学号', '学生学号', 'ID', '编号']:
                    student_id_col = i
                elif header in ['姓名', '学生姓名', '名字', '学生名']:
                    student_name_col = i
                elif header in ['志愿时长', '时长', '小时', '工时', '服务时长']:
                    hours_col = i
            
            if student_id_col is None or student_name_col is None or hours_col is None:
                return 0, 0, [f"错误：未找到必要的列。需要包含：学号、姓名、志愿时长\n当前表头：{', '.join(headers)}"]
            
            # 处理数据行（从第2行开始）
            for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
                try:
                    if len(row) <= max(student_id_col, student_name_col, hours_col):
                        continue  # 跳过空行或不完整行
                    
                    student_id = str(row[student_id_col] or '').strip()
                    student_name = str(row[student_name_col] or '').strip()
                    
                    # 处理时长数据
                    hours_value = row[hours_col]
                    if hours_value is None or hours_value == '':
                        errors.append(f"第{row_num}行：时长为空")
                        failed_count += 1
                        continue
                    
                    try:
                        hours = float(hours_value)
                    except (ValueError, TypeError):
                        errors.append(f"第{row_num}行：时长格式错误 ({hours_value})")
                        failed_count += 1
                        continue
                    
                    if not student_id or not student_name:
                        errors.append(f"第{row_num}行：学号或姓名为空")
                        failed_count += 1
                        continue
                    
                    if hours <= 0 or hours > MAX_SINGLE_ENTRY_HOURS:
                        errors.append(f"第{row_num}行：时长无效 ({hours})，应在0-{MAX_SINGLE_ENTRY_HOURS}之间")
                        failed_count += 1
                        continue
                    
                    # 检查总时长限制
                    totals = self.get_student_totals()
                    key = (student_id, student_name)
                    current_total = totals.get(key, 0)
                    
                    if current_total >= MAX_TOTAL_HOURS:
                        errors.append(f"第{row_num}行：该生时长已满 ({current_total:.2f})")
                        failed_count += 1
                        continue
                    
                    if current_total + hours > MAX_TOTAL_HOURS:
                        remaining = MAX_TOTAL_HOURS - current_total
                        errors.append(f"第{row_num}行：总时长将超限，最多还可记录 {remaining:.2f} 小时")
                        failed_count += 1
                        continue
                    
                    # 添加记录
                    record = {
                        'student_id': student_id,
                        'student_name': student_name,
                        'hours': hours,
                        'timestamp': datetime.now().isoformat()
                    }
                    self.records.append(record)
                    imported_count += 1
                    
                except Exception as e:
                    errors.append(f"第{row_num}行：处理错误 - {str(e)}")
                    failed_count += 1
            
            if imported_count > 0:
                self.save_data()
            
            return imported_count, failed_count, errors
            
        except Exception as e:
            return 0, 0, [f"Excel文件读取错误：{str(e)}"]

class UserManager:
    """用户管理类"""
    
    def __init__(self):
        self.users_file = USER_DATA_PATH
        self.users = self.load_users()
        
    def load_users(self):
        if os.path.exists(self.users_file):
            try:
                with open(self.users_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def save_users(self):
        try:
            with open(self.users_file, 'w', encoding='utf-8') as f:
                json.dump(self.users, f, ensure_ascii=False, indent=2)
            return True
        except:
            return False
    
    def hash_password(self, password):
        return hashlib.sha256(password.encode()).hexdigest()
    
    def register_user(self, username, password):
        if username in self.users:
            return False, "用户名已存在"
        
        if len(username) < 3:
            return False, "用户名至少3个字符"
        
        if len(password) < 6:
            return False, "密码至少6个字符"
        
        self.users[username] = {
            'password': self.hash_password(password),
            'role': 'user'
        }
        
        if self.save_users():
            return True, "注册成功"
        else:
            return False, "保存失败"
    
    def login(self, username, password):
        if username == "admin" and password == "admin":
            return True, "admin"
        
        if username not in self.users:
            return False, "用户不存在"
        
        if self.users[username]['password'] == self.hash_password(password):
            return True, self.users[username].get('role', 'user')
        else:
            return False, "密码错误"

class LoginWindow:
    """登录窗口类"""
    
    def __init__(self, on_login_success):
        self.on_login_success = on_login_success
        self.user_manager = UserManager()
        self.root = tk.Tk()
        self.root.title("登录 - 计算机与信息系青年志愿者协会时长信息管理系统")
        self.root.geometry("400x300")
        self.root.resizable(False, False)
        
        # 设置窗口图标
        try:
            if os.path.exists("b_3b21e87429390c6aeb1fd2a6daae4a4b.jpg"):
                # 如果有ico文件，优先使用
                if os.path.exists("volunteer_icon.ico"):
                    self.root.iconbitmap("volunteer_icon.ico")
        except:
            pass  # 忽略图标设置错误
        
        self.center_window()
        self.create_widgets()
        
    def center_window(self):
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        main_frame = ttk.Frame(self.root, padding="30")
        main_frame.pack(expand=True, fill=tk.BOTH)
        
        title_label = ttk.Label(main_frame, text="计算机与信息系青年志愿者协会\n时长信息管理系统", 
                               font=("微软雅黑", 14, "bold"), anchor="center")
        title_label.pack(pady=(0, 30))
        
        form_frame = ttk.Frame(main_frame)
        form_frame.pack(expand=True)
        
        ttk.Label(form_frame, text="用户名:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky="e", padx=(0, 10), pady=10)
        self.username_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20)
        self.username_entry.grid(row=0, column=1, pady=10)
        
        ttk.Label(form_frame, text="密码:", font=("微软雅黑", 10)).grid(row=1, column=0, sticky="e", padx=(0, 10), pady=10)
        self.password_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20, show="*")
        self.password_entry.grid(row=1, column=1, pady=10)
        
        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=2, column=0, columnspan=2, pady=20)
        
        login_btn = ttk.Button(button_frame, text="登录", command=self.login, width=10)
        login_btn.pack(side=tk.LEFT, padx=5)
        
        register_btn = ttk.Button(button_frame, text="注册", command=self.show_register, width=10)
        register_btn.pack(side=tk.LEFT, padx=5)
        
        # 底部项目信息
        info_frame = ttk.Frame(main_frame)
        info_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(20, 0))
        
        version_label = ttk.Label(info_frame, text="v3.0 多选删除版", 
                                 font=("微软雅黑", 8), foreground="gray")
        version_label.pack()
        
        github_label = ttk.Label(info_frame, text="获取帮助: https://github.com/MYH170", 
                                font=("微软雅黑", 8), foreground="blue", cursor="hand2")
        github_label.pack(pady=(5, 0))
        github_label.bind("<Button-1>", self.open_github_link)
        
        self.root.bind('<Return>', lambda e: self.login())
        self.username_entry.focus()
    
    def login(self):
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        
        if not username or not password:
            messagebox.showwarning("输入错误", "请输入用户名和密码")
            return
        
        success, result = self.user_manager.login(username, password)
        
        if success:
            self.root.destroy()
            self.on_login_success(username, result)
        else:
            messagebox.showerror("登录失败", result)
            self.password_entry.delete(0, tk.END)
    
    def show_register(self):
        RegisterWindow(self.root, self.user_manager)
    
    def open_github_link(self, event):
        """打开GitHub项目链接"""
        import webbrowser
        try:
            webbrowser.open("https://github.com/MYH170")
        except Exception as e:
            messagebox.showinfo("提示", f"无法打开链接，请手动访问：\nhttps://github.com/MYH170\n\n错误：{e}")
    
    def run(self):
        self.root.mainloop()

class RegisterWindow:
    """注册窗口类"""
    
    def __init__(self, parent, user_manager):
        self.user_manager = user_manager
        self.window = tk.Toplevel(parent)
        self.window.title("用户注册")
        self.window.geometry("350x250")
        self.window.resizable(False, False)
        self.window.grab_set()
        
        self.center_window()
        self.create_widgets()
    
    def center_window(self):
        self.window.update_idletasks()
        width = self.window.winfo_width()
        height = self.window.winfo_height()
        x = (self.window.winfo_screenwidth() // 2) - (width // 2)
        y = (self.window.winfo_screenheight() // 2) - (height // 2)
        self.window.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        main_frame = ttk.Frame(self.window, padding="20")
        main_frame.pack(expand=True, fill=tk.BOTH)
        
        ttk.Label(main_frame, text="用户注册", font=("微软雅黑", 12, "bold")).pack(pady=(0, 20))
        
        form_frame = ttk.Frame(main_frame)
        form_frame.pack(expand=True)
        
        ttk.Label(form_frame, text="用户名:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky="e", padx=(0, 10), pady=10)
        self.username_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20)
        self.username_entry.grid(row=0, column=1, pady=10)
        
        ttk.Label(form_frame, text="密码:", font=("微软雅黑", 10)).grid(row=1, column=0, sticky="e", padx=(0, 10), pady=10)
        self.password_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20, show="*")
        self.password_entry.grid(row=1, column=1, pady=10)
        
        ttk.Label(form_frame, text="确认密码:", font=("微软雅黑", 10)).grid(row=2, column=0, sticky="e", padx=(0, 10), pady=10)
        self.confirm_password_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20, show="*")
        self.confirm_password_entry.grid(row=2, column=1, pady=10)
        
        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=20)
        
        register_btn = ttk.Button(button_frame, text="注册", command=self.register, width=10)
        register_btn.pack(side=tk.LEFT, padx=5)
        
        cancel_btn = ttk.Button(button_frame, text="取消", command=self.window.destroy, width=10)
        cancel_btn.pack(side=tk.LEFT, padx=5)
        
        self.window.bind('<Return>', lambda e: self.register())
        self.username_entry.focus()
    
    def register(self):
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        confirm_password = self.confirm_password_entry.get().strip()
        
        if not all([username, password, confirm_password]):
            messagebox.showwarning("输入错误", "请填写所有字段")
            return
        
        if password != confirm_password:
            messagebox.showerror("密码错误", "两次输入的密码不一致")
            return
        
        success, message = self.user_manager.register_user(username, password)
        
        if success:
            messagebox.showinfo("注册成功", message)
            self.window.destroy()
        else:
            messagebox.showerror("注册失败", message)

class VolunteerApp(tk.Tk):
    """主应用程序"""
    
    def __init__(self, username, role):
        super().__init__()
        self.username = username
        self.role = role
        self.title("计算机与信息系青年志愿者协会时长信息管理系统")
        self.geometry("850x600")
        
        # 设置窗口图标
        try:
            if os.path.exists("volunteer_icon.ico"):
                self.iconbitmap("volunteer_icon.ico")
        except:
            pass  # 忽略图标设置错误
        
        self.data_manager = DataManager()
        
        # 配置样式
        self.configure_styles()
        
        self.create_widgets()
        self.refresh_display()
    
    def configure_styles(self):
        """配置界面样式"""
        style = ttk.Style()
        # 创建危险按钮样式（红色）
        style.configure("Danger.TButton", foreground="red")
    
    def create_widgets(self):
        # 顶部用户信息框架
        user_frame = ttk.Frame(self, padding="10")
        user_frame.pack(fill=tk.X)
        
        welcome_text = f"欢迎，{self.username} ({'管理员' if self.role == 'admin' else '用户'})"
        ttk.Label(user_frame, text=welcome_text, font=("微软雅黑", 10, "bold")).pack(side=tk.LEFT)
        
        ttk.Button(user_frame, text="退出登录", command=self.logout).pack(side=tk.RIGHT)
        
        # 输入框架
        input_frame = ttk.Frame(self, padding="10")
        input_frame.pack(fill=tk.X)

        ttk.Label(input_frame, text="学号:", font=("微软雅黑", 9)).pack(side=tk.LEFT, padx=(0, 5))
        self.id_entry = ttk.Entry(input_frame, width=15, font=("微软雅黑", 9))
        self.id_entry.pack(side=tk.LEFT, padx=5)

        ttk.Label(input_frame, text="姓名:", font=("微软雅黑", 9)).pack(side=tk.LEFT, padx=(10, 5))
        self.name_entry = ttk.Entry(input_frame, width=15, font=("微软雅黑", 9))
        self.name_entry.pack(side=tk.LEFT, padx=5)

        ttk.Label(input_frame, text="本次时长:", font=("微软雅黑", 9)).pack(side=tk.LEFT, padx=(10, 5))
        self.hours_entry = ttk.Entry(input_frame, width=10, font=("微软雅黑", 9))
        self.hours_entry.pack(side=tk.LEFT, padx=5)

        ttk.Button(input_frame, text="添加记录", command=self.add_single_entry).pack(side=tk.LEFT, padx=10)
        ttk.Button(input_frame, text="批量导入", command=self.batch_import).pack(side=tk.LEFT, padx=5)

        # 中部显示区域
        display_frame = ttk.Frame(self, padding="10")
        display_frame.pack(expand=True, fill=tk.BOTH)

        # 创建Treeview表格支持多选
        self.tree = ttk.Treeview(display_frame, selectmode='extended', height=15)
        self.tree["columns"] = ("序号", "学号", "姓名", "时长", "日期")
        self.tree["show"] = "headings"
        
        # 设置列标题和宽度
        self.tree.heading("序号", text="序号")
        self.tree.heading("学号", text="学号")
        self.tree.heading("姓名", text="姓名")
        self.tree.heading("时长", text="时长")
        self.tree.heading("日期", text="日期")
        
        self.tree.column("序号", width=60, anchor="center")
        self.tree.column("学号", width=120, anchor="center")
        self.tree.column("姓名", width=120, anchor="center")
        self.tree.column("时长", width=80, anchor="center")
        self.tree.column("日期", width=120, anchor="center")
        
        # 滚动条
        v_scrollbar = ttk.Scrollbar(display_frame, command=self.tree.yview)
        h_scrollbar = ttk.Scrollbar(display_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        
        self.tree.config(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(expand=True, fill=tk.BOTH)
        
        # 备用文本区域（用于统计信息显示）
        self.text_area = tk.Text(display_frame, wrap=tk.NONE, font=("Consolas", 10), height=0)
        self.text_area.pack_forget()  # 初始隐藏

        # 多选操作按钮框架
        multi_select_frame = ttk.Frame(self, padding="5")
        multi_select_frame.pack(fill=tk.X)
        
        ttk.Button(multi_select_frame, text="全选", command=self.select_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(multi_select_frame, text="取消选择", command=self.clear_selection).pack(side=tk.LEFT, padx=5)
        ttk.Button(multi_select_frame, text="删除选中记录", command=self.delete_selected, 
                  style="Danger.TButton").pack(side=tk.LEFT, padx=20)
        
        # 选中信息标签
        self.selection_label = ttk.Label(multi_select_frame, text="未选择记录", font=("微软雅黑", 9))
        self.selection_label.pack(side=tk.RIGHT, padx=10)
        
        # 绑定选择事件
        self.tree.bind('<<TreeviewSelect>>', self.on_selection_change)

        # 底部功能按钮
        button_frame = ttk.Frame(self, padding="10")
        button_frame.pack(fill=tk.X)

        ttk.Button(button_frame, text="查看所有记录", command=self.show_all_records).pack(side=tk.LEFT, expand=True)
        ttk.Button(button_frame, text="查看时长总数", command=self.show_totals).pack(side=tk.LEFT, expand=True)
        ttk.Button(button_frame, text="查看已满60小时名单", command=self.show_completed).pack(side=tk.LEFT, expand=True)
        ttk.Button(button_frame, text="关于", command=self.show_about).pack(side=tk.LEFT, expand=True)
        
        # 底部帮助信息框架
        help_frame = ttk.Frame(self, padding="5")
        help_frame.pack(fill=tk.X, side=tk.BOTTOM)
        
        # 版本信息
        version_label = ttk.Label(help_frame, text="v3.0 多选删除版", 
                                 font=("微软雅黑", 8), foreground="gray")
        version_label.pack(side=tk.LEFT)
        
        # 帮助链接
        help_label = ttk.Label(help_frame, text="获取帮助请访问: https://github.com/MYH170", 
                              font=("微软雅黑", 8), foreground="blue", cursor="hand2")
        help_label.pack(side=tk.RIGHT)
        
        # 绑定点击事件打开链接
        help_label.bind("<Button-1>", self.open_github_link)
    
    def logout(self):
        result = messagebox.askyesno("确认退出", "确定要退出登录吗？")
        if result:
            self.destroy()
            main()
    
    def update_display(self, content):
        # 如果内容是记录列表，显示在Treeview中
        if isinstance(content, list) and len(content) > 0 and isinstance(content[0], dict):
            self.display_records_in_tree(content)
        else:
            # 否则显示在文本区域
            self.show_text_content(content)
    
    def display_records_in_tree(self, records):
        """在Treeview中显示记录"""
        # 清空现有数据
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # 隐藏文本区域，显示表格
        self.text_area.pack_forget()
        self.tree.pack(expand=True, fill=tk.BOTH)
        
        # 插入记录
        for i, record in enumerate(records, 1):
            self.tree.insert("", "end", values=(
                i,
                record.get('学号', ''),
                record.get('姓名', ''),
                record.get('志愿时长', ''),
                record.get('日期', '')
            ))
    
    def show_text_content(self, content):
        """在文本区域显示内容"""
        # 隐藏表格，显示文本区域
        self.tree.pack_forget()
        self.text_area.pack(expand=True, fill=tk.BOTH)
        
        # 更新文本内容
        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, content)
    
    def refresh_display(self):
        self.data_manager.records = self.data_manager.load_data()
        self.show_totals()
    
    def on_selection_change(self, event):
        """处理选择变化事件"""
        selected_items = self.tree.selection()
        count = len(selected_items)
        
        if count == 0:
            self.selection_label.config(text="未选择记录")
        elif count == 1:
            self.selection_label.config(text="已选择 1 条记录")
        else:
            self.selection_label.config(text=f"已选择 {count} 条记录")
    
    def select_all(self):
        """全选所有记录"""
        all_items = self.tree.get_children()
        self.tree.selection_set(all_items)
    
    def clear_selection(self):
        """清除所有选择"""
        self.tree.selection_remove(self.tree.selection())
    
    def delete_selected(self):
        """删除选中的记录"""
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showwarning("删除失败", "请先选择要删除的记录！")
            return
        
        count = len(selected_items)
        
        # 确认删除
        result = messagebox.askyesno(
            "确认删除", 
            f"确定要删除选中的 {count} 条记录吗？\n\n此操作不可撤销！"
        )
        
        if not result:
            return
        
        # 获取要删除的记录信息
        records_to_delete = []
        for item in selected_items:
            values = self.tree.item(item, 'values')
            if len(values) >= 5:
                # 根据学号、姓名、时长、日期来匹配记录
                record_info = {
                    '学号': values[1],
                    '姓名': values[2], 
                    '志愿时长': values[3],
                    '日期': values[4]
                }
                records_to_delete.append(record_info)
        
        # 执行删除
        deleted_count = 0
        for record_info in records_to_delete:
            success = self.data_manager.delete_record(record_info)
            if success:
                deleted_count += 1
        
        if deleted_count > 0:
            self.data_manager.save_data()
            messagebox.showinfo("删除成功", f"成功删除 {deleted_count} 条记录")
            self.refresh_display()
            self.show_all_records()  # 重新显示所有记录
        else:
            messagebox.showerror("删除失败", "没有找到匹配的记录进行删除")
    
    def add_single_entry(self):
        student_id = self.id_entry.get().strip()
        student_name = self.name_entry.get().strip()
        hours_str = self.hours_entry.get().strip()

        if not all([student_id, student_name, hours_str]):
            messagebox.showwarning("输入错误", "学号、姓名和时长均不能为空！")
            return

        try:
            hours_to_add = float(hours_str)
        except ValueError:
            messagebox.showwarning("输入错误", "时长必须是有效的数字！")
            return

        if hours_to_add <= 0 or hours_to_add > MAX_SINGLE_ENTRY_HOURS:
            messagebox.showerror("输入错误", f"单次时长必须 > 0 且 <= {MAX_SINGLE_ENTRY_HOURS}")
            return

        # 检查总时长限制
        totals = self.data_manager.get_student_totals()
        key = (student_id, student_name)
        current_total = totals.get(key, 0)

        if current_total >= MAX_TOTAL_HOURS:
            messagebox.showerror("添加失败", f"该生时长已满 ({current_total:.2f} / {MAX_TOTAL_HOURS})")
            return

        if current_total + hours_to_add > MAX_TOTAL_HOURS:
            remaining = MAX_TOTAL_HOURS - current_total
            messagebox.showerror("添加失败", f"总时长将超限。最多还可记录 {remaining:.2f} 小时")
            return

        # 添加记录
        if self.data_manager.add_record(student_id, student_name, hours_to_add):
            messagebox.showinfo("成功", "记录添加成功！")
            self.id_entry.delete(0, tk.END)
            self.name_entry.delete(0, tk.END)
            self.hours_entry.delete(0, tk.END)
            self.refresh_display()
        else:
            messagebox.showerror("失败", "保存记录失败！")
    
    def batch_import(self):
        file_path = filedialog.askopenfilename(
            title="请选择要导入的Excel文件",
            filetypes=[("Excel Files", "*.xlsx"), ("Excel Files (旧版)", "*.xls"), ("所有文件", "*.*")]
        )
        if not file_path:
            return

        imported_count, failed_count, errors = self.data_manager.import_from_excel(file_path)
        
        summary = f"导入完成：成功 {imported_count} 条，失败 {failed_count} 条"
        
        if errors:
            error_text = "\n".join(errors[:10])  # 只显示前10个错误
            if len(errors) > 10:
                error_text += f"\n... 还有 {len(errors) - 10} 个错误"
            
            report = f"--- 批量导入报告 ---\n\n{summary}\n\n错误详情：\n{error_text}"
        else:
            report = f"--- 批量导入报告 ---\n\n{summary}\n\n所有记录导入成功！"
        
        self.update_display(report)
        messagebox.showinfo("导入完成", summary)
        self.refresh_display()
    
    def show_all_records(self):
        if not self.data_manager.records:
            self.update_display("--- 所有记录 ---\n\n暂无记录。")
        else:
            # 转换记录格式以在Treeview中显示
            display_records = []
            for record in self.data_manager.records:
                timestamp = record.get('timestamp', '')[:19].replace('T', ' ')
                display_record = {
                    '学号': record['student_id'],
                    '姓名': record['student_name'], 
                    '志愿时长': f"{record['hours']:.2f}",
                    '日期': timestamp[:10]  # 只显示日期部分
                }
                display_records.append(display_record)
            
            self.update_display(display_records)
    
    def show_totals(self):
        totals = self.data_manager.get_student_totals()
        if not totals:
            self.update_display("--- 时长总数 ---\n\n暂无数据。")
        else:
            content = "--- 时长总数 ---\n\n"
            content += f"{'学号':<12} {'姓名':<10} {'总时长':<10}\n"
            content += "-" * 40 + "\n"
            
            for (student_id, student_name), total_hours in totals.items():
                content += f"{student_id:<12} {student_name:<10} {total_hours:<10.2f}\n"
            
            self.update_display(content)
    
    def show_completed(self):
        completed = self.data_manager.get_completed_students()
        if not completed:
            self.update_display(f"--- 已满 {MAX_TOTAL_HOURS} 小时名单 ---\n\n目前没有学生的时长达标。")
        else:
            content = f"--- 已满 {MAX_TOTAL_HOURS} 小时名单 ---\n\n"
            content += f"{'学号':<12} {'姓名':<10} {'总时长':<10}\n"
            content += "-" * 40 + "\n"
            
            for (student_id, student_name), total_hours in completed.items():
                content += f"{student_id:<12} {student_name:<10} {total_hours:<10.2f}\n"
            
            self.update_display(content)
    
    def show_about(self):
        """显示关于信息"""
        about_text = """
# 志愿者时长管理系统 v3.0

## 📋 系统信息
- 版本：v3.0 多选删除版
- 开发者：MYH170 (合肥工业大学)
- 项目更新：https://github.com/MYH170

## ✨ 主要功能
- 志愿时长记录与管理
- 用户登录注册系统
- Excel批量导入功能
- 多选批量删除功能
- 数据统计与查询

## 🆕 v3.0 新特性
- ✅ 表格化显示记录
- ✅ 多选删除功能
- ✅ 全选/取消选择
- ✅ 实时选择计数
- ✅ 完整openpyxl集成

## 💡 使用提示
- 默认管理员账号：admin/admin
- 支持Excel格式批量导入
- 单次时长限制：15小时
- 总时长上限：60小时

## 🔧 技术栈
- Python + Tkinter
- openpyxl (Excel处理)
- PyInstaller (打包)

感谢使用！如有问题请访问项目网址获取更新。
        """
        self.show_text_content(about_text)
    
    def open_github_link(self, event):
        """打开GitHub项目链接"""
        import webbrowser
        try:
            webbrowser.open("https://github.com/MYH170")
        except Exception as e:
            messagebox.showinfo("提示", f"无法打开链接，请手动访问：\nhttps://github.com/MYH170\n\n错误：{e}")

def main():
    """主程序入口"""
    def on_login_success(username, role):
        app = VolunteerApp(username, role)
        app.mainloop()
    
    login_window = LoginWindow(on_login_success)
    login_window.run()

if __name__ == "__main__":
    main()
