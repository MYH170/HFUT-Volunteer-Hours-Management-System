import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
import json
import hashlib

# --- 全局常量配置 ---
# 注意：请务必根据您的实际情况修改此文件路径！
FILE_PATH = "C:\\Users\\yuhangmu\\Desktop\\all.xlsx"
USER_DATA_PATH = "users.json"
MAX_TOTAL_HOURS = 60.0
MAX_SINGLE_ENTRY_HOURS = 30.0
COLUMNS = ['学号', '姓名', '志愿时长']


class UserManager:
    """用户管理类，处理用户注册、登录和数据存储"""
    
    def __init__(self):
        self.users_file = USER_DATA_PATH
        self.users = self.load_users()
        
    def load_users(self):
        """加载用户数据"""
        if os.path.exists(self.users_file):
            try:
                with open(self.users_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def save_users(self):
        """保存用户数据"""
        try:
            with open(self.users_file, 'w', encoding='utf-8') as f:
                json.dump(self.users, f, ensure_ascii=False, indent=2)
            return True
        except:
            return False
    
    def hash_password(self, password):
        """密码哈希"""
        return hashlib.sha256(password.encode()).hexdigest()
    
    def register_user(self, username, password):
        """注册新用户"""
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
        """用户登录验证"""
        # 管理员账号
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
        
        # 居中显示窗口
        self.center_window()
        
        self.create_widgets()
        
    def center_window(self):
        """将窗口居中显示"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        """创建登录界面组件"""
        # 主框架
        main_frame = ttk.Frame(self.root, padding="30")
        main_frame.pack(expand=True, fill=tk.BOTH)
        
        # 标题
        title_label = ttk.Label(main_frame, text="计算机与信息系青年志愿者协会\n时长信息管理系统", 
                               font=("微软雅黑", 14, "bold"), anchor="center")
        title_label.pack(pady=(0, 30))
        
        # 登录表单框架
        form_frame = ttk.Frame(main_frame)
        form_frame.pack(expand=True)
        
        # 用户名
        ttk.Label(form_frame, text="用户名:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky="e", padx=(0, 10), pady=10)
        self.username_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20)
        self.username_entry.grid(row=0, column=1, pady=10)
        
        # 密码
        ttk.Label(form_frame, text="密码:", font=("微软雅黑", 10)).grid(row=1, column=0, sticky="e", padx=(0, 10), pady=10)
        self.password_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20, show="*")
        self.password_entry.grid(row=1, column=1, pady=10)
        
        # 按钮框架
        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=2, column=0, columnspan=2, pady=20)
        
        # 登录按钮
        login_btn = ttk.Button(button_frame, text="登录", command=self.login, width=10)
        login_btn.pack(side=tk.LEFT, padx=5)
        
        # 注册按钮
        register_btn = ttk.Button(button_frame, text="注册", command=self.show_register, width=10)
        register_btn.pack(side=tk.LEFT, padx=5)
        
        # 绑定回车键
        self.root.bind('<Return>', lambda e: self.login())
        
        # 设置焦点
        self.username_entry.focus()
    
    def login(self):
        """处理登录"""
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
        """显示注册窗口"""
        RegisterWindow(self.root, self.user_manager)
    
    def run(self):
        """运行登录窗口"""
        self.root.mainloop()


class RegisterWindow:
    """注册窗口类"""
    
    def __init__(self, parent, user_manager):
        self.user_manager = user_manager
        self.window = tk.Toplevel(parent)
        self.window.title("用户注册")
        self.window.geometry("350x250")
        self.window.resizable(False, False)
        self.window.grab_set()  # 模态窗口
        
        # 居中显示
        self.center_window()
        
        self.create_widgets()
    
    def center_window(self):
        """将窗口居中显示"""
        self.window.update_idletasks()
        width = self.window.winfo_width()
        height = self.window.winfo_height()
        x = (self.window.winfo_screenwidth() // 2) - (width // 2)
        y = (self.window.winfo_screenheight() // 2) - (height // 2)
        self.window.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        """创建注册界面组件"""
        main_frame = ttk.Frame(self.window, padding="20")
        main_frame.pack(expand=True, fill=tk.BOTH)
        
        # 标题
        ttk.Label(main_frame, text="用户注册", font=("微软雅黑", 12, "bold")).pack(pady=(0, 20))
        
        # 表单框架
        form_frame = ttk.Frame(main_frame)
        form_frame.pack(expand=True)
        
        # 用户名
        ttk.Label(form_frame, text="用户名:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky="e", padx=(0, 10), pady=10)
        self.username_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20)
        self.username_entry.grid(row=0, column=1, pady=10)
        
        # 密码
        ttk.Label(form_frame, text="密码:", font=("微软雅黑", 10)).grid(row=1, column=0, sticky="e", padx=(0, 10), pady=10)
        self.password_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20, show="*")
        self.password_entry.grid(row=1, column=1, pady=10)
        
        # 确认密码
        ttk.Label(form_frame, text="确认密码:", font=("微软雅黑", 10)).grid(row=2, column=0, sticky="e", padx=(0, 10), pady=10)
        self.confirm_password_entry = ttk.Entry(form_frame, font=("微软雅黑", 10), width=20, show="*")
        self.confirm_password_entry.grid(row=2, column=1, pady=10)
        
        # 按钮框架
        button_frame = ttk.Frame(form_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=20)
        
        # 注册按钮
        register_btn = ttk.Button(button_frame, text="注册", command=self.register, width=10)
        register_btn.pack(side=tk.LEFT, padx=5)
        
        # 取消按钮
        cancel_btn = ttk.Button(button_frame, text="取消", command=self.window.destroy, width=10)
        cancel_btn.pack(side=tk.LEFT, padx=5)
        
        # 绑定回车键
        self.window.bind('<Return>', lambda e: self.register())
        
        # 设置焦点
        self.username_entry.focus()
    
    def register(self):
        """处理注册"""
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
    def __init__(self, username, role):
        super().__init__()
        self.username = username
        self.role = role
        self.title("计算机与信息系青年志愿者协会时长信息管理系统")
        self.geometry("850x600")

        # 数据存储
        self.df = None
        self.student_totals = None

        # 创建UI界面
        self._create_widgets()

        # 启动时加载数据
        self.load_data()

    def _create_widgets(self):
        # --- 顶部用户信息框架 ---
        user_frame = ttk.Frame(self, padding="10")
        user_frame.pack(fill=tk.X)
        
        welcome_text = f"欢迎，{self.username} ({'管理员' if self.role == 'admin' else '用户'})"
        ttk.Label(user_frame, text=welcome_text, font=("微软雅黑", 10, "bold")).pack(side=tk.LEFT)
        
        # 退出登录按钮
        ttk.Button(user_frame, text="退出登录", command=self.logout).pack(side=tk.RIGHT)
        
        # --- 输入框架 ---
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

        # --- 中部显示区域 ---
        display_frame = ttk.Frame(self, padding="10")
        display_frame.pack(expand=True, fill=tk.BOTH)

        self.text_area = tk.Text(display_frame, wrap=tk.NONE, font=("Consolas", 10))
        
        # 添加水平和垂直滚动条
        v_scrollbar = ttk.Scrollbar(display_frame, command=self.text_area.yview)
        h_scrollbar = ttk.Scrollbar(display_frame, orient=tk.HORIZONTAL, command=self.text_area.xview)
        
        self.text_area.config(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.text_area.pack(expand=True, fill=tk.BOTH)

        # --- 底部功能按钮 ---
        button_frame = ttk.Frame(self, padding="10")
        button_frame.pack(fill=tk.X)

        ttk.Button(button_frame, text="查看所有记录", command=self.show_all_records).pack(side=tk.LEFT, expand=True)
        ttk.Button(button_frame, text="查看时长总数", command=self.show_totals).pack(side=tk.LEFT, expand=True)
        ttk.Button(button_frame, text="查看已满60小时名单", command=self.show_completed).pack(side=tk.LEFT, expand=True)
    
    def logout(self):
        """退出登录"""
        result = messagebox.askyesno("确认退出", "确定要退出登录吗？")
        if result:
            self.destroy()
            main()

    def load_data(self):
        """从Excel文件加载数据到pandas DataFrame"""
        try:
            if not os.path.exists(FILE_PATH):
                # 如果文件不存在，创建一个带表头的新文件
                df_new = pd.DataFrame(columns=COLUMNS)
                df_new.to_excel(FILE_PATH, index=False)
                self.df = df_new
                self._update_display(f"文件不存在，已在桌面创建新的 '{os.path.basename(FILE_PATH)}'。")
            else:
                # 读取文件
                self.df = pd.read_excel(FILE_PATH)
                # 确保列名正确
                self.df.columns = COLUMNS
                self._update_display(f"成功加载 {len(self.df)} 条记录。")

            # 计算总数
            self._calculate_totals()
        except Exception as e:
            messagebox.showerror("加载失败", f"无法读取或创建文件 '{FILE_PATH}'。\n错误: {e}")
            self.df = pd.DataFrame(columns=COLUMNS)  # 创建一个空的DataFrame以避免后续错误
            self._calculate_totals()

    def _calculate_totals(self):
        """根据当前DataFrame计算每个学生的总时长"""
        if self.df.empty:
            self.student_totals = pd.Series(dtype='float64')
        else:
            self.student_totals = self.df.groupby(['学号', '姓名'])['志愿时长'].sum()

    def _update_display(self, content):
        """更新文本显示区域的内容"""
        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, content)

    def _validate_entry(self, student_id, student_name, hours_to_add, totals):
        """
        验证单条记录是否符合规则
        :param totals: 用于验证的总数Series (可以是全局的或临时的)
        :return: 如果验证失败，返回错误信息字符串；如果成功，返回None
        """
        if hours_to_add <= 0 or hours_to_add > MAX_SINGLE_ENTRY_HOURS:
            return f"单次时长 ({hours_to_add}) 必须 > 0 且 <= {MAX_SINGLE_ENTRY_HOURS}。"

        # 使用元组 (学号, 姓名) 作为索引
        student_key = (student_id, student_name)
        current_total = totals.get(student_key, 0)

        if current_total >= MAX_TOTAL_HOURS:
            return f"该生时长已满 ({current_total:.2f} / {MAX_TOTAL_HOURS})。"

        if current_total + hours_to_add > MAX_TOTAL_HOURS:
            remaining = MAX_TOTAL_HOURS - current_total
            return f"总时长将超限。最多还可记录 {remaining:.2f} 小时。"

        return None  # 验证通过

    def _save_data(self):
        """将DataFrame保存回Excel文件"""
        try:
            self.df.to_excel(FILE_PATH, index=False)
            return True
        except Exception as e:
            messagebox.showerror("保存失败", f"无法写入文件 '{FILE_PATH}'。\n错误: {e}")
            return False

    def add_single_entry(self):
        """添加单条记录"""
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

        # 验证逻辑
        error_message = self._validate_entry(student_id, student_name, hours_to_add, self.student_totals)
        if error_message:
            messagebox.showerror("【报警】添加失败", error_message)
            return

        # 添加数据
        new_entry = pd.DataFrame([[student_id, student_name, hours_to_add]], columns=COLUMNS)
        self.df = pd.concat([self.df, new_entry], ignore_index=True)

        # 保存并刷新
        if self._save_data():
            messagebox.showinfo("成功", "记录添加成功！")
            self.id_entry.delete(0, tk.END)
            self.name_entry.delete(0, tk.END)
            self.hours_entry.delete(0, tk.END)
            self.load_data()  # 重新加载并计算总数
            self.show_totals()  # 刷新视图

    def batch_import(self):
        """从选择的Excel文件批量导入数据"""
        file_path = filedialog.askopenfilename(
            title="请选择要导入的Excel文件",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not file_path:
            return

        try:
            import_df = pd.read_excel(file_path)
            import_df.columns = COLUMNS
        except Exception as e:
            messagebox.showerror("导入失败", f"无法读取导入文件。\n错误: {e}")
            return

        valid_entries = []
        report_lines = [f"--- 从 {os.path.basename(file_path)} 批量导入报告 ---\n"]

        # 创建一个临时总计，用于在导入过程中动态更新
        temp_totals = self.student_totals.copy()

        for index, row in import_df.iterrows():
            student_id = str(row['学号']).strip()
            student_name = str(row['姓名']).strip()
            try:
                hours_to_add = float(row['志愿时长'])
            except (ValueError, TypeError):
                report_lines.append(f"失败: 第 {index + 2} 行时长格式错误，已跳过。")
                continue

            error_message = self._validate_entry(student_id, student_name, hours_to_add, temp_totals)
            if error_message:
                report_lines.append(f"失败: 第 {index + 2} 行 ({student_id}, {student_name}) - {error_message}")
            else:
                valid_entries.append(row)
                # 更新临时总数，以保证同一次导入的累计值正确
                student_key = (student_id, student_name)
                temp_totals[student_key] = temp_totals.get(student_key, 0) + hours_to_add

        # 将所有验证通过的记录一次性添加到主DataFrame
        if valid_entries:
            df_to_add = pd.DataFrame(valid_entries)
            self.df = pd.concat([self.df, df_to_add], ignore_index=True)
            if not self._save_data():
                self.load_data()  # 如果保存失败，重新加载以撤销更改
                return

        success_count = len(valid_entries)
        fail_count = len(import_df) - success_count
        summary = f"成功导入 {success_count} 条，失败 {fail_count} 条。\n"
        report_lines.insert(1, summary)

        self._update_display("\n".join(report_lines))
        messagebox.showinfo("导入完成", summary + "详情请见主显示区。")
        self.load_data()  # 重新加载以刷新最终状态
        self.show_totals()

    def show_all_records(self):
        """显示所有原始记录"""
        if self.df.empty:
            self._update_display("--- 所有记录 ---\n\n暂无记录。")
        else:
            # 使用格式化字符串来改善对齐
            content = "--- 所有记录 ---\n\n"
            content += f"{'学号':<12} {'姓名':<10} {'志愿时长':<10}\n"
            content += "-" * 40 + "\n"
            
            for _, row in self.df.iterrows():
                content += f"{str(row['学号']):<12} {str(row['姓名']):<10} {row['志愿时长']:<10.2f}\n"
            
            self._update_display(content)

    def show_totals(self):
        """显示每个学生的总时长"""
        if self.student_totals.empty:
            self._update_display("--- 时长总数 ---\n\n暂无数据。")
        else:
            content = "--- 时长总数 ---\n\n"
            content += f"{'学号':<12} {'姓名':<10} {'总时长':<10}\n"
            content += "-" * 40 + "\n"
            
            for (student_id, student_name), total_hours in self.student_totals.items():
                content += f"{str(student_id):<12} {str(student_name):<10} {total_hours:<10.2f}\n"
            
            self._update_display(content)

    def show_completed(self):
        """显示已满60小时的学生名单"""
        completed = self.student_totals[self.student_totals >= MAX_TOTAL_HOURS]
        if completed.empty:
            self._update_display(f"--- 已满 {MAX_TOTAL_HOURS} 小时名单 ---\n\n目前没有学生的时长达标。")
        else:
            content = f"--- 已满 {MAX_TOTAL_HOURS} 小时名单 ---\n\n"
            content += f"{'学号':<12} {'姓名':<10} {'总时长':<10}\n"
            content += "-" * 40 + "\n"
            
            for (student_id, student_name), total_hours in completed.items():
                content += f"{str(student_id):<12} {str(student_name):<10} {total_hours:<10.2f}\n"
            
            self._update_display(content)


def main():
    """主程序入口"""
    def on_login_success(username, role):
        """登录成功后的回调函数"""
        app = VolunteerApp(username, role)
        app.mainloop()
    
    # 显示登录窗口
    login_window = LoginWindow(on_login_success)
    login_window.run()


if __name__ == "__main__":
    main()