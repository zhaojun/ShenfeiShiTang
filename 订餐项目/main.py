import pandas as pd
import sys
import tkinter as tk
from tkinter import filedialog, Listbox, Scrollbar, Button, Label, Frame, messagebox, Text, Checkbutton, IntVar
import json
import os


class CateringPrinterGUI:
    def __init__(self, root):
        # 初始化主窗口
        self.root = root
        self.root.title("订餐地址数据打印工具")
        self.root.geometry("1000x600")  # 扩大窗口以容纳分组功能
        self.root.resizable(True, True)

        # 初始化数据存储变量
        self.result_df = None  # 处理后的订餐数据
        self.people_count = None  # 每个地址的订餐人次统计
        self.available_addresses = []  # 所有可用地址
        self.selected_addresses = []  # 用户选中的地址
        self.address_groups = self.load_address_groups()  # 加载地址分组

        # 创建主界面组件
        self.create_main_widgets()

    def create_main_widgets(self):
        """创建主界面组件"""
        # 1. 标题区域
        title_frame = Frame(self.root, padx=20, pady=15)
        title_frame.pack(fill=tk.X)
        title_label = Label(
            title_frame,
            text="订餐地址数据打印工具",
            font=("微软雅黑", 16, "bold"),
            fg="#2c3e50"
        )
        title_label.pack()

        # 2. 文件选择区域
        file_frame = Frame(self.root, padx=20, pady=10)
        file_frame.pack(fill=tk.X)
        self.file_btn = Button(
            file_frame,
            text="第一步：选择订餐Excel文件",
            command=self.select_excel_file,
            font=("微软雅黑", 12),
            bg="#3498db",
            fg="white",
            padx=10,
            pady=5
        )
        self.file_btn.pack()
        self.file_status = Label(
            file_frame,
            text="未选择文件",
            font=("微软雅黑", 10),
            fg="#e74c3c"
        )
        self.file_status.pack(pady=5)

        # 3. 地址选择和分组区域（初始隐藏，选择文件后显示）
        self.select_frame = Frame(self.root, padx=20, pady=10)

        # 左侧：地址分组选择
        group_frame = Frame(self.select_frame)
        group_label = Label(
            group_frame,
            text="地址分组（可直接选择）",
            font=("微软雅黑", 12, "bold"),
            fg="#2c3e50"
        )
        group_label.pack(anchor=tk.W)

        # 分组列表
        self.group_vars = {}
        group_check_frame = Frame(group_frame)
        for group_name in self.address_groups:
            var = IntVar()
            self.group_vars[group_name] = var
            chk = Checkbutton(
                group_check_frame,
                text=group_name,
                variable=var,
                font=("微软雅黑", 10),
                command=self.on_group_check
            )
            chk.pack(anchor=tk.W, pady=2)

        # 管理分组按钮
        group_btn_frame = Frame(group_frame)
        self.edit_groups_btn = Button(
            group_btn_frame,
            text="编辑分组",
            command=self.edit_address_groups,
            font=("微软雅黑", 10),
            bg="#9b59b6",
            fg="white",
            padx=5,
            pady=2
        )
        self.edit_groups_btn.pack(pady=5)
        group_btn_frame.pack()

        group_check_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        group_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        # 右侧：单个地址选择
        address_frame = Frame(self.select_frame)
        address_label = Label(
            address_frame,
            text="单个地址（可多选）",
            font=("微软雅黑", 12, "bold"),
            fg="#2c3e50"
        )
        address_label.pack(anchor=tk.W)

        # 地址列表框（带滚动条）
        listbox_frame = Frame(address_frame)
        self.address_listbox = Listbox(
            listbox_frame,
            font=("微软雅黑", 10),
            width=40,
            height=15,
            selectmode=tk.MULTIPLE  # 支持多选
        )
        # 滚动条
        scrollbar = Scrollbar(listbox_frame, orient=tk.VERTICAL, command=self.address_listbox.yview)
        self.address_listbox.config(yscrollcommand=scrollbar.set)
        # 布局地址列表和滚动条
        self.address_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        listbox_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        address_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0))

        # 4. 按钮区域
        btn_frame = Frame(self.root, padx=20, pady=10)
        self.print_btn = Button(
            btn_frame,
            text="查看选中地址数据",
            command=self.show_selected_data,
            font=("微软雅黑", 12),
            bg="#2ecc71",
            fg="white",
            padx=10,
            pady=5
        )
        self.print_all_btn = Button(
            btn_frame,
            text="查看全部地址数据",
            command=self.show_all_data,
            font=("微软雅黑", 12),
            bg="#f39c12",
            fg="white",
            padx=10,
            pady=5
        )
        self.reset_btn = Button(
            btn_frame,
            text="重新选择文件",
            command=self.reset_selection,
            font=("微软雅黑", 12),
            bg="#e74c3c",
            fg="white",
            padx=10,
            pady=5
        )
        # 布局按钮
        self.print_btn.grid(row=0, column=0, padx=10, pady=5)
        self.print_all_btn.grid(row=0, column=1, padx=10, pady=5)
        self.reset_btn.grid(row=0, column=2, padx=10, pady=5)
        btn_frame.pack(fill=tk.X)

    def load_address_groups(self):
        """加载预设的地址分组"""
        try:
            # 检查是否存在分组配置文件
            if os.path.exists("address_groups.json"):
                with open("address_groups.json", "r", encoding="utf-8") as f:
                    return json.load(f)
            else:
                # 默认分组
                return {
                    "示例组1": ["55", "712", "713a", "506"],
                    "示例组2": ["402", "411", "503"]
                }
        except Exception as e:
            messagebox.showerror("错误", f"加载地址分组失败：{str(e)}")
            return {}

    def save_address_groups(self):
        """保存地址分组配置"""
        try:
            with open("address_groups.json", "w", encoding="utf-8") as f:
                json.dump(self.address_groups, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            messagebox.showerror("错误", f"保存地址分组失败：{str(e)}")
            return False

    def edit_address_groups(self):
        """编辑地址分组的窗口"""
        edit_window = tk.Toplevel(self.root)
        edit_window.title("编辑地址分组")
        edit_window.geometry("600x500")
        edit_window.resizable(True, True)

        # 左侧：分组列表
        left_frame = Frame(edit_window, padx=10, pady=10)
        Label(left_frame, text="分组列表", font=("微软雅黑", 12, "bold")).pack(anchor=tk.W)

        self.group_listbox = Listbox(left_frame, font=("微软雅黑", 10), width=20, height=15)
        group_scroll = Scrollbar(left_frame, orient=tk.VERTICAL, command=self.group_listbox.yview)
        self.group_listbox.config(yscrollcommand=group_scroll.set)
        self.group_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        group_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # 分组操作按钮
        group_ops_frame = Frame(left_frame)
        Button(
            group_ops_frame, text="新增分组", command=lambda: self.add_group(edit_window)
        ).pack(fill=tk.X, pady=2)
        Button(
            group_ops_frame, text="删除分组", command=lambda: self.delete_group(edit_window)
        ).pack(fill=tk.X, pady=2)
        group_ops_frame.pack(fill=tk.X, pady=5)

        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 右侧：分组内地址编辑
        right_frame = Frame(edit_window, padx=10, pady=10)
        Label(right_frame, text="分组内地址（每行一个）", font=("微软雅黑", 12, "bold")).pack(anchor=tk.W)

        self.group_address_text = Text(right_frame, font=("微软雅黑", 10), width=30, height=15)
        addr_scroll = Scrollbar(right_frame, orient=tk.VERTICAL, command=self.group_address_text.yview)
        self.group_address_text.config(yscrollcommand=addr_scroll.set)
        self.group_address_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        addr_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # 保存按钮
        Button(
            right_frame,
            text="保存修改",
            command=lambda: self.save_group_changes(edit_window),
            bg="#2ecc71",
            fg="white"
        ).pack(fill=tk.X, pady=5)

        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # 加载分组列表
        self.refresh_group_listbox()

        # 绑定分组选择事件
        self.group_listbox.bind('<<ListboxSelect>>', lambda e: self.load_group_addresses())

    def refresh_group_listbox(self):
        """刷新分组列表"""
        self.group_listbox.delete(0, tk.END)
        for group_name in self.address_groups:
            self.group_listbox.insert(tk.END, group_name)

    def load_group_addresses(self):
        """加载选中分组的地址"""
        selected = self.group_listbox.curselection()
        if not selected:
            return

        group_name = self.group_listbox.get(selected[0])
        addresses = self.address_groups.get(group_name, [])

        self.group_address_text.delete(1.0, tk.END)
        self.group_address_text.insert(tk.END, "\n".join(addresses))

    def add_group(self, parent_window):
        """新增分组"""
        group_name = self.ask_group_name("新增分组", "请输入新分组名称：")
        if group_name and group_name not in self.address_groups:
            self.address_groups[group_name] = []
            self.refresh_group_listbox()
            # 自动选中新分组
            idx = list(self.address_groups.keys()).index(group_name)
            self.group_listbox.selection_set(idx)
            self.group_listbox.see(idx)
            self.load_group_addresses()

    def delete_group(self, parent_window):
        """删除选中的分组"""
        selected = self.group_listbox.curselection()
        if not selected:
            messagebox.showwarning("提示", "请先选择要删除的分组")
            return

        group_name = self.group_listbox.get(selected[0])
        if messagebox.askyesno("确认", f"确定要删除分组「{group_name}」吗？"):
            del self.address_groups[group_name]
            self.refresh_group_listbox()
            self.group_address_text.delete(1.0, tk.END)

    def save_group_changes(self, parent_window):
        """保存分组修改"""
        selected = self.group_listbox.curselection()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个分组")
            return

        group_name = self.group_listbox.get(selected[0])
        # 获取文本框中的地址，去除空行
        addresses = [
            line.strip() for line in self.group_address_text.get(1.0, tk.END).split("\n")
            if line.strip()
        ]

        self.address_groups[group_name] = addresses
        if self.save_address_groups():
            messagebox.showinfo("成功", f"分组「{group_name}」已保存")
            # 更新主窗口的分组选择框
            self.update_group_checkboxes()

    def ask_group_name(self, title, message):
        """询问分组名称的对话框"""
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("300x150")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        Label(dialog, text=message, font=("微软雅黑", 10)).pack(padx=20, pady=10)

        entry = tk.Entry(dialog, font=("微软雅黑", 10), width=30)
        entry.pack(padx=20, pady=5)
        entry.focus_set()

        result = [None]

        def on_ok():
            result[0] = entry.get().strip()
            dialog.destroy()

        def on_cancel():
            dialog.destroy()

        btn_frame = Frame(dialog)
        Button(btn_frame, text="确定", command=on_ok).pack(side=tk.LEFT, padx=10, pady=10)
        Button(btn_frame, text="取消", command=on_cancel).pack(side=tk.RIGHT, padx=10, pady=10)
        btn_frame.pack()

        self.root.wait_window(dialog)
        return result[0]

    def update_group_checkboxes(self):
        """更新分组选择框"""
        # 先清除现有分组选择框
        for widget in self.select_frame.winfo_children()[0].winfo_children()[1].winfo_children():
            widget.destroy()

        # 重新创建分组选择框
        self.group_vars = {}
        for group_name in self.address_groups:
            var = IntVar()
            self.group_vars[group_name] = var
            chk = Checkbutton(
                self.select_frame.winfo_children()[0].winfo_children()[1],
                text=group_name,
                variable=var,
                font=("微软雅黑", 10),
                command=self.on_group_check
            )
            chk.pack(anchor=tk.W, pady=2)

    def on_group_check(self):
        """处理分组选择变化"""
        # 获取所有选中的分组
        selected_groups = [name for name, var in self.group_vars.items() if var.get() == 1]

        # 收集这些分组中的所有地址
        group_addresses = []
        for group_name in selected_groups:
            group_addresses.extend(self.address_groups.get(group_name, []))

        # 在地址列表框中选中这些地址
        self.address_listbox.selection_clear(0, tk.END)
        for i, addr in enumerate(self.available_addresses):
            if addr in group_addresses:
                self.address_listbox.selection_set(i)

    def select_excel_file(self):
        """通过图形化对话框选择Excel文件，无需手动输入路径"""
        # 弹出文件选择窗口，仅显示Excel格式文件
        file_path = filedialog.askopenfilename(
            title="选择订餐Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls")],  # 只过滤Excel格式
            initialdir="."  # 初始目录为程序运行目录
        )

        if not file_path:  # 用户取消选择
            messagebox.showinfo("提示", "未选择文件，请重新选择")
            return

        # 更新文件状态
        self.file_status.config(text=f"已选择文件：{file_path.split('/')[-1]}", fg="#27ae60")
        messagebox.showinfo("提示", f"成功选择文件：\n{file_path.split('/')[-1]}")

        # 加载并处理数据
        try:
            self.load_and_process_data(file_path)
            # 显示地址选择区域
            self.select_frame.pack(fill=tk.BOTH, expand=True)
            # 填充地址列表
            self.fill_address_listbox()
        except Exception as e:
            messagebox.showerror("错误", f"处理文件失败：{str(e)}")
            self.reset_selection()

    def load_and_process_data(self, file_path):
        """加载Excel文件并处理数据（按地址分组求和）"""
        # 读取Excel文件（默认读取第一个工作表）
        excel_file = pd.ExcelFile(file_path)
        df = excel_file.parse(excel_file.sheet_names[0])

        # 提取“取餐地址”和所有菜品/饮料列（从“14盒饭-清真”到“金桔柠檬”）
        filter_df = df.loc[:, "取餐地址":"金桔柠檬"]

        # 将地址转换为字符串类型，避免混合类型
        filter_df["取餐地址"] = filter_df["取餐地址"].astype(str)

        # 按地址分组，对菜品数量求和
        self.result_df = filter_df.groupby("取餐地址").sum()

        # 统计每个地址的订餐人次（不同的人）
        # 假设"唯一ID"列是识别不同人的标识
        if "唯一ID" in df.columns:
            # 按地址分组，统计不同"唯一ID"的数量
            self.people_count = df.groupby("取餐地址")["唯一ID"].nunique().to_dict()
        else:
            # 如果没有"唯一ID"列，尝试用"姓名"列
            if "姓名" in df.columns:
                self.people_count = df.groupby("取餐地址")["姓名"].nunique().to_dict()
            else:
                # 如果都没有，使用总行数作为人次（可能不准确）
                self.people_count = df.groupby("取餐地址").size().to_dict()
                messagebox.showwarning("警告", "未找到唯一标识列，人次统计可能不准确")

        # 获取所有可用地址并排序
        self.available_addresses = self.sorted_addresses(self.result_df.index.tolist())

    def sorted_addresses(self, addresses):
        """智能排序地址列表，数字在前按数字排序，字母在后按字母排序"""
        # 分离纯数字地址和其他地址
        numeric_addresses = []
        other_addresses = []

        for addr in addresses:
            # 尝试将地址转换为数字
            try:
                num = int(addr)
                numeric_addresses.append((num, addr))  # 存储（数字值，原始字符串）
            except ValueError:
                other_addresses.append(addr)

        # 先按数字排序，再按字母排序
        numeric_addresses.sort(key=lambda x: x[0])  # 按数字值排序
        other_addresses.sort()  # 按字母顺序排序

        # 合并结果，只保留原始字符串
        return [addr for (num, addr) in numeric_addresses] + other_addresses

    def fill_address_listbox(self):
        """将可用地址填充到列表框中"""
        # 清空列表框
        self.address_listbox.delete(0, tk.END)
        # 逐个添加地址
        for addr in self.available_addresses:
            self.address_listbox.insert(tk.END, addr)

    def get_selected_addresses(self):
        """获取用户在列表框中选中的地址"""
        # 获取选中的索引
        selected_indices = self.address_listbox.curselection()
        # 根据索引获取地址
        return [self.available_addresses[idx] for idx in selected_indices]

    def show_selected_data(self):
        """显示用户选中地址的数据（仅显示数量>0的菜品）"""
        self.selected_addresses = self.get_selected_addresses()
        if not self.selected_addresses:
            messagebox.showwarning("警告", "请先选择要打印的地址或分组")
            return

        # 生成打印内容
        print_content = self.generate_print_content(self.selected_addresses)

        # 弹出新窗口显示打印结果
        self.show_print_window("选中地址订餐数据", print_content)

    def show_all_data(self):
        """显示所有地址的数据"""
        if not self.available_addresses:
            messagebox.showwarning("警告", "暂无可用地址数据")
            return

        # 生成所有地址的打印内容
        print_content = self.generate_print_content(self.available_addresses)

        # 弹出新窗口显示打印结果
        self.show_print_window("全部地址订餐数据", print_content)

    def generate_print_content(self, addresses):
        """生成指定地址的打印内容（包含人次统计和合并统计）"""
        content = []
        # 添加标题和日期
        from datetime import datetime
        current_date = datetime.now().strftime("%Y年%m月%d日 %H:%M")
        content.append("=" * 60)
        content.append(f"          订餐统计报表 - {current_date}")
        content.append("=" * 60)
        content.append("")

        # 用于合并统计的字典
        combined_stats = {}
        total_people = 0

        for addr in addresses:
            # 获取该地址的所有菜品数据
            addr_data = self.result_df.loc[addr]
            # 过滤出数量>0的菜品（并转换为整数，避免小数）
            non_zero_items = [(item, int(count)) for item, count in addr_data.items() if count > 0]

            # 拼接地址和菜品信息
            content.append(f"【地址：{addr}】")
            # 添加订餐人次信息
            people_num = self.people_count.get(addr, 0)
            content.append(f"  - 订餐人次：{people_num}人")
            total_people += people_num  # 累计总人次

            # 菜品信息
            if non_zero_items:
                for item, count in non_zero_items:
                    content.append(f"  - {item}：{count}份")
                    # 累计到合并统计
                    if item in combined_stats:
                        combined_stats[item] += count
                    else:
                        combined_stats[item] = count
            else:
                content.append("  - 该地址无订餐记录")
            content.append("-" * 60)  # 分隔线

        # 如果选择了多个地址，添加合并统计
        if len(addresses) > 1:
            content.append("")
            content.append("=" * 60)
            content.append(f"【合并统计：{' '.join(addresses)}】")
            content.append(f"  - 总订餐人次：{total_people}人")

            # 排序并显示合并后的菜品统计
            for item, count in sorted(combined_stats.items()):
                content.append(f"  - {item}：{count}份")

            content.append("=" * 60)

        # 添加页脚
        content.append("")
        content.append(f"报表生成时间：{current_date}")

        # 合并为字符串
        return "\n".join(content)

    def show_print_window(self, title, content):
        """弹出窗口显示打印结果，支持复制内容"""
        # 创建新窗口
        print_window = tk.Toplevel(self.root)
        print_window.title(title)
        print_window.geometry("800x600")
        print_window.resizable(True, True)

        # 文本框（用于显示和复制内容）
        text_frame = Frame(print_window, padx=10, pady=10)
        text_box = Text(
            text_frame,
            font=("微软雅黑", 10),
            wrap=tk.WORD
        )
        # 添加滚动条
        scrollbar = Scrollbar(text_frame, orient=tk.VERTICAL, command=text_box.yview)
        text_box.config(yscrollcommand=scrollbar.set)
        # 填充内容
        text_box.insert(tk.END, content)
        text_box.config(state=tk.DISABLED)  # 设置为只读（防止修改）
        # 布局文本框和滚动条
        text_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        text_frame.pack(fill=tk.BOTH, expand=True)

        # 复制按钮
        def copy_content():
            text_box.config(state=tk.NORMAL)
            text_box.select_range(0, tk.END)
            text_box.event_generate("<<Copy>>")
            text_box.config(state=tk.DISABLED)
            messagebox.showinfo("提示", "内容已复制到剪贴板")

        copy_btn = Button(
            print_window,
            text="复制全部内容",
            command=copy_content,
            font=("微软雅黑", 12),
            bg="#3498db",
            fg="white",
            padx=10,
            pady=5
        )
        copy_btn.pack(pady=10)

    def reset_selection(self):
        """重置选择（重新选择文件）"""
        # 清空数据
        self.result_df = None
        self.people_count = None
        self.available_addresses = []
        self.selected_addresses = []
        # 隐藏地址选择区域
        self.select_frame.pack_forget()
        # 重置文件状态
        self.file_status.config(text="未选择文件", fg="#e74c3c")
        # 清空列表框
        self.address_listbox.delete(0, tk.END)
        # 重置分组选择
        for var in self.group_vars.values():
            var.set(0)


def main():
    # 创建主窗口
    root = tk.Tk()
    # 初始化GUI应用
    app = CateringPrinterGUI(root)
    # 运行主循环
    root.mainloop()


if __name__ == "__main__":
    main()
