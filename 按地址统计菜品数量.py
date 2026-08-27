import pandas as pd
import sys
import tkinter as tk
from tkinter import filedialog, Listbox, Scrollbar, Button, Label, Frame, messagebox, Text


class CateringPrinterGUI:
    def __init__(self, root):
        # 初始化主窗口
        self.root = root
        self.root.title("订餐地址数据打印工具")
        self.root.geometry("800x600")  # 设置窗口大小
        self.root.resizable(True, True)

        # 初始化数据存储变量
        self.result_df = None  # 处理后的订餐数据
        self.people_count = None  # 每个地址的订餐人次统计
        self.available_addresses = []  # 所有可用地址
        self.selected_addresses = []  # 用户选中的地址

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

        # 3. 地址选择区域（初始隐藏，选择文件后显示）
        self.address_frame = Frame(self.root, padx=20, pady=10)
        # 地址列表标题
        self.address_title = Label(
            self.address_frame,
            text="第二步：选择要打印的地址（可多选）",
            font=("微软雅黑", 12, "bold"),
            fg="#2c3e50"
        )
        self.address_title.pack(anchor=tk.W)
        # 地址列表框（带滚动条）
        listbox_frame = Frame(self.address_frame)
        self.address_listbox = Listbox(
            listbox_frame,
            font=("微软雅黑", 10),
            width=80,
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

        # 按钮区域
        btn_frame = Frame(self.address_frame)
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
        btn_frame.pack(pady=5)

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
            self.address_frame.pack(fill=tk.BOTH, expand=True)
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
            messagebox.showwarning("警告", "请先选择要打印的地址")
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
        self.address_frame.pack_forget()
        # 重置文件状态
        self.file_status.config(text="未选择文件", fg="#e74c3c")
        # 清空列表框
        self.address_listbox.delete(0, tk.END)


def main():
    # 创建主窗口
    root = tk.Tk()
    # 初始化GUI应用
    app = CateringPrinterGUI(root)
    # 运行主循环
    root.mainloop()


if __name__ == "__main__":
    main()
