import sqlite3
from datetime import datetime
from tkinter import messagebox
import customtkinter as ctk
import openpyxl

# Cấu hình giao diện sáng/tối mặc định của CustomTkinter
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")


class POSApp(ctk.CTk):

    def __init__(self):
        super().__init__()
        self.title("Hệ thống Quản lý Bán hàng POS Mini - Open Source")
        self.geometry("1050x620")

        # Giỏ hàng lưu tạm dạng dictionary: {ten_mon: {"gia": int, "so_luong": int}}
        self.cart = {}

        # Khởi tạo cơ sở dữ liệu SQLite
        self.init_db()
        
        # Nút chuyển đổi giao diện Sáng / Tối ở góc trên cùng
        top_bar = ctk.CTkFrame(self, fg_color="transparent")
        top_bar.pack(fill="x", padx=15, pady=(10, 0))

        lbl_theme = ctk.CTkLabel(top_bar, text="Chế độ giao diện:", font=("Arial", 13))
        lbl_theme.pack(side="left", padx=(0, 8))

        theme_menu = ctk.CTkOptionMenu(
            top_bar,
            values=["Light", "Dark"],
            command=lambda mode: ctk.set_appearance_mode(mode),
            width=100,
        )   
        theme_menu.pack(side="left")

        # Tạo giao diện chia 2 Tab: Bán hàng & Quản lý
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=10, pady=10)

        self.tab_pos = self.tabview.add("Màn hình Bán hàng (POS)")
        self.tab_manage = self.tabview.add("Quản lý Món & Doanh thu")

        self.setup_pos_tab()
        self.setup_manage_tab()

    # ==========================================
    # PHẦN 1: CƠ SỞ DỮ LIỆU SQLITE3 (MÃ NGUỒN MỞ)
    # ==========================================
    def init_db(self):
        self.conn = sqlite3.connect("pos_store.db")
        self.cursor = self.conn.cursor()

        # Bảng lưu danh sách sản phẩm
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                price INTEGER NOT NULL
            )
        """)

        # Bảng lưu lịch sử hóa đơn
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                items_detail TEXT NOT NULL,
                total_amount INTEGER NOT NULL
            )
        """)

        # Thêm dữ liệu mẫu nếu bảng sản phẩm đang trống
        self.cursor.execute("SELECT COUNT(*) FROM products")
        if self.cursor.fetchone()[0] == 0:
            sample_products = [
                ("Cà phê sữa đá", 25000),
                ("Cà phê đen", 20000),
                ("Trà đào cam sả", 35000),
                ("Trà sữa trân châu", 30000),
                ("Bạc xỉu", 28000),
                ("Nước ép cam", 32000),
                ("Bánh mì ốp la", 22000),
                ("Bánh ngọt Tiramisu", 35000),
                ("Nước suối", 10000),
            ]
            self.cursor.executemany(
                "INSERT INTO products (name, price) VALUES (?, ?)",
                sample_products,
            )
        self.conn.commit()

    # ==========================================
    # PHẦN 2: GIAO DIỆN & LOGIC BÁN HÀNG (POS)
    # ==========================================
    def setup_pos_tab(self):
        # Chia 2 cột: Cột trái (Menu), Cột phải (Hóa đơn)
        self.tab_pos.grid_columnconfigure(0, weight=3)
        self.tab_pos.grid_columnconfigure(1, weight=2)
        self.tab_pos.grid_rowconfigure(0, weight=1)

        # --- CỘT TRÁI: MENU SẢN PHẨM ---
        left_frame = ctk.CTkFrame(self.tab_pos)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=5)

        lbl_menu = ctk.CTkLabel(
            left_frame,
            text="DANH SÁCH THỰC ĐƠN",
            font=("Arial", 16, "bold"),
        )
        lbl_menu.pack(pady=10)

        # Ô tìm kiếm món ăn
        self.search_var = ctk.StringVar()
        self.search_var.trace_add(
            "write", lambda *args: self.load_menu_buttons()
        )
        entry_search = ctk.CTkEntry(
            left_frame,
            placeholder_text="🔍 Tìm kiếm tên món...",
            textvariable=self.search_var,
        )
        entry_search.pack(fill="x", padx=15, pady=(0, 10))

        # Khu vực chứa các nút bấm sản phẩm (có thanh cuộn)
        self.menu_scroll = ctk.CTkScrollableFrame(left_frame)
        self.menu_scroll.pack(fill="both", expand=True, padx=10, pady=5)
        self.load_menu_buttons()

        # --- CỘT PHẢI: HÓA ĐƠN & THANH TOÁN ---
        right_frame = ctk.CTkFrame(self.tab_pos)
        right_frame.grid(row=0, column=1, sticky="nsew", pady=5)

        lbl_cart = ctk.CTkLabel(
            right_frame,
            text="HÓA ĐƠN HIỆN TẠI",
            font=("Arial", 16, "bold"),
        )
        lbl_cart.pack(pady=10)

        # Khung hiển thị danh sách món đã chọn
        self.cart_scroll = ctk.CTkScrollableFrame(right_frame, height=230)
        self.cart_scroll.pack(fill="both", expand=True, padx=10, pady=5)

        # Khu vực tính tiền
        calc_frame = ctk.CTkFrame(right_frame, fg_color="transparent")
        calc_frame.pack(fill="x", padx=15, pady=10)

        self.lbl_total = ctk.CTkLabel(
            calc_frame,
            text="Tổng cộng: 0 VNĐ",
            font=("Arial", 18, "bold"),
            text_color="#D9534F",
        )
        self.lbl_total.pack(anchor="w", pady=5)

        # Ô nhập tiền khách đưa & tính tiền thừa
        self.entry_cash = ctk.CTkEntry(
            calc_frame, placeholder_text="Nhập tiền khách đưa (VNĐ)..."
        )
        self.entry_cash.pack(fill="x", pady=5)
        self.entry_cash.bind("<KeyRelease>", self.calculate_change)

        self.lbl_change = ctk.CTkLabel(
            calc_frame,
            text="Tiền thừa trả khách: 0 VNĐ",
            font=("Arial", 14, "bold"),
            text_color="#2E8B57",
        )
        self.lbl_change.pack(anchor="w", pady=5)

        # Cụm nút Thanh toán & Xóa giỏ hàng
        btn_frame = ctk.CTkFrame(right_frame, fg_color="transparent")
        btn_frame.pack(fill="x", padx=15, pady=(0, 15))

        btn_clear = ctk.CTkButton(
            btn_frame,
            text="Hủy đơn",
            fg_color="#6C757D",
            hover_color="#5A6268",
            width=100,
            command=self.clear_cart,
        )
        btn_clear.pack(side="left", padx=(0, 10))

        btn_checkout = ctk.CTkButton(
            btn_frame,
            text="THANH TOÁN & IN BILL",
            fg_color="#28A745",
            hover_color="#218838",
            font=("Arial", 14, "bold"),
            command=self.checkout,
        )
        btn_checkout.pack(side="right", fill="x", expand=True)

    def load_menu_buttons(self):
        # Xóa các nút cũ trước khi vẽ lại
        for widget in self.menu_scroll.winfo_children():
            widget.destroy()

        keyword = self.search_var.get().strip().lower()
        self.cursor.execute("SELECT name, price FROM products")
        products = self.cursor.fetchall()

        # Lọc theo từ khóa tìm kiếm
        filtered = [p for p in products if keyword in p[0].lower()]

        # Hiển thị dạng lưới 3 cột
        for index, (name, price) in enumerate(filtered):
            row = index // 3
            col = index % 3
            btn_text = f"{name}\n{price:,} đ"
            btn = ctk.CTkButton(
                self.menu_scroll,
                text=btn_text,
                height=75,
                font=("Arial", 13, "bold"),
                command=lambda n=name, p=price: self.add_to_cart(n, p),
            )
            btn.grid(row=row, column=col, padx=6, pady=6, sticky="ew")

        for c in range(3):
            self.menu_scroll.grid_columnconfigure(c, weight=1)

    def add_to_cart(self, name, price):
        if name in self.cart:
            self.cart[name]["so_luong"] += 1
        else:
            self.cart[name] = {"gia": price, "so_luong": 1}
        self.refresh_cart_ui()

    def remove_one_item(self, name):
        if name in self.cart:
            self.cart[name]["so_luong"] -= 1
            if self.cart[name]["so_luong"] <= 0:
                del self.cart[name]
        self.refresh_cart_ui()

    def refresh_cart_ui(self):
        for widget in self.cart_scroll.winfo_children():
            widget.destroy()

        total = 0
        for name, info in self.cart.items():
            subtotal = info["gia"] * info["so_luong"]
            total += subtotal

            item_row = ctk.CTkFrame(self.cart_scroll)
            item_row.pack(fill="x", pady=3, padx=2)

            lbl_info = ctk.CTkLabel(
                item_row,
                text=f"{name} (x{info['so_luong']}) - {subtotal:,} đ",
                font=("Arial", 13),
            )
            lbl_info.pack(side="left", padx=8, pady=5)

            btn_minus = ctk.CTkButton(
                item_row,
                text="-",
                width=28,
                height=24,
                fg_color="#DC3545",
                command=lambda n=name: self.remove_one_item(n),
            )
            btn_minus.pack(side="right", padx=5)

        self.current_total = total
        self.lbl_total.configure(text=f"Tổng cộng: {total:,} VNĐ")
        self.calculate_change()

    def calculate_change(self, event=None):
        try:
            cash = int(self.entry_cash.get().strip())
            change = cash - getattr(self, "current_total", 0)
            if change >= 0:
                self.lbl_change.configure(
                    text=f"Tiền thừa trả khách: {change:,} VNĐ",
                    text_color="#2E8B57",
                )
            else:
                self.lbl_change.configure(
                    text=f"Khách đưa thiếu: {abs(change):,} VNĐ",
                    text_color="#D9534F",
                )
        except ValueError:
            self.lbl_change.configure(
                text="Tiền thừa trả khách: 0 VNĐ", text_color="#2E8B57"
            )

    def clear_cart(self):
        self.cart.clear()
        self.entry_cash.delete(0, "end")
        self.refresh_cart_ui()

    def checkout(self):
        if not self.cart:
            messagebox.showwarning("Thông báo", "Giỏ hàng đang trống!")
            return

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        details = ", ".join(
            [
                f"{name} x{info['so_luong']}"
                for name, info in self.cart.items()
            ]
        )
        total = self.current_total

        # Lưu hóa đơn vào SQLite
        self.cursor.execute(
            "INSERT INTO orders (created_at, items_detail, total_amount) VALUES (?, ?, ?)",
            (now, details, total),
        )
        self.conn.commit()

        # Xuất hóa đơn ra file text làm minh chứng in bill
        with open("hoa_don_gan_nhat.txt", "w", encoding="utf-8") as f:
            f.write("=== HÓA ĐƠN BÁN HÀNG POS MINI ===\n")
            f.write(f"Thời gian: {now}\n")
            f.write("-" * 35 + "\n")
            for name, info in self.cart.items():
                f.write(
                    f"{name} x{info['so_luong']} : {info['gia'] * info['so_luong']:,} VNĐ\n"
                )
            f.write("-" * 35 + "\n")
            f.write(f"TỔNG CỘNG: {total:,} VNĐ\n")
            f.write("Cảm ơn quý khách hẹn gặp lại!\n")

        messagebox.showinfo(
            "Thành công",
            f"Thanh toán thành công {total:,} VNĐ!\nĐã lưu đơn và xuất file 'hoa_don_gan_nhat.txt'.",
        )
        self.clear_cart()
        self.load_orders_history()

    # ==========================================
    # PHẦN 3: QUẢN LÝ MÓN & XUẤT EXCEL DOANH THU
    # ==========================================
    def setup_manage_tab(self):
        # Khung thêm món mới
        add_frame = ctk.CTkFrame(self.tab_manage)
        add_frame.pack(fill="x", padx=15, pady=10)

        ctk.CTkLabel(
            add_frame, text="THÊM MÓN MỚI VÀO MENU", font=("Arial", 14, "bold")
        ).pack(anchor="w", padx=10, pady=5)

        input_row = ctk.CTkFrame(add_frame, fg_color="transparent")
        input_row.pack(fill="x", padx=10, pady=5)

        self.new_name = ctk.CTkEntry(
            input_row, placeholder_text="Tên món mới (VD: Trà chanh)"
        )
        self.new_name.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.new_price = ctk.CTkEntry(
            input_row, placeholder_text="Giá bán (VD: 15000)", width=180
        )
        self.new_price.pack(side="left", padx=(0, 10))

        btn_add_prod = ctk.CTkButton(
            input_row, text="+ Thêm món", command=self.add_new_product
        )
        btn_add_prod.pack(side="left")

        # Khung lịch sử đơn hàng & Xuất Excel
        hist_frame = ctk.CTkFrame(self.tab_manage)
        hist_frame.pack(fill="both", expand=True, padx=15, pady=10)

        top_hist = ctk.CTkFrame(hist_frame, fg_color="transparent")
        top_hist.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(
            top_hist,
            text="LỊCH SỬ ĐƠN HÀNG ĐÃ BÁN",
            font=("Arial", 14, "bold"),
        ).pack(side="left")

        btn_export = ctk.CTkButton(
            top_hist,
            text="📊 Xuất báo cáo Excel (.xlsx)",
            fg_color="#1D6F42",
            hover_color="#155734",
            command=self.export_excel,
        )
        btn_export.pack(side="right")

        self.history_textbox = ctk.CTkTextbox(hist_frame, font=("Consolas", 13))
        self.history_textbox.pack(fill="both", expand=True, padx=10, pady=10)
        self.load_orders_history()

    def add_new_product(self):
        name = self.new_name.get().strip()
        price_str = self.new_price.get().strip()
        if not name or not price_str.isdigit():
            messagebox.showerror(
                "Lỗi", "Vui lòng nhập tên món và giá tiền hợp lệ!"
            )
            return
        try:
            self.cursor.execute(
                "INSERT INTO products (name, price) VALUES (?, ?)",
                (name, int(price_str)),
            )
            self.conn.commit()
            messagebox.showinfo("Thành công", f"Đã thêm món: {name}")
            self.new_name.delete(0, "end")
            self.new_price.delete(0, "end")
            self.load_menu_buttons()
        except sqlite3.IntegrityError:
            messagebox.showerror("Lỗi", "Tên món này đã tồn tại trong menu!")

    def load_orders_history(self):
        self.history_textbox.delete("1.0", "end")
        self.cursor.execute(
            "SELECT id, created_at, items_detail, total_amount FROM orders ORDER BY id DESC"
        )
        rows = self.cursor.fetchall()
        total_revenue = sum(r[3] for r in rows)

        self.history_textbox.insert(
            "end",
            f"TỔNG DOANH THU TÍCH LŨY: {total_revenue:,} VNĐ ({len(rows)} đơn hàng)\n",
        )
        self.history_textbox.insert("end", "=" * 75 + "\n")
        for r in rows:
            self.history_textbox.insert(
                "end", f"Mã đơn #{r[0]} | {r[1]} | Tổng: {r[3]:,} đ\n"
            )
            self.history_textbox.insert("end", f"   Chi tiết: {r[2]}\n")
            self.history_textbox.insert("end", "-" * 75 + "\n")

    def export_excel(self):
        self.cursor.execute(
            "SELECT id, created_at, items_detail, total_amount FROM orders"
        )
        rows = self.cursor.fetchall()
        if not rows:
            messagebox.showwarning("Thông báo", "Chưa có đơn hàng nào để xuất!")
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Doanh Thu POS"
        ws.append(["Mã Đơn", "Thời Gian", "Chi Tiết Món", "Tổng Tiền (VNĐ)"])

        for r in rows:
            ws.append(list(r))

        filename = f"Bao_Cao_Doanh_Thu_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        wb.save(filename)
        messagebox.showinfo("Xuất Excel thành công", f"Đã lưu file: {filename}")


if __name__ == "__main__":
    app = POSApp()
    app.mainloop()