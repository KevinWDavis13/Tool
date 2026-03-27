import os, tkinter as tk
from tkinter import filedialog, messagebox, ttk, simpledialog
from PIL import Image, ImageTk, ImageDraw, ImageFont, ImageOps
import win32com.client, pythoncom, re

class TSSRPowerTool_V40_13_Final_Standard:
    def __init__(self, root):
        self.root = root
        self.root.title("TSSR TOOL v40.13 - CHUẨN THÔNG SỐ CŨ (BIG TEXT 150)")
        self.root.geometry("1600x950")
        
        self.image_list, self.current_idx, self.excel_path = [], 0, ""
        self.zoom_level, self.current_rotation = 750, 0
        self.all_buttons, self.btn_to_label = {}, {} 
        self.ratio, self.history = 1.0, []
        self.active_crop_box, self.active_text_overlay = None, ""
        # Cỡ chữ 150 theo yêu cầu mới nhất của bạn
        self.text_size, self.text_pos_orig = 150, [150, 500] 
        self.is_cropping_mode = self.is_dragging_text = False

        self.setup_ui()
        self.init_full_menu()
        
        self.root.bind("<Right>", lambda e: self.next_img())
        self.root.bind("<Left>", lambda e: self.prev_img())
        self.root.bind("<space>", lambda e: self.next_img())

    def setup_ui(self):
        self.left_pane = tk.Frame(self.root, bg="#1e1e1e")
        self.left_pane.pack(side="left", fill="both", expand=True)
        self.canvas = tk.Canvas(self.left_pane, bg="#1e1e1e", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, padx=5, pady=5)
        self.canvas.bind("<ButtonPress-1>", self.on_press); self.canvas.bind("<B1-Motion>", self.on_motion); self.canvas.bind("<ButtonRelease-1>", self.on_release)
        
        self.tool_bar = tk.Frame(self.left_pane, bg="#333", pady=5); self.tool_bar.pack(fill="x", side="bottom")
        btns = [("<< (←)", self.prev_img, None), ("⟲", lambda: self.rotate_act(90), None), 
                ("⟳", lambda: self.rotate_act(270), None), ("✂ CẮT MẠNH", self.mode_crop, "#FFEB3B"), 
                ("⌨ CHỮ ĐỎ", self.input_text, "#f44336"), ("↩ UNDO", self.undo, "#2196F3"), ("(→) TIẾP >>", self.next_img, None)]
        for txt, cmd, c in btns:
            tk.Button(self.tool_bar, text=txt, command=cmd, bg=c if c else "#555", fg="white" if not c or c=="#f44336" or c=="#2196F3" else "black", padx=15).pack(side="left", padx=5)

    def init_full_menu(self):
        self.right_pane = tk.Frame(self.root, width=650); self.right_pane.pack(side="right", fill="y")
        self.sc = tk.Canvas(self.right_pane, width=630); self.sb = ttk.Scrollbar(self.right_pane, command=self.sc.yview)
        self.mf = tk.Frame(self.sc); self.sc.create_window((0,0), window=self.mf, anchor="nw")
        self.sc.configure(yscrollcommand=self.sb.set); self.sc.pack(side="left", fill="both", expand=True); self.sb.pack(side="right", fill="y")

        h = tk.LabelFrame(self.mf, text="HỆ THỐNG", fg="red", font=("Arial", 10, "bold")); h.pack(fill="x", padx=5, pady=2)
        tk.Button(h, text="1. CHỌN & MỞ EXCEL", bg="#1976D2", fg="white", command=self.get_excel).pack(side="left", expand=True, fill="x", padx=2)
        tk.Button(h, text="2. CHỌN THƯ MỤC ẢNH", bg="#FB8C00", fg="white", command=self.get_folder).pack(side="left", expand=True, fill="x", padx=2)
        tk.Button(h, text="🚀 CHÈN AUTO", bg="#00C853", fg="white", font=("Arial", 10, "bold"), command=self.auto_insert).pack(side="left", expand=True, fill="x", padx=2)

        # Danh sách các Section giữ nguyên như các bản trước
        self.add_sec("1. PANORAMIC 360 (A16)", 16, ["0⁰", "30⁰", "60⁰", "90⁰", "120⁰", "150⁰", "180⁰", "210⁰", "240⁰", "270⁰", "300⁰", "330⁰"], "#E3F2FD")
        self.add_sec("2. OBSTACLE / VẬT CHẮN (A57)", 57, ["Vat chan 1", "Vat chan 2", "Vat chan 3"], "#FFFFFF")
        rf_labels = [f"Huong Cell {i}" for i in range(1,7)] + [f"M-tilt Cell {i}" for i in range(1,7)] + [f"E-tilt Cell {i}" for i in range(1,7)] + [f"Nhan Cell {i}" for i in range(1,7)] + [f"Port Cell {i}" for i in range(1,7)]
        self.add_sec("3.1 RF ANTENNA 3G (A68)", 68, rf_labels, "#C8E6C9")
        self.add_sec("3.2 RF ANTENNA 4G (A169)", 169, rf_labels, "#FFF9C4")
        self.add_sec("3.3 RF AAU 5G (A270)", 270, ["Huong Cell 1", "Huong Cell 2", "Huong Cell 3", "M-tilt Cell 1", "M-tilt Cell 2", "M-tilt Cell 3"], "#FCE4EC")
        self.add_sec("4. NEW ANTENNA LOC (A291)", 291, ["VT antenna moi", "Tiep dia dinh cot"], "#FFFFFF")
        self.add_sec("5. SITE LOCATION (A302)", 302, ["Duong vao tram", "GPS chan cot", "GPS Pole 01", "GPS Pole 02", "GPS Pole 03"], "#E0F7FA")
        g_labels = ["TQ toa nha", "TQ cot", "Lo feeder", "Indoor-1", "Indoor-2", "TQ SM4G", "TQ SM 3G NSN", "ODF Remote", "ODF Main", "Bang dat phong", "Tiep dia RRU4G", "Tiep dia 3G", "Tiep dia xuong cot", "TQ RRU4G tren cot", "TQ RRH 3G tren cot", "Cau cap ngang", "Do cao thang", "Bang dong Outdoor", "OVP3G", "OVP4G"]
        self.add_sec("6. VIEW OF SITE (A323)", 323, g_labels, "#F3E5F5")
        self.add_sec("7. TRANSMISSION (A394)", 394, ["TQ TD 3G4G", "Truyen dan 3G", "Truyen dan 4G"], "#E1F5FE")
        p_labels = ["Mat truoc PW", "Man hinh PW", "Nhan Accu", "CB trong", "Canh bao PW", "TQ to accu"]
        self.add_sec("8.1 POWER 3G (A405)", 405, p_labels, "#FFEBEE")
        self.add_sec("8.2 POWER 4G (A426)", 426, p_labels, "#FFEBEE")
        self.add_sec("8.3 POWER 5G (A447)", 447, p_labels, "#FFEBEE")
        self.add_sec("9. NEW EQUIPMENT (A468)", 468, ["VT NodeB moi", "VT PW ACCU moi", "VT ACCU moi"], "#FFFFFF")
        self.add_sec("10. LAYOUT VẼ TAY (A479)", 479, ["Ban ve tay 1", "Ban ve tay 2", "Ban ve tay 3"], "#FFFFFF")
        t_labels = ["Dung xe 1.5T", "TQ xe den tram", "Duong vao tram", "Thang bo 01", "Thang bo 02", "Loi len tum"]
        self.add_sec("11. TRANSPORTATION (A490)", 490, t_labels, "#FFF3E0")
        self.add_sec("12. AC CABLE & EVN (A511)", 511, ["Khoang cach EVN", "Kich co cap AC", "Main EVN CB"], "#F1F8E9")

        self.mf.update_idletasks(); self.sc.config(scrollregion=self.sc.bbox("all"))

    def add_sec(self, title, start_r, labels, bg="#fff"):
        sec = tk.LabelFrame(self.mf, text=title, bg=bg, font=("Arial", 9, "bold")); sec.pack(fill="x", padx=5, pady=2)
        for i, text in enumerate(labels):
            r, c = start_r + (i // 3) * 10, [1, 9, 17][i % 3]
            key = f"{r}_{c}"
            btn = tk.Button(sec, text=text, width=20, font=("Arial", 7), command=lambda row=r, col=c, k=key: self.do_insert(row, col, k))
            btn.grid(row=i//3, column=i%3, padx=2, pady=1)
            self.all_buttons[key], self.btn_to_label[key] = btn, text.lower()

    def insert_to_excel(self, ws, path, r, c):
        try:
            # Xóa ảnh cũ trong phạm vi ô mục tiêu
            for s in ws.Shapes: 
                if s.TopLeftCell.Row >= r and s.TopLeftCell.Row <= r+8 and s.TopLeftCell.Column == c: s.Delete()
            
            target_range = ws.Range(ws.Cells(r, c), ws.Cells(r+8, c+7))
            
            # GIỮ THÔNG SỐ CŨ: Padding = 2 (tạo khoảng cách nhỏ để ảnh không dính viền)
            pad = 2 
            tw_pt = target_range.Width - (pad * 2)
            th_pt = target_range.Height - (pad * 2)
            
            # Xử lý ảnh gốc
            img = Image.open(path)
            img = ImageOps.exif_transpose(img)
            if self.current_rotation != 0: img = img.rotate(-self.current_rotation, expand=True)
            
            w_orig, h_orig = img.size
            
            # Tính toán tỉ lệ co để FIT vào ô (Không Crop)
            ratio = min(tw_pt / w_orig, th_pt / h_orig)
            final_w = w_orig * ratio
            final_h = h_orig * ratio
            
            # Căn giữa ảnh trong ô
            left = target_range.Left + (target_range.Width - final_w) / 2
            top = target_range.Top + (target_range.Height - final_h) / 2
            
            # Lưu tạm bản High-Res (PNG) để chèn
            tmp = os.path.abspath("_tssr_highres_final.png")
            img.save(tmp, "PNG")
            
            # Chèn ảnh vào đúng vị trí đã tính toán
            pic = ws.Shapes.AddPicture(tmp, 0, 1, left, top, final_w, final_h)
            pic.Placement = 1 
            pic.LockAspectRatio = -1 # Giữ nguyên tỉ lệ ảnh gốc
            
            return True
        except Exception as e:
            print(f"Excel Error: {e}")
            return False

    def auto_insert(self):
        xl, wb = self.connect_excel()
        if not wb: return
        count, ws = 0, wb.Sheets("2.Panoramic")
        for img_path in self.image_list:
            fn = os.path.splitext(os.path.basename(img_path))[0].lower().strip()
            for key, label in self.btn_to_label.items():
                r, c = map(int, key.split("_"))
                if label in fn or fn in label:
                    if self.insert_to_excel(ws, img_path, r, c):
                        self.all_buttons[key].configure(bg="#4CAF50", fg="white")
                        count += 1; break
        messagebox.showinfo("Xong", f"Đã chèn {count} ảnh chuẩn thông số cũ!")

    def do_insert(self, r, c, k):
        xl, wb = self.connect_excel()
        if not wb: return
        try:
            ws, img_path = wb.Sheets("2.Panoramic"), self.image_list[self.current_idx]
            # Nếu có vẽ chữ, crop hoặc xoay thủ công
            if self.active_crop_box or self.active_text_overlay or self.current_rotation != 0:
                img = Image.open(img_path)
                img = ImageOps.exif_transpose(img)
                if self.current_rotation != 0: img = img.rotate(-self.current_rotation, expand=True)
                if self.active_text_overlay:
                    draw = ImageDraw.Draw(img); f = ImageFont.truetype("arialbd.ttf", self.text_size)
                    draw.text(tuple(self.text_pos_orig), self.active_text_overlay, fill=(255,0,0), font=f)
                if self.active_crop_box: img = img.crop(self.active_crop_box)
                tmp_manual = os.path.abspath("_manual_temp.png"); img.save(tmp_manual)
                self.insert_to_excel(ws, tmp_manual, r, c)
            else:
                self.insert_to_excel(ws, img_path, r, c)
            
            self.all_buttons[k].configure(bg="#4CAF50", fg="white")
            self.active_crop_box = None; self.active_text_overlay = ""; self.next_img()
        except Exception as e: messagebox.showerror("Lỗi", str(e))

    def connect_excel(self):
        pythoncom.CoInitialize()
        try:
            xl = win32com.client.GetActiveObject("Excel.Application"); xl.Visible = True
            if not self.excel_path: return None, None
            wb = next((w for w in xl.Workbooks if w.Name == os.path.basename(self.excel_path)), None)
            if not wb: wb = xl.Workbooks.Open(os.path.abspath(self.excel_path))
            return xl, wb
        except: 
            xl = win32com.client.Dispatch("Excel.Application"); xl.Visible = True
            if self.excel_path: return xl, xl.Workbooks.Open(os.path.abspath(self.excel_path))
            return None, None

    def get_excel(self): 
        self.excel_path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls *.xlsm")])
        if self.excel_path: self.connect_excel()
    def get_folder(self):
        f = filedialog.askdirectory()
        if f: self.image_list = [os.path.join(f, x) for x in os.listdir(f) if x.lower().endswith(('.jpg','.jpeg','.png'))]; self.current_idx = 0; self.show_img()
    def rotate_act(self, a): self.current_rotation = (self.current_rotation + a) % 360; self.show_img()
    def mode_crop(self): self.is_cropping_mode = True; self.canvas.config(cursor="cross")
    def undo(self):
        if self.history: self.active_crop_box, self.active_text_overlay, self.text_pos_orig, self.text_size = self.history.pop(); self.show_img()
    def on_press(self, e):
        cx, cy = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        if self.active_text_overlay:
            tx, ty = self.text_pos_orig[0]*self.ratio, self.text_pos_orig[1]*self.ratio
            # Vùng chạm chữ rộng hơn cho chữ to 150
            if tx-50 < cx < tx+800 and ty-100 < cy < ty+100: self.history.append((self.active_crop_box, self.active_text_overlay, list(self.text_pos_orig), self.text_size)); self.is_dragging_text = True; return
        if self.is_cropping_mode: self.history.append((self.active_crop_box, self.active_text_overlay, list(self.text_pos_orig), self.text_size)); self.crop_start_x, self.crop_start_y = cx, cy
    def on_motion(self, e):
        cx, cy = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        if self.is_dragging_text: self.text_pos_orig = [cx/self.ratio, cy/self.ratio]; self.show_img()
        elif self.is_cropping_mode: self.canvas.delete("crop_ui"); self.canvas.create_rectangle(self.crop_start_x, self.crop_start_y, cx, cy, outline="red", tag="crop_ui")
    def on_release(self, e):
        self.is_dragging_text = False
        if self.is_cropping_mode:
            x2, y2 = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
            if abs(x2-self.crop_start_x)>5: self.active_crop_box = (min(self.crop_start_x, x2)/self.ratio, min(self.crop_start_y, y2)/self.ratio, max(self.crop_start_x, x2)/self.ratio, max(self.crop_start_y, y2)/self.ratio)
            self.is_cropping_mode = False; self.canvas.config(cursor="arrow"); self.show_img()
    def input_text(self):
        ans = simpledialog.askstring("Chữ đỏ", "Nội dung | Cỡ (Mặc định: 150)")
        if ans: 
            self.history.append((self.active_crop_box, self.active_text_overlay, list(self.text_pos_orig), self.text_size))
            if "|" in ans: p = ans.split("|"); self.active_text_overlay, self.text_size = p[0].strip(), int(p[1].strip())
            else: self.active_text_overlay, self.text_size = ans.strip(), 150
            self.show_img()
    def prev_img(self): self.current_idx = max(0, self.current_idx-1); self.current_rotation = 0; self.show_img()
    def next_img(self): self.current_idx = min(len(self.image_list)-1, self.current_idx+1); self.current_rotation = 0; self.show_img()
    def show_img(self):
        if not self.image_list: return
        img = Image.open(self.image_list[self.current_idx])
        img = ImageOps.exif_transpose(img) 
        w, h = img.size
        if self.current_rotation != 0: img = img.rotate(-self.current_rotation, expand=True); w, h = img.size
        if self.active_text_overlay:
            draw = ImageDraw.Draw(img); f = ImageFont.truetype("arialbd.ttf", self.text_size)
            draw.text(tuple(self.text_pos_orig), self.active_text_overlay, fill=(255,0,0), font=f)
        disp = img.copy(); disp.thumbnail((self.zoom_level, self.zoom_level))
        self.ratio = disp.size[0]/w; self.tk_img = ImageTk.PhotoImage(disp)
        self.canvas.delete("all"); self.canvas.create_image(0,0, image=self.tk_img, anchor="nw")
        if self.active_crop_box:
            l, t, r, b = [v*self.ratio for v in self.active_crop_box]; self.canvas.create_rectangle(l,t,r,b, outline="red", width=2)

if __name__ == "__main__":
    root = tk.Tk(); app = TSSRPowerTool_V40_13_Final_Standard(root); root.mainloop()
