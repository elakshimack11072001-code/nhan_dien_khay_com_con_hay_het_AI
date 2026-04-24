import os
import cv2
import numpy as np
import tkinter as tk
from datetime import datetime
from PIL import Image, ImageTk

from ultralytics import YOLO
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage

# =========================
# CONFIG
# =========================
MODEL_PATH = "weights/best.pt"
VIDEO_SOURCE = 1
# VIDEO_SOURCE = "http://192.168.25.128:8080/video"

APP_W = 1280
APP_H = 820

ROTATE_MODE = None   # None / "cw" / "ccw" / "180"

CONF_THRESHOLD = 0.50
IMG_SIZE = 640

LOG_FOLDER = "logs"
EXCEL_FILE = "meal_report.xlsx"

AUTO_SAVE_ENABLED = True
CAPTURE_HOUR = 21
CAPTURE_MINUTE = 15

SHOW_SEAT_COORDS = False

SEATS = {
    "CHO_01": {
        "student_name": "NGUYEN_VAN_A",
        "coords": (70, 230, 330, 650)
    },
    "CHO_02": {
        "student_name": "NGUYEN_VAN_B",
        "coords": (380, 230, 640, 650)
    }
}

os.makedirs(LOG_FOLDER, exist_ok=True)


class MealMonitoringAutoApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AI MEAL MONITORING SYSTEM")
        self.root.geometry(f"{APP_W}x{APP_H}")
        self.root.configure(bg="#101010")

        self.model = YOLO(MODEL_PATH)

        self.cap = None
        self.camera_running = False
        self.saved_today = False

        self.current_frame = None
        self.current_results = {}

        self.video_target_w = 930
        self.video_target_h = 650

        self.build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.exit_app)

        # tự chạy camera ngay khi mở app
        self.start_camera()

    # =========================
    # UI
    # =========================
    def build_ui(self):
        header = tk.Frame(self.root, bg="#151515", height=70)
        header.pack(fill="x", side="top")

        title = tk.Label(
            header,
            text="AI MEAL MONITORING SYSTEM",
            font=("Arial", 24, "bold"),
            fg="cyan",
            bg="#151515"
        )
        title.pack(side="left", padx=20, pady=15)

        self.time_label = tk.Label(
            header,
            text="--/--/---- --:--:--",
            font=("Arial", 15, "bold"),
            fg="white",
            bg="#151515"
        )
        self.time_label.pack(side="right", padx=20)

        body = tk.Frame(self.root, bg="#101010")
        body.pack(fill="both", expand=True, padx=10, pady=10)

        left_frame = tk.Frame(body, bg="#101010")
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 10))

        camera_title = tk.Label(
            left_frame,
            text="CAMERA VIEW",
            font=("Arial", 15, "bold"),
            fg="yellow",
            bg="#101010"
        )
        camera_title.pack(anchor="w", pady=(0, 8))

        self.video_label = tk.Label(
            left_frame,
            bg="black",
            width=self.video_target_w,
            height=self.video_target_h
        )
        self.video_label.pack(fill="both", expand=False)

        right_frame = tk.Frame(body, bg="#181818", width=320)
        right_frame.pack(side="right", fill="y")

        stats_title = tk.Label(
            right_frame,
            text="THONG KE HE THONG",
            font=("Arial", 16, "bold"),
            fg="yellow",
            bg="#181818"
        )
        stats_title.pack(pady=(12, 10))

        self.con_label = tk.Label(
            right_frame, text="CON: 0",
            font=("Arial", 15, "bold"),
            fg="lime", bg="#181818"
        )
        self.con_label.pack(pady=6)

        self.het_label = tk.Label(
            right_frame, text="HET: 0",
            font=("Arial", 15, "bold"),
            fg="red", bg="#181818"
        )
        self.het_label.pack(pady=6)

        self.none_label = tk.Label(
            right_frame, text="KHONG PHAT HIEN: 0",
            font=("Arial", 13, "bold"),
            fg="lightgray", bg="#181818"
        )
        self.none_label.pack(pady=6)

        self.auto_label = tk.Label(
            right_frame,
            text=f"AUTO SAVE: ON ({CAPTURE_HOUR:02d}:{CAPTURE_MINUTE:02d})",
            font=("Arial", 13, "bold"),
            fg="magenta",
            bg="#181818"
        )
        self.auto_label.pack(pady=18)

        self.system_status = tk.Label(
            right_frame,
            text="Trang thai: Dang khoi dong camera",
            font=("Arial", 12, "bold"),
            fg="white",
            bg="#181818",
            wraplength=280,
            justify="left"
        )
        self.system_status.pack(pady=(10, 6), padx=12, anchor="w")

        self.note_label = tk.Label(
            right_frame,
            text=(
                "He thong tu dong:\n"
                "- Mo camera khi khoi dong\n"
                "- Theo doi trang thai khay\n"
                "- Tu luu vao dung gio cai dat\n"
                "- Dong file Excel truoc gio luu"
            ),
            font=("Arial", 11),
            fg="#d0d0d0",
            bg="#181818",
            justify="left"
        )
        self.note_label.pack(pady=(5, 10), padx=12, anchor="w")

        bottom_bar = tk.Frame(self.root, bg="#151515", height=40)
        bottom_bar.pack(fill="x", side="bottom")

        self.bottom_status = tk.Label(
            bottom_bar,
            text="He thong dang san sang",
            font=("Arial", 11, "bold"),
            fg="white",
            bg="#151515"
        )
        self.bottom_status.pack(side="left", padx=15, pady=8)

    # =========================
    # HELPERS
    # =========================
    def rotate(self, frame):
        if ROTATE_MODE == "cw":
            return cv2.rotate(frame, cv2.ROTATE_90_CLOCKWISE)
        elif ROTATE_MODE == "ccw":
            return cv2.rotate(frame, cv2.ROTATE_90_COUNTERCLOCKWISE)
        elif ROTATE_MODE == "180":
            return cv2.rotate(frame, cv2.ROTATE_180)
        return frame

    def ensure_excel(self):
        if not os.path.exists(EXCEL_FILE):
            wb = Workbook()
            ws = wb.active
            ws.title = "meal_report"
            ws.append([
                "date",
                "time",
                "seat_id",
                "student_name",
                "status",
                "confidence_percent",
                "image"
            ])
            wb.save(EXCEL_FILE)

    def parse_status(self, class_name):
        name = str(class_name).lower().strip()
        if name == "het_thuc_an":
            return "HET"
        if name == "con_thuc_an":
            return "CON"
        return "KHONG_PHAT_HIEN"

    def detect_in_roi(self, roi):
        if roi is None or roi.size == 0:
            return "KHONG_PHAT_HIEN", 0.0

        results = self.model(
            roi,
            conf=CONF_THRESHOLD,
            imgsz=IMG_SIZE,
            verbose=False
        )

        boxes = results[0].boxes
        if len(boxes) == 0:
            return "KHONG_PHAT_HIEN", 0.0

        best_box = max(results[0].boxes, key=lambda b: float(b.conf[0]))
        cls_id = int(best_box.cls[0])
        conf = float(best_box.conf[0]) * 100
        class_name = self.model.names[cls_id]

        return self.parse_status(class_name), conf

    def draw_text(self, img, text, org, color, scale=0.7, thickness=2):
        cv2.putText(
            img, text, org,
            cv2.FONT_HERSHEY_SIMPLEX,
            scale, (255, 255, 255),
            thickness + 2, cv2.LINE_AA
        )
        cv2.putText(
            img, text, org,
            cv2.FONT_HERSHEY_SIMPLEX,
            scale, color,
            thickness, cv2.LINE_AA
        )

    def draw_panel(self, img, top_left, bottom_right, color=(35, 35, 35), alpha=0.45):
        overlay = img.copy()
        cv2.rectangle(overlay, top_left, bottom_right, color, -1)
        cv2.addWeighted(overlay, alpha, img, 1 - alpha, 0, img)

    def draw_status_badge(self, img, x, y, status, conf):
        if status == "CON":
            color = (0, 180, 0)
        elif status == "HET":
            color = (0, 0, 220)
        else:
            color = (140, 140, 140)

        badge_w = 165
        badge_h = 36

        self.draw_panel(img, (x, y), (x + badge_w, y + badge_h), color=(20, 20, 20), alpha=0.65)
        cv2.rectangle(img, (x, y), (x + badge_w, y + badge_h), color, 2)
        self.draw_text(img, f"{status} | {int(conf)}%", (x + 10, y + 25), color, 0.62, 2)

    def save_excel(self, frame, seat_results):
        self.ensure_excel()

        wb = load_workbook(EXCEL_FILE)
        ws = wb.active

        now = datetime.now()
        date = now.strftime("%Y-%m-%d")
        time = now.strftime("%H-%M-%S")

        for seat_id, info in seat_results.items():
            student_name = info["student_name"]
            status = info["status"]
            conf = info["conf"]
            x1, y1, x2, y2 = info["coords"]

            roi = frame[y1:y2, x1:x2]
            if roi is None or roi.size == 0:
                continue

            path = os.path.join(LOG_FOLDER, f"{date}_{time}_{seat_id}_{student_name}.jpg")
            cv2.imwrite(path, roi)

            ws.append([
                date,
                time,
                seat_id,
                student_name,
                status,
                f"{conf:.2f}",
                ""
            ])

            row = ws.max_row
            try:
                img = XLImage(path)
                img.width = 120
                img.height = 90
                ws.add_image(img, f"G{row}")
                ws.row_dimensions[row].height = 75
            except Exception:
                pass

        wb.save(EXCEL_FILE)

    # =========================
    # CAMERA
    # =========================
    def start_camera(self):
        if self.camera_running:
            return

        self.cap = cv2.VideoCapture(VIDEO_SOURCE)
        self.cap.set(cv2.CAP_PROP_FRAME_WIDTH, 1280)
        self.cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 720)

        if not self.cap.isOpened():
            self.system_status.config(text="Trang thai: Khong mo duoc camera")
            self.bottom_status.config(text="Loi camera")
            return

        self.camera_running = True
        self.system_status.config(text="Trang thai: Camera dang chay")
        self.bottom_status.config(text="Camera dang hoat dong")
        self.update_frame()

    def stop_camera(self):
        self.camera_running = False
        if self.cap is not None:
            self.cap.release()
            self.cap = None

    def exit_app(self):
        self.stop_camera()
        self.root.destroy()

    # =========================
    # UPDATE FRAME
    # =========================
    def update_frame(self):
        if not self.camera_running or self.cap is None:
            return

        ret, frame = self.cap.read()
        if not ret:
            self.root.after(30, self.update_frame)
            return

        frame = self.rotate(frame)
        display = frame.copy()
        self.current_frame = frame.copy()

        seat_results = {}
        con_count = 0
        het_count = 0
        none_count = 0

        self.draw_panel(display, (0, 0), (display.shape[1], 78), color=(15, 15, 15), alpha=0.55)
        self.draw_text(display, "AI MEAL MONITORING SYSTEM", (20, 30), (0, 255, 255), 0.75, 2)
        self.draw_text(display, datetime.now().strftime("%d/%m/%Y  %H:%M:%S"), (20, 60), (255, 255, 255), 0.58, 2)
        self.draw_text(display, "AUTO SAVE: ON", (370, 30), (255, 0, 255), 0.58, 2)

        for seat_id, seat_info in SEATS.items():
            student_name = seat_info["student_name"]
            x1, y1, x2, y2 = seat_info["coords"]

            roi = frame[y1:y2, x1:x2]
            status, conf = self.detect_in_roi(roi)

            seat_results[seat_id] = {
                "student_name": student_name,
                "coords": (x1, y1, x2, y2),
                "status": status,
                "conf": conf
            }

            if status == "CON":
                color = (0, 200, 0)
                con_count += 1
            elif status == "HET":
                color = (0, 0, 220)
                het_count += 1
            else:
                color = (150, 150, 150)
                none_count += 1

            cv2.rectangle(display, (x1, y1), (x2, y2), color, 3)

            label_top = max(0, y1 - 68)
            label_bottom = y1 - 10
            self.draw_panel(display, (x1, label_top), (x1 + 250, label_bottom), color=(10, 10, 10), alpha=0.7)

            self.draw_text(display, seat_id, (x1 + 8, label_top + 24), (255, 255, 0), 0.48, 2)
            self.draw_text(display, student_name, (x1 + 8, label_top + 50), (255, 0, 0), 0.48, 2)
            self.draw_status_badge(display, x1 + 10, y1 + 12, status, conf)

            if SHOW_SEAT_COORDS:
                cv2.putText(
                    display,
                    f"({x1},{y1})-({x2},{y2})",
                    (x1, min(y2 + 18, display.shape[0] - 60)),
                    cv2.FONT_HERSHEY_SIMPLEX,
                    0.45,
                    (0, 255, 255),
                    1
                )

        self.current_results = seat_results

        self.con_label.config(text=f"CON: {con_count}")
        self.het_label.config(text=f"HET: {het_count}")
        self.none_label.config(text=f"KHONG PHAT HIEN: {none_count}")
        self.time_label.config(text=datetime.now().strftime("%d/%m/%Y %H:%M:%S"))

        now = datetime.now()
        if (
            AUTO_SAVE_ENABLED and
            now.hour == CAPTURE_HOUR and
            now.minute == CAPTURE_MINUTE and
            now.second < 5 and
            not self.saved_today
        ):
            try:
                self.save_excel(frame, seat_results)
                self.saved_today = True
                self.system_status.config(text="Trang thai: Da tu dong luu du lieu")
                self.bottom_status.config(text="Da luu Excel dung gio")
            except PermissionError:
                self.system_status.config(text="Trang thai: File Excel dang mo, khong the luu")
                self.bottom_status.config(text="Loi luu Excel")

        if now.hour == 0 and now.minute == 0 and now.second < 5:
            self.saved_today = False

        frame_rgb = cv2.cvtColor(display, cv2.COLOR_BGR2RGB)

        h, w = frame_rgb.shape[:2]
        scale = min(self.video_target_w / w, self.video_target_h / h)
        new_w = int(w * scale)
        new_h = int(h * scale)

        frame_resized = cv2.resize(frame_rgb, (new_w, new_h))
        canvas = np.zeros((self.video_target_h, self.video_target_w, 3), dtype=np.uint8)

        x_offset = (self.video_target_w - new_w) // 2
        y_offset = (self.video_target_h - new_h) // 2
        canvas[y_offset:y_offset + new_h, x_offset:x_offset + new_w] = frame_resized

        img = Image.fromarray(canvas)
        imgtk = ImageTk.PhotoImage(image=img)

        self.video_label.imgtk = imgtk
        self.video_label.configure(image=imgtk)

        self.root.after(30, self.update_frame)


if __name__ == "__main__":
    root = tk.Tk()
    app = MealMonitoringAutoApp(root)
    root.mainloop()