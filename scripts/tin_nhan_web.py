# -*- coding: utf-8 -*-
"""Mã hoá tin nhắn ngày cho trang tin_nhan.html (gửi Zalo một chạm trên điện thoại).
Đọc tin_nhan.txt (do scripts/make-message.ps1 tạo) + mật khẩu  ->  tin_nhan.enc.js (thư mục gốc, cùng chỗ index.html)
Mật khẩu: matkhau.txt ở thư mục gốc (không đẩy lên GitHub). Chưa có thì dùng chung mật khẩu trang OCARCARE Monitor.
Thiếu tin nhắn hoặc mật khẩu thì cảnh báo và bỏ qua, không làm hỏng update.bat."""
import datetime as dt, json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

PW_FILES = [
    os.path.join(ROOT, "matkhau.txt"),
    r"D:\5. OCARCARE Report\Monitor\matkhau.txt",      # dùng chung mật khẩu với OCARCARE nếu VST chưa có file riêng
]


def read(path):
    try:
        with open(path, encoding="utf-8-sig") as f:
            return f.read().strip()
    except OSError:
        return ""


def main():
    try:
        import aes_ctr
        text = read(os.path.join(ROOT, "tin_nhan.txt"))
        if not text:
            print("  [CANH BAO] Chua co tin_nhan.txt - bo qua trang Tin nhan")
            return
        pw = next((p for p in (read(f) for f in PW_FILES) if p), "")
        if not pw:
            print("  [CANH BAO] Chua co file mat khau (matkhau.txt) - bo qua trang Tin nhan")
            return
        payload = {"noibo": text, "tao_luc": dt.datetime.now().strftime("%Y-%m-%dT%H:%M")}
        enc = aes_ctr.encrypt(json.dumps(payload, ensure_ascii=False).encode("utf-8"), pw)
        out = os.path.join(ROOT, "tin_nhan.enc.js")
        with open(out, "w", encoding="utf-8", newline="\n") as f:
            f.write("window.VST_MSG=" + json.dumps(enc) + ";\n")
        print("  Da ghi tin_nhan.enc.js (trang gui Zalo mot cham, da ma hoa)")
    except Exception as e:                                   # không bao giờ làm dừng update.bat
        print(f"  [CANH BAO] Khong tao duoc trang Tin nhan: {e}")


if __name__ == "__main__":
    main()
