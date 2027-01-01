"""Vẽ icon của app ra bieu_tuong/app.ico. Cần Pillow (chỉ khi vẽ lại, app không cần)."""
import os

from PIL import Image, ImageDraw

XANH, NGOC, NAVY, TRANG = (0, 119, 255), (31, 191, 196), (11, 37, 69), (255, 255, 255)
XAM = (185, 196, 212)
N = 1024  # vẽ lớn rồi thu nhỏ cho mịn
GOC = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _khien(d, cx, tren, rong, cao, mau):
    t, p = cx - rong / 2, cx + rong / 2
    diem = [(cx, tren), (p, tren + cao * 0.16), (p, tren + cao * 0.52),
            (p - rong * 0.14, tren + cao * 0.77), (cx, tren + cao),
            (t + rong * 0.14, tren + cao * 0.77), (t, tren + cao * 0.52), (t, tren + cao * 0.16)]
    d.polygon(diem, fill=mau)


def ve(co):
    """Ảnh vuông cạnh co. Cỡ nhỏ bỏ dòng kẻ, phóng to khiên để còn nhìn ra."""
    nho = co <= 32
    nen = Image.new("RGB", (1, 2))
    nen.putpixel((0, 0), XANH)
    nen.putpixel((0, 1), NAVY)
    nen = nen.resize((N, N), Image.BILINEAR)
    mat_na = Image.new("L", (N, N), 0)
    ImageDraw.Draw(mat_na).rounded_rectangle((0, 0, N - 1, N - 1), radius=220, fill=255)
    anh = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    anh.paste(nen, (0, 0), mat_na)

    d = ImageDraw.Draw(anh)
    t, tr, p, duoi = (150, 90, 750, 900) if nho else (205, 130, 735, 850)
    gap = 170 if nho else 150
    d.rounded_rectangle((t, tr, p, duoi), radius=50, fill=TRANG)
    d.polygon([(p - gap, tr), (p + 1, tr), (p + 1, tr + gap)], fill=anh.getpixel((p + 20, tr)))
    d.polygon([(p - gap, tr), (p, tr + gap), (p - gap, tr + gap)], fill=XAM)
    if not nho:
        for y, dai in ((270, 270), (365, 380), (460, 220)):
            d.rounded_rectangle((t + 75, y, t + 75 + dai, y + 42), radius=21, fill=XAM)

    cx, y, rong, cao = (650, 390, 620, 610) if nho else (665, 480, 440, 450)
    le = 45 if nho else 32
    _khien(d, cx, y - le, rong + 2 * le, cao + 2 * le, TRANG)
    _khien(d, cx, y, rong, cao, NGOC)
    tich = [(cx - rong * 0.24, y + cao * 0.47), (cx - rong * 0.05, y + cao * 0.65),
            (cx + rong * 0.26, y + cao * 0.33)]
    day = int(rong * (0.16 if nho else 0.12))
    d.line(tich, fill=TRANG, width=day, joint="curve")
    for x, yy in (tich[0], tich[-1]):
        d.ellipse((x - day / 2, yy - day / 2, x + day / 2, yy + day / 2), fill=TRANG)
    return anh.resize((co, co), Image.LANCZOS)


if __name__ == "__main__":
    thu_muc = os.path.join(GOC, "bieu_tuong")
    os.makedirs(thu_muc, exist_ok=True)
    anh = [ve(c) for c in (256, 128, 64, 48, 40, 32, 24, 20, 16)]
    anh[0].save(os.path.join(thu_muc, "app.ico"), sizes=[a.size for a in anh], append_images=anh[1:])
