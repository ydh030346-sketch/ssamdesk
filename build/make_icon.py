"""트레이 아이콘과 같은 모양의 프로그램 아이콘(.ico)을 만듭니다."""
import os
from PIL import Image, ImageDraw

here = os.path.dirname(os.path.abspath(__file__))


def draw(size):
    s = size / 64
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((4 * s, 4 * s, 60 * s, 60 * s), 12 * s, fill="#1a73e8")
    d.rounded_rectangle((34 * s, 34 * s, 60 * s, 60 * s), 8 * s, fill="#f9ab00")
    d.line((14 * s, 30 * s, 22 * s, 38 * s, 36 * s, 18 * s), fill="white", width=int(6 * s))
    return img


big = draw(256)
big.save(os.path.join(here, "icon.ico"),
         sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print("icon.ico 생성 완료")
