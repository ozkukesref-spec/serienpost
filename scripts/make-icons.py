from PIL import Image, ImageDraw
import sys
out = sys.argv[1]
for s in (16, 32, 64, 80, 128):
    S = s * 4
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, S - 1, S - 1], radius=S // 5, fill=(15, 118, 110, 255))
    # two stacked envelopes
    m = S // 6
    for off, col in ((S // 10, (153, 246, 228, 255)), (0, (255, 255, 255, 255))):
        x0, y0, x1, y1 = m + off, m + S // 8 - off, S - m + off - S // 10, S - m - S // 8 - off + S // 10
        d.rectangle([x0, y0, x1, y1], fill=col, outline=(15, 118, 110, 255), width=max(2, S // 40))
        d.line([x0, y0, (x0 + x1) // 2, (y0 + y1) // 2 + S // 30, x1, y0], fill=(15, 118, 110, 255), width=max(2, S // 30))
    im.resize((s, s), Image.LANCZOS).save(f"{out}/icon-{s}.png")
