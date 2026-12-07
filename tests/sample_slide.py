from PIL import Image, ImageDraw


def sample_slide(width=1000, height=600, edge=0.90, *, footer=True):
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    bottom = round(height * edge)
    draw.rectangle((width * 0.05, height * 0.1, width * 0.95, bottom - 1), fill=(227, 239, 244))
    if footer:
        mark_height = max(8, round(height * 0.02))
        for left, right, offset in ((0.06, 0.20, 10), (0.82, 0.94, 13)):
            top = bottom + offset
            draw.rectangle((width * left, top, width * right, top + mark_height), fill=(10, 50, 150))
    return image
