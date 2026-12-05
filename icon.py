from PIL import Image, ImageDraw

storlek = 512
img = Image.new("RGBA", (storlek, storlek), (255, 255, 255, 255))
draw = ImageDraw.Draw(img)

draw.rounded_rectangle([0, 0, storlek, storlek], radius=110, fill=(22, 130, 62, 255))
margin = 76
draw.ellipse([margin, margin, storlek - margin, storlek - margin], fill=(255, 255, 255, 255), outline=(20, 20, 20, 255), width=10)

cx, cy = storlek // 2, storlek // 2
r_in = 62
center_poly = [
    (cx, cy - r_in),
    (cx + int(r_in * 0.95), cy - int(r_in * 0.31)),
    (cx + int(r_in * 0.59), cy + int(r_in * 0.81)),
    (cx - int(r_in * 0.59), cy + int(r_in * 0.81)),
    (cx - int(r_in * 0.95), cy - int(r_in * 0.31)),
]
draw.polygon(center_poly, fill=(25, 25, 25, 255))

yttre_punkter = [
    (cx, margin + 8),
    (storlek - margin - 24, cy - 55),
    (storlek - margin - 65, storlek - margin - 35),
    (margin + 65, storlek - margin - 35),
    (margin + 24, cy - 55),
]
for px, py in yttre_punkter:
    draw.ellipse([px - 34, py - 34, px + 34, py + 34], fill=(25, 25, 25, 255))

for i in range(5):
    draw.line([center_poly[i], yttre_punkter[i]], fill=(25, 25, 25, 255), width=9)

img.save("icon.png")
print("Klart! icon.png är sparad.")
