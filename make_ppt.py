import os
import json
from pptx import Presentation
from pptx.util import Emu, Inches

INPUT_DIR = "output"
OUTPUT_DIR = "pptx"

TEMPLATE_PPT = "template/template.pptx"
TEMPLATE_PRE = "template/pre.png"
TEMPLATE_NEXT = "template/next.png"

template_prs = Presentation(TEMPLATE_PPT)
template_slide = template_prs.slides[0]

pre_shape = None
next_shape = None

for shp in template_slide.shapes:

    if shp.name.upper() == "PRE":
        pre_shape = shp

    elif shp.name.upper() == "NEXT":
        next_shape = shp

# Fixed slide size để đồng nhất tỉ lệ (13.333 x 7.5 inch)
FIXED_SLIDE_WIDTH = Inches(13.333)
FIXED_SLIDE_HEIGHT = Inches(7.5)

PRE_LEFT = pre_shape.left
PRE_TOP = pre_shape.top
PRE_WIDTH = pre_shape.width
PRE_HEIGHT = pre_shape.height

NEXT_LEFT = next_shape.left
NEXT_TOP = next_shape.top
NEXT_WIDTH = next_shape.width
NEXT_HEIGHT = next_shape.height

def scale_nav_x(value, prs):
    return int(value * prs.slide_width / FIXED_SLIDE_WIDTH)

def scale_nav_y(value, prs):
    return int(value * prs.slide_height / FIXED_SLIDE_HEIGHT)

def px_to_emu(px):
    return int(px * 9525)

if not os.path.exists(OUTPUT_DIR):
    os.makedirs(OUTPUT_DIR)

folders = [f for f in os.listdir(INPUT_DIR) if os.path.isdir(os.path.join(INPUT_DIR, f))]
folders.sort()

for folder in folders:
    folder_path = os.path.join(INPUT_DIR, folder)

    print(f"\n🚀 Processing folder: {folder}")

    prs = Presentation()
    # ✅ Set fixed slide size để đồng nhất tỉ lệ (13.333 x 7.5 inch)
    prs.slide_width = FIXED_SLIDE_WIDTH
    prs.slide_height = FIXED_SLIDE_HEIGHT

    # 🔥 loop từng PSD (1,2,...)
    psd_folders = [f for f in os.listdir(folder_path) if os.path.isdir(os.path.join(folder_path, f))]
    psd_folders.sort(key=lambda x: (0, int(x)) if x.isdigit() else (1, x))

    for psd_folder in psd_folders:
        psd_path = os.path.join(folder_path, psd_folder)

        print(f"👉 PSD: {psd_folder}")

        psd_meta_path = os.path.join(psd_path, "__psd.json")

        if not os.path.exists(psd_meta_path):
            print("❌ Missing PSD size")
            continue

        with open(psd_meta_path, encoding="utf-8") as f:
            psd_meta = json.load(f)

        psd_width_px = psd_meta.get("width", 0)
        psd_height_px = psd_meta.get("height", 0)

        if psd_width_px <= 0 or psd_height_px <= 0:
            print("❌ Invalid PSD size")
            continue

        # Tính tỉ lệ scale từ PSD sang Fixed slide size
        scale_x = FIXED_SLIDE_WIDTH / px_to_emu(psd_width_px)
        scale_y = FIXED_SLIDE_HEIGHT / px_to_emu(psd_height_px)

        slide = prs.slides.add_slide(prs.slide_layouts[6])

        # 🔥 đọc layer (FLAT - đúng với structure hiện tại của bạn)
        layers = []

        for file in os.listdir(psd_path):
            if not file.endswith(".png"):
                continue

            img_path = os.path.join(psd_path, file)
            json_path = img_path.replace(".png", ".json")

            if not os.path.exists(json_path):
                continue

            try:
                with open(json_path, encoding="utf-8") as f:
                    meta = json.load(f)
            except:
                continue

            layers.append({
                "img": img_path,
                "left": meta.get("left", 0),
                "top": meta.get("top", 0),
                "width": meta.get("width", 0),
                "height": meta.get("height", 0),
                "z": meta.get("zIndex", 0)
            })

        if not layers:
            print("⚠️ No layers found")
            continue

        # 🔥 sort đúng thứ tự Photoshop
        layers.sort(key=lambda x: x["z"],reverse=True)

        for layer in layers:
            try:
                # Scale vị trí và kích thước layer theo tỉ lệ mới
                scaled_left = px_to_emu(max(0, layer["left"])) * scale_x
                scaled_top = px_to_emu(max(0, layer["top"])) * scale_y
                scaled_width = px_to_emu(max(1, layer["width"])) * scale_x
                scaled_height = px_to_emu(max(1, layer["height"])) * scale_y

                slide.shapes.add_picture(
                    layer["img"],
                    int(scaled_left),
                    int(scaled_top),
                    width=int(scaled_width),
                    height=int(scaled_height)
                )
            except Exception as e:
                print(f"❌ Error: {layer['img']} → {e}")

        print(f"✅ Slide created for PSD: {psd_folder}")

    # 🔥 add navigation buttons sau khi xử lý hết PSD
    slides = list(prs.slides)
    
    for idx, slide in enumerate(slides):
        # Slide đầu
        if idx == 0:
            if os.path.exists(TEMPLATE_NEXT):
                next_width = scale_nav_x(NEXT_WIDTH, prs)
                next_height = scale_nav_y(NEXT_HEIGHT, prs)
                next_left = int(
                    (prs.slide_width - next_width) / 2
                )
                shp = slide.shapes.add_picture(
                    TEMPLATE_NEXT,
                    next_left,
                    scale_nav_y(NEXT_TOP, prs),
                    width=next_width,
                    height=next_height
                )
                if len(slides) > 1:
                    shp.click_action.target_slide = slides[idx + 1]

        # Slide cuối
        elif idx == len(slides) - 1:
            if os.path.exists(TEMPLATE_PRE):
                pre_width = scale_nav_x(PRE_WIDTH, prs)
                pre_height = scale_nav_y(PRE_HEIGHT, prs)

                pre_left = int(
                   (prs.slide_width - pre_width) / 2
                )

                shp = slide.shapes.add_picture(
                    TEMPLATE_PRE,
                    pre_left,
                    scale_nav_y(PRE_TOP, prs),
                    width=pre_width,
                    height=pre_height
                )
                if len(slides) > 1:
                    shp.click_action.target_slide = slides[idx - 1]

        # Slide giữa
        else:
            if os.path.exists(TEMPLATE_PRE):
                shp_pre = slide.shapes.add_picture(
                    TEMPLATE_PRE,
                    PRE_LEFT,
                    PRE_TOP,
                    width=PRE_WIDTH,
                    height=PRE_HEIGHT
                )
                shp_pre.click_action.target_slide = slides[idx - 1]

            if os.path.exists(TEMPLATE_NEXT):
                shp_next = slide.shapes.add_picture(
                    TEMPLATE_NEXT,
                    NEXT_LEFT,
                    NEXT_TOP,
                    width=NEXT_WIDTH,
                    height=NEXT_HEIGHT
                )
                shp_next.click_action.target_slide = slides[idx + 1]

    # 🔥 save file ppt cho từng folder
    output_file = os.path.join(OUTPUT_DIR, f"{folder}.pptx")

    try:
        prs.save(output_file)
        print(f"🎉 Saved: {output_file}")
    except PermissionError:
        print(f"❌ Không ghi được file {output_file} (đang mở?)")