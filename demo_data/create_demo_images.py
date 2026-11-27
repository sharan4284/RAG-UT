"""
Generates realistic technical images, schematics, flowcharts, and tables
for evaluating multimodal computer vision extraction.
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

OUT_DIR = Path(__file__).resolve().parent
OUT_DIR.mkdir(parents=True, exist_ok=True)


def draw_arrow(draw, start, end, fill="black", width=2, arrow_size=8):
    """Draws a directed arrow between two 2D points."""
    x1, y1 = start
    x2, y2 = end
    draw.line([start, end], fill=fill, width=width)
    import math
    angle = math.atan2(y2 - y1, x2 - x1)
    p1 = (x2 - arrow_size * math.cos(angle - math.pi / 6), y2 - arrow_size * math.sin(angle - math.pi / 6))
    p2 = (x2 - arrow_size * math.cos(angle + math.pi / 6), y2 - arrow_size * math.sin(angle + math.pi / 6))
    draw.polygon([end, p1, p2], fill=fill)


def create_flowchart():
    """Generates a technical process control flowchart image."""
    img = Image.new("RGB", (900, 700), color="white")
    draw = ImageDraw.Draw(img)

    # Title
    draw.text((280, 20), "INDUSTRIAL PROCESS CONTROL FLOWCHART", fill="#0F172A")

    # Start Node (Rounded box / Oval)
    draw.rounded_rectangle([350, 70, 550, 120], radius=25, outline="#2563EB", width=3, fill="#EFF6FF")
    draw.text((385, 87), "START PROCESS", fill="#1E3A8A")

    # Arrow 1
    draw_arrow(draw, (450, 120), (450, 170), fill="#2563EB")

    # Step 1: Ingest Signal (Rectangle)
    draw.rectangle([320, 170, 580, 230], outline="#2563EB", width=3, fill="#F8FAFC")
    draw.text((350, 192), "1. SENSOR SAMPLING (500Hz)", fill="#0F172A")

    # Arrow 2
    draw_arrow(draw, (450, 230), (450, 280), fill="#2563EB")

    # Decision Diamond
    # Diamond centered at (450, 360), w=200, h=120
    draw.polygon([(450, 300), (570, 360), (450, 420), (330, 360)], outline="#D97706", width=3, fill="#FEF3C7")
    draw.text((385, 352), "VOLTAGE > 12V ?", fill="#92400E")

    # Branch YES (Right)
    draw_arrow(draw, (570, 360), (670, 360), fill="#D97706")
    draw.text((595, 340), "YES", fill="#D97706")

    # Overvoltage Box
    draw.rectangle([670, 330, 870, 390], outline="#DC2626", width=3, fill="#FEE2E2")
    draw.text((690, 352), "ENGAGE CLAMP (15V)", fill="#991B1B")

    # Branch NO (Down)
    draw_arrow(draw, (450, 420), (450, 490), fill="#059669")
    draw.text((460, 445), "NO", fill="#059669")

    # Step 2: Normal Regulation
    draw.rectangle([320, 490, 580, 550], outline="#059669", width=3, fill="#ECFDF5")
    draw.text((350, 512), "REGULATION PWM (85%)", fill="#065F46")

    # Arrows to END
    draw_arrow(draw, (450, 550), (450, 600), fill="#2563EB")
    draw_arrow(draw, (770, 390), (770, 625), fill="#2563EB")
    draw.line([(770, 625), (550, 625)], fill="#2563EB", width=2)

    # END Node
    draw.rounded_rectangle([350, 600, 550, 650], radius=25, outline="#2563EB", width=3, fill="#EFF6FF")
    draw.text((395, 617), "SYSTEM NORMAL", fill="#1E3A8A")

    path = OUT_DIR / "flowchart.png"
    img.save(str(path))
    print(f"Created {path}")


def create_circuit_diagram():
    """Generates an electrical circuit schematic image with components and connections."""
    img = Image.new("RGB", (850, 600), color="white")
    draw = ImageDraw.Draw(img)

    draw.text((250, 20), "PRECISION DC VOLTAGE REGULATOR CIRCUIT", fill="#0F172A")

    # Main wire loop
    # Top wire: (150, 150) to (700, 150)
    # Bottom wire (GND): (150, 450) to (700, 450)
    draw.line([(150, 150), (700, 150)], fill="#1E293B", width=3)
    draw.line([(150, 450), (700, 450)], fill="#1E293B", width=3)

    # Power Source V1 (Left)
    draw.line([(150, 150), (150, 450)], fill="#1E293B", width=3)
    draw.ellipse([125, 275, 175, 325], outline="#2563EB", width=3, fill="#EFF6FF")
    draw.text((140, 290), "+ -", fill="#2563EB")
    draw.text((70, 290), "V1 = 12V", fill="#1E3A8A")

    # Resistor R1 on top wire
    draw.rectangle([280, 130, 360, 170], outline="#D97706", width=3, fill="#FEF3C7")
    draw.text((295, 142), "R1: 10kΩ", fill="#92400E")

    # Capacitor C1 (Shunt)
    draw.line([(450, 150), (450, 260)], fill="#1E293B", width=3)
    draw.line([(430, 260), (470, 260)], fill="#059669", width=4)
    draw.line([(430, 280), (470, 280)], fill="#059669", width=4)
    draw.line([(450, 280), (450, 450)], fill="#1E293B", width=3)
    draw.text((485, 265), "C1 = 100µF, 25V", fill="#065F46")

    # Resistor R2 (Shunt Load)
    draw.line([(620, 150), (620, 260)], fill="#1E293B", width=3)
    draw.rectangle([600, 260, 640, 340], outline="#D97706", width=3, fill="#FEF3C7")
    draw.text((655, 290), "R2: 4.7kΩ (Load)", fill="#92400E")
    draw.line([(620, 340), (620, 450)], fill="#1E293B", width=3)

    # Ground Terminal (GND)
    draw.line([(450, 450), (450, 480)], fill="#1E293B", width=3)
    draw.line([(430, 480), (470, 480)], fill="#1E293B", width=4)
    draw.line([(438, 490), (462, 490)], fill="#1E293B", width=3)
    draw.line([(444, 500), (456, 500)], fill="#1E293B", width=2)
    draw.text((465, 485), "GND (0V)", fill="#475569")

    # Annotations and Measurements
    draw.text((50, 540), "Operating Temp: -20°C to +85°C | Quiescent Current: 15mA | Board Dimension: 120 x 85 mm", fill="#64748B")

    path = OUT_DIR / "circuit_diagram.png"
    img.save(str(path))
    print(f"Created {path}")


def create_data_table_image():
    """Generates an image of a structured component inventory table."""
    img = Image.new("RGB", (900, 500), color="white")
    draw = ImageDraw.Draw(img)

    draw.text((260, 20), "BILL OF MATERIALS & COMPONENT RATINGS", fill="#1E3A8A")

    # Header Row
    headers = ["Part ID", "Component Description", "Nominal Value", "Tolerance", "Package Type"]
    col_widths = [100, 300, 160, 120, 160]
    start_x = 30
    start_y = 60
    row_height = 42

    # Draw Header Box
    curr_x = start_x
    for i, h in enumerate(headers):
        w = col_widths[i]
        draw.rectangle([curr_x, start_y, curr_x + w, start_y + row_height], outline="#1E3A8A", fill="#1E3A8A", width=1)
        draw.text((curr_x + 12, start_y + 12), h, fill="white")
        curr_x += w

    # Rows
    rows_data = [
        ("U1", "Microcontroller Core MCU", "3.3V (168MHz)", "±1%", "LQFP-64"),
        ("R1", "Thick Film Chip Resistor", "10kΩ", "±0.5%", "SMD-0805"),
        ("R2", "Power Shunt Resistor", "4.7kΩ (0.5W)", "±1%", "SMD-1206"),
        ("C1", "Aluminum Electrolytic Capacitor", "100µF (50V)", "±10%", "Radial 8x11"),
        ("C2", "Ceramic Decoupling Capacitor", "100nF (25V)", "±5%", "SMD-0603"),
        ("D1", "Fast Recovery Rectifier Diode", "1000V (1A)", "Standard", "DO-41"),
        ("L1", "Toroidal Power Inductor", "220µH (2.5A)", "±15%", "Through-Hole"),
        ("SW1", "Subminiature SPDT Toggle Switch", "24V DC / 2A", "Mechanical", "Panel Mount")
    ]

    for r_idx, row in enumerate(rows_data):
        y = start_y + (r_idx + 1) * row_height
        curr_x = start_x
        bg = "#F8FAFC" if r_idx % 2 == 0 else "#FFFFFF"
        for c_idx, val in enumerate(row):
            w = col_widths[c_idx]
            draw.rectangle([curr_x, y, curr_x + w, y + row_height], outline="#CBD5E1", fill=bg, width=1)
            draw.text((curr_x + 12, y + 12), val, fill="#0F172A")
            curr_x += w

    path = OUT_DIR / "data_table.png"
    img.save(str(path))
    print(f"Created {path}")


if __name__ == "__main__":
    create_flowchart()
    create_circuit_diagram()
    create_data_table_image()
