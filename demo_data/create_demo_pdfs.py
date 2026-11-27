"""
Generates rich, realistic PDF test documents exercising every aspect of the
multimodal RAG extraction engine: text, tables, dimensions, measurements,
specifications, connections, and simulated scanned pages.
"""

from pathlib import Path
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from PIL import Image, ImageDraw

OUT_DIR = Path(__file__).resolve().parent
OUT_DIR.mkdir(parents=True, exist_ok=True)
styles = getSampleStyleSheet()

# Custom styles
title_style = ParagraphStyle(
    "DocTitle",
    parent=styles["Heading1"],
    fontSize=18,
    leading=22,
    textColor=colors.HexColor("#1E3A8A"),
    spaceAfter=12
)
h2_style = ParagraphStyle(
    "DocH2",
    parent=styles["Heading2"],
    fontSize=13,
    leading=16,
    textColor=colors.HexColor("#2563EB"),
    spaceBefore=12,
    spaceAfter=6
)
body_style = ParagraphStyle(
    "DocBody",
    parent=styles["Normal"],
    fontSize=10,
    leading=14,
    textColor=colors.HexColor("#1E293B"),
    spaceAfter=6
)


def create_technical_spec():
    """Technical Specification - Control System XR-500."""
    pdf_path = OUT_DIR / "technical_spec.pdf"
    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("TECHNICAL SPECIFICATION - ADVANCED CONTROL UNIT XR-500", title_style))
    story.append(Paragraph("System Architecture, Operational Parameters, and Component Interconnects", h2_style))
    story.append(Spacer(1, 10))

    story.append(Paragraph(
        "The XR-500 is a mission-critical industrial automation controller designed for high-vibration "
        "and high-temperature environments. It incorporates dual redundant 32-bit Cortex-M7 processing cores, "
        "galvanically isolated analog telemetry front-ends, and configurable PWM driver outputs.",
        body_style
    ))

    story.append(Paragraph("System Electrical Specifications", h2_style))
    specs_text = (
        "Operating Voltage: 24V DC<br/>"
        "Input Voltage Range: 18V to 36V DC<br/>"
        "Maximum Quiescent Current: 450mA<br/>"
        "Peak Surge Power: 85W<br/>"
        "Dielectric Withstand Voltage: 1500V AC<br/>"
        "Clock Frequency: 480MHz<br/>"
        "Operating Temperature: -40°C to +85°C<br/>"
        "Storage Temperature: -55°C to +125°C<br/>"
        "Permissible Relative Humidity: 5% to 95% non-condensing"
    )
    story.append(Paragraph(specs_text, body_style))
    story.append(Spacer(1, 10))

    story.append(Paragraph("Physical Dimensions & Mechanical Enclosure", h2_style))
    story.append(Paragraph(
        "Overall Enclosure Dimensions: 220 x 145 x 65 mm.<br/>"
        "Chassis Material: Die-cast Aluminum alloy AL-6061-T6.<br/>"
        "Total Assembly Weight: 1.45 kg.<br/>"
        "Mounting Hole Diameter: 5.5mm spaced at 200 x 125 mm.",
        body_style
    ))
    story.append(Spacer(1, 10))

    story.append(Paragraph("Hardware Interconnects & Signal Pathways", h2_style))
    story.append(Paragraph(
        "1. Connector J1 connects to 24V Power Bus.<br/>"
        "2. Node U1 Pin 14 connects to Common Ground GND.<br/>"
        "3. CAN-Transceiver U3 connected to RS-485 Bus Controller.<br/>"
        "4. Switch SW1 wired to Main Safety Relay K1.<br/>"
        "5. Sensor Input ANALOG_IN_1 connects to Low-Pass Filter R4 and C7.<br/>"
        "6. Microcontroller Output PWM_CH1 connects to Gate Driver IC2.",
        body_style
    ))
    story.append(Spacer(1, 10))

    story.append(Paragraph("Subsystem Component Specifications", h2_style))
    table_data = [
        ["Designator", "Part Number", "Description", "Value / Rating", "Tolerance"],
        ["U1", "STM32H743ZIT6", "Dual Core MCU Cortex-M7", "480MHz, 2MB Flash", "Nominal"],
        ["U2", "AD7124-8BRUZ", "24-Bit Low Noise ADC", "19.2kHz (16-channel)", "±0.5%"],
        ["R1", "RC1206FR-0710KL", "Precision Shunt Resistor", "10kΩ (0.25W)", "±0.1%"],
        ["R2", "RC0805FR-074K7L", "Pull-Up Bus Resistor", "4.7kΩ (0.125W)", "±1%"],
        ["C1", "GRM31CR61E107KA12L", "Multilayer Ceramic Capacitor", "100µF (25V)", "±10%"],
        ["C2", "C0603C104K5RACTU", "Decoupling Capacitor", "100nF (50V)", "±5%"],
        ["L1", "MSS1210-223MEB", "Shielded Power Inductor", "22µH (4.2A)", "±20%"],
        ["D1", "ES1J", "Super Fast Rectifier Diode", "600V (1A)", "Standard"]
    ]

    t = Table(table_data, colWidths=[65, 120, 165, 110, 80])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1E3A8A')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 9),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor('#F8FAFC'), colors.white]),
        ('FONTSIZE', (0, 1), (-1, -1), 8),
    ]))
    story.append(t)

    doc.build(story)
    print(f"Created {pdf_path}")


def create_electrical_bom():
    """Bill of Materials - Circuit Board CB-200."""
    pdf_path = OUT_DIR / "electrical_components.pdf"
    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("BILL OF MATERIALS - CIRCUIT BOARD ASSEMBLY CB-200", title_style))
    story.append(Paragraph("Commercial Procurement, Component Quantities, and Unit Costs", h2_style))
    story.append(Spacer(1, 10))

    bom_data = [
        ["Item", "Part Number", "Description", "Qty", "Unit Price", "Supplier"],
        ["1", "STM32F401RET6", "ARM Cortex-M4 Microcontroller", "1", "$6.45", "Digi-Key"],
        ["2", "LM7805CT", "Linear Voltage Regulator 5V 1.5A", "2", "$0.85", "Mouser"],
        ["3", "NE555P", "Precision Pulse Timer IC", "4", "$0.42", "Arrow Electronics"],
        ["4", "1N4007-TP", "Standard Recovery Diode 1000V", "8", "$0.08", "Newark"],
        ["5", "2N2222A", "NPN General Purpose Transistor", "12", "$0.15", "Digi-Key"],
        ["6", "CRCW080510K0FKEA", "Resistor 10kΩ 1% 0805", "25", "$0.02", "Mouser"],
        ["7", "CRCW08054K70FKEA", "Resistor 4.7kΩ 1% 0805", "20", "$0.02", "Mouser"],
        ["8", "CRCW1206100RFKEA", "Resistor 100Ω 1% 1206", "15", "$0.03", "Digi-Key"],
        ["9", "EEE-TG1V101UP", "Electrolytic Cap 100µF 35V", "6", "$0.55", "Mouser"],
        ["10", "CL21B104KBCNNNC", "Ceramic Cap 100nF 50V", "40", "$0.01", "Arrow Electronics"],
        ["11", "ECS-160-20-4X-DU", "Crystal Oscillator 16.000MHz", "1", "$0.78", "Digi-Key"],
        ["12", "G5LE-14-DC24", "Miniature Power Relay 24VDC 10A", "3", "$1.95", "Newark"],
        ["13", "B3F-1000", "Tactile Pushbutton Switch", "4", "$0.32", "Digi-Key"],
        ["14", "WP7113ID", "High Efficiency Red LED 20mA", "6", "$0.18", "Mouser"],
        ["15", "1725656", "Terminal Block 4-Pin 5.08mm", "2", "$1.12", "Phoenix Contact"]
    ]

    t = Table(bom_data, colWidths=[40, 130, 190, 40, 65, 85])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1E3A8A')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 9),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor('#F8FAFC'), colors.white]),
        ('FONTSIZE', (0, 1), (-1, -1), 8),
    ]))
    story.append(t)
    story.append(Spacer(1, 14))

    story.append(Paragraph("Assembly Notes & Inspection Standards", h2_style))
    story.append(Paragraph(
        "Soldering standard: IPC-A-610 Class 3 for high-reliability electronics.<br/>"
        "Lead-free wave and reflow soldering profile peak temperature: 245°C.<br/>"
        "Conformal coating requirement: Silicone type SR thickness 50µm.<br/>"
        "Insulation resistance test minimum threshold: 500MΩ at 500V DC.",
        body_style
    ))

    doc.build(story)
    print(f"Created {pdf_path}")


def create_process_document():
    """Manufacturing Process - Assembly Line A."""
    pdf_path = OUT_DIR / "process_document.pdf"
    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("STANDARD OPERATING PROCEDURE: MODULE FABRICATION", title_style))
    story.append(Paragraph("Assembly Line A - Step-by-Step Quality Protocols", h2_style))
    story.append(Spacer(1, 10))

    steps = [
        "Step 1: Raw Material Incoming Inspection - Verify raw sheet thickness of 3.2mm and aluminum purity of 99.5%.",
        "Step 2: CNC Milling and Stamping - Mill enclosure cavity to depth 45mm with tolerance of ±0.05mm.",
        "Step 3: Chemical Surface Passivation - Immerse chassis in chromate solution at temperature 65°C for 180s.",
        "Step 4: Robotic SMT Assembly - Place components with placement speed of 12000cph and precision of 25µm.",
        "Step 5: Automated Optical Inspection (AOI) - Inspect solder joints and detect bridging faults.",
        "Step 6: Thermal Reflow Soldering - Pass through 8-zone reflow oven at conveyor speed of 0.85m/min.",
        "Step 7: Enclosure Fastening - Torque M3 screws to 1.8 N·m and M4 chassis bolts to 4.2 N·m.",
        "Step 8: Final High-Pot Dielectric Testing - Apply 2000V AC test voltage for duration of 60s."
    ]

    for s in steps:
        story.append(Paragraph(s, body_style))
        story.append(Spacer(1, 4))

    story.append(Spacer(1, 10))
    story.append(Paragraph("Process Quality Control Limits", h2_style))

    qc_table = [
        ["Parameter", "Target Value", "Lower Limit", "Upper Limit", "Unit"],
        ["Solder Paste Thickness", "125", "110", "140", "µm"],
        ["Oven Peak Temperature", "245", "240", "250", "°C"],
        ["Reflow Time Above Liquidus", "65", "50", "80", "s"],
        ["Pneumatic Line Pressure", "6.2", "5.8", "6.5", "bar"],
        ["Cleanroom Particle Count", "350", "0", "1000", "ppm"]
    ]
    t = Table(qc_table, colWidths=[160, 80, 80, 80, 80])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#059669')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CBD5E1')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor('#ECFDF5'), colors.white]),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))
    story.append(t)

    doc.build(story)
    print(f"Created {pdf_path}")


def create_mixed_content_pdf():
    """Document with mixed text, tables, and embedded diagrams."""
    pdf_path = OUT_DIR / "mixed_content.pdf"
    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("SMART ENERGY GRID SENSOR NODE REPORT", title_style))
    story.append(Paragraph("Technical Evaluation, Wiring Diagrams, and Telemetry Matrix", h2_style))
    story.append(Spacer(1, 10))

    story.append(Paragraph(
        "This engineering report outlines the deployment of wireless sensor nodes along rural distribution feeders. "
        "Each unit monitors primary feeder voltage up to 13.8kV, line current up to 600A, and ambient temperature from -30°C to +70°C.",
        body_style
    ))
    story.append(Spacer(1, 8))

    # Embed flowchart image if present
    fc_img_path = OUT_DIR / "flowchart.png"
    if fc_img_path.exists():
        story.append(Paragraph("Figure 1: Embedded Substation Telemetry Flowchart", h2_style))
        story.append(RLImage(str(fc_img_path), width=450, height=350))
        story.append(Spacer(1, 10))

    story.append(Paragraph("Telemetry Sampling Specifications", h2_style))
    story.append(Paragraph(
        "Operating Frequency: 915MHz ISM Band<br/>"
        "RF Output Power: 100mW (20dBm)<br/>"
        "Antenna Gain: 3.5dBi<br/>"
        "Solar Panel Rating: 15W at 18V<br/>"
        "Backup Battery: 12V 7.2Ah Sealed Lead Acid<br/>"
        "Standby Current Draw: 8.5mA",
        body_style
    ))

    doc.build(story)
    print(f"Created {pdf_path}")


def create_scanned_pdf():
    """Simulates a scanned legacy document page by creating a rasterized image PDF."""
    pdf_path = OUT_DIR / "scanned_spec.pdf"
    img_path = OUT_DIR / "scanned_page.png"

    # Create image with slight rotation / scan texture
    img = Image.new("RGB", (1200, 1600), color="#FAFAF9")
    draw = ImageDraw.Draw(img)

    draw.text((100, 120), "LEGACY SCAN: HYDRAULIC VALVE SPECIFICATION SHEET", fill="#1C1917")
    draw.text((100, 180), "Part Code: HYD-V92-PNEUMATIC", fill="#44403C")
    draw.text((100, 240), "Nominal Operating Pressure: 250 bar", fill="#1C1917")
    draw.text((100, 280), "Burst Pressure Rating: 600 bar", fill="#1C1917")
    draw.text((100, 320), "Maximum Flow Rate: 120 L/min", fill="#1C1917")
    draw.text((100, 360), "Fluid Viscosity Range: 10 to 380 cSt", fill="#1C1917")
    draw.text((100, 400), "Port Size: G 1/2 BSPP", fill="#1C1917")
    draw.text((100, 440), "Solenoid Coil Voltage: 24V DC / 30W", fill="#1C1917")
    draw.text((100, 480), "Step 1: Check hydraulic fluid level before valve installation.", fill="#1C1917")
    draw.text((100, 520), "Step 2: Torque mounting bolts to 35 N·m in cross pattern.", fill="#1C1917")
    draw.text((100, 560), "Step 3: Purge air trapped in lines at bleed screw B1.", fill="#1C1917")

    img.save(str(img_path))

    # Compile into single-page PDF containing only the image
    doc = SimpleDocTemplate(str(pdf_path), pagesize=letter, rightMargin=10, leftMargin=10, topMargin=10, bottomMargin=10)
    story = [RLImage(str(img_path), width=580, height=750)]
    doc.build(story)
    print(f"Created {pdf_path}")


if __name__ == "__main__":
    create_technical_spec()
    create_electrical_bom()
    create_process_document()
    create_mixed_content_pdf()
    create_scanned_pdf()
