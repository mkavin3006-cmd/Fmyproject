from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs" / "Firewall_Simulation_Tool_Report.docx"


def set_font(run, name="Calibri", size=11, bold=False, color="000000"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    for row in table.rows:
        for idx, width in enumerate(widths):
            cell = row.cells[idx]
            cell.width = Inches(width)
            set_cell_margins(cell)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def paragraph(doc, text="", style=None, align=None):
    p = doc.add_paragraph(style=style)
    if text:
        run = p.add_run(text)
        set_font(run)
    if align is not None:
        p.alignment = align
    return p


def add_heading(doc, text, level=1):
    p = doc.add_heading(level=level)
    run = p.add_run(text)
    if level == 1:
        set_font(run, size=16, bold=True, color="2E74B5")
    elif level == 2:
        set_font(run, size=13, bold=True, color="2E74B5")
    else:
        set_font(run, size=12, bold=True, color="1F4D78")
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        run = p.add_run(item)
        set_font(run)


def add_numbers(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        run = p.add_run(item)
        set_font(run)


def add_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    set_table_width(table, widths)
    for idx, header in enumerate(headers):
        cell = table.rows[0].cells[idx]
        set_cell_shading(cell, "F2F4F7")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header)
        set_font(run, bold=True, color="102A43")
    for row_data in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row_data):
            p = cells[idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(value)
            set_font(run)
        set_table_width(table, widths)
    doc.add_paragraph()
    return table


def add_footer(section):
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("Firewall Simulation Tool Report")
    set_font(run, size=9, color="627D98")


def configure_document(doc):
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)
    add_footer(section)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    for style_name, size, color, before, after in (
        ("Heading 1", 16, "2E74B5", 16, 8),
        ("Heading 2", 13, "2E74B5", 12, 6),
        ("Heading 3", 12, "1F4D78", 8, 4),
    ):
        style = styles[style_name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.font.bold = True
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)


def build_report():
    doc = Document()
    configure_document(doc)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("FIREWALL SIMULATION TOOL")
    set_font(run, size=22, bold=True, color="0B2545")

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run("Mini Project Report")
    set_font(run, size=14, bold=True, color="2E74B5")

    doc.add_paragraph()
    meta = add_table(
        doc,
        ["Field", "Details"],
        [
            ["Project Domain", "Cybersecurity and network security awareness"],
            ["Programming Language", "Python"],
            ["GUI Toolkit", "Tkinter"],
            ["Main Functions", "Rule creation, traffic filtering, logging, and report generation"],
            ["Default Login", "Username: admin, Password: admin123"],
        ],
        [2.0, 4.5],
    )
    for row in meta.rows:
        row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

    doc.add_page_break()

    add_heading(doc, "Certificate", 1)
    paragraph(
        doc,
        "This is to certify that the mini project titled Firewall Simulation Tool has been designed and developed as part of a cybersecurity-oriented academic exercise. The project demonstrates basic firewall operations by monitoring simulated network traffic, applying predefined security rules, and recording allowed and blocked activities.",
    )
    paragraph(doc, "Signature of Guide: __________________________")
    paragraph(doc, "Signature of Student: ________________________")

    add_heading(doc, "Acknowledgement", 1)
    paragraph(
        doc,
        "I express my sincere thanks to the faculty and department for their guidance and support in completing this mini project. This project helped improve my understanding of firewall concepts, rule-based filtering, traffic monitoring, and activity logging in a practical way.",
    )

    add_heading(doc, "Abstract", 1)
    paragraph(
        doc,
        "Unauthorized access and unwanted network traffic are common security concerns in computer networks. A firewall protects a system by permitting or denying traffic according to security rules. This project presents a Firewall Simulation Tool that demonstrates firewall behavior through a graphical user interface. The tool allows an administrator to create filtering rules based on IP address, port, protocol, and traffic direction. It then monitors simulated traffic, classifies each packet as allowed or blocked, and maintains activity logs for report generation.",
    )
    paragraph(
        doc,
        "The project is intended for learning and demonstration. It does not modify real operating system firewall settings or intercept real packets. Instead, it safely simulates firewall decision-making so students can understand how security policies affect network traffic.",
    )

    doc.add_page_break()

    add_heading(doc, "Table of Contents", 1)
    toc_items = [
        "1. Introduction",
        "2. Aim",
        "3. Problem Statement",
        "4. Objectives",
        "5. Scope of the Project",
        "6. Technologies Used",
        "7. System Requirements",
        "8. System Design",
        "9. Modules Description",
        "10. Algorithm",
        "11. Implementation Overview",
        "12. Testing",
        "13. Expected Outcome",
        "14. Advantages and Limitations",
        "15. Future Enhancements",
        "16. Conclusion",
        "17. Bibliography",
    ]
    add_numbers(doc, toc_items)

    doc.add_page_break()

    add_heading(doc, "1. Introduction", 1)
    paragraph(
        doc,
        "Network security is an important part of computer system protection. In a networked environment, traffic may come from trusted or untrusted sources. If unauthorized traffic is not controlled, attackers may try to access services, scan open ports, or exploit weak configurations. A firewall acts as a barrier between trusted and untrusted networks by enforcing rules that decide whether traffic should be allowed or blocked.",
    )
    paragraph(
        doc,
        "The Firewall Simulation Tool is a desktop application that explains this concept using simulated traffic. It provides a simple admin login, a rule management screen, live traffic monitoring, activity logging, and CSV report generation. The tool is suitable for students because it demonstrates core firewall logic without requiring advanced hardware or real packet capture permissions.",
    )

    add_heading(doc, "2. Aim", 1)
    paragraph(
        doc,
        "The aim of this project is to design and develop a firewall simulation tool that monitors and filters network traffic based on predefined security rules.",
    )

    add_heading(doc, "3. Problem Statement", 1)
    paragraph(
        doc,
        "Unauthorized network access can lead to security threats such as data theft, service misuse, malware communication, and system compromise. A firewall helps reduce these risks by allowing or blocking traffic according to security policies. This project addresses the need for a simple educational tool that demonstrates how firewall rules are created, applied, and logged.",
    )

    add_heading(doc, "4. Objectives", 1)
    add_bullets(
        doc,
        [
            "Monitor incoming and outgoing simulated network traffic.",
            "Allow or block connections based on user-defined rules.",
            "Support filtering by IP address, port number, protocol, and direction.",
            "Maintain logs of network activities for review and reporting.",
            "Improve awareness of basic network security and firewall concepts.",
        ],
    )

    add_heading(doc, "5. Scope of the Project", 1)
    paragraph(
        doc,
        "The project focuses on simulation rather than real packet interception. It creates sample traffic records and applies firewall-like filtering decisions. The scope includes user login, rule creation, traffic filtering, logging, and CSV report generation. It is not intended to replace a production firewall or operating system security feature.",
    )

    add_heading(doc, "6. Technologies Used", 1)
    add_table(
        doc,
        ["Technology", "Purpose"],
        [
            ["Python", "Main programming language used to implement application logic."],
            ["Tkinter", "Graphical user interface for login, rule management, and monitoring."],
            ["CSV", "Simple report export format for activity logs."],
            ["ipaddress module", "Validation and matching of IP addresses and CIDR ranges."],
            ["VS Code / PyCharm", "Suitable IDEs for development and testing."],
        ],
        [2.0, 4.5],
    )

    add_heading(doc, "7. System Requirements", 1)
    add_table(
        doc,
        ["Requirement", "Specification"],
        [
            ["Operating System", "Windows, Linux, or macOS with Python support."],
            ["Software", "Python 3.x."],
            ["Libraries", "Only Python standard library modules are required."],
            ["Processor", "Any modern dual-core processor."],
            ["Memory", "Minimum 2 GB RAM recommended."],
            ["Storage", "Less than 20 MB for source files and reports."],
        ],
        [2.0, 4.5],
    )

    add_heading(doc, "8. System Design", 1)
    paragraph(
        doc,
        "The system follows a simple event-driven desktop application design. The user logs in as an administrator, creates or deletes firewall rules, starts traffic monitoring, and reviews filtering results. Each generated or manually entered traffic record is compared with the rule list. The first matching rule decides whether the traffic is allowed or blocked. If no rule matches, the tool applies a default deny policy.",
    )
    add_heading(doc, "8.1 Data Flow", 2)
    add_numbers(
        doc,
        [
            "Administrator logs in using the GUI.",
            "Administrator creates filtering rules.",
            "Traffic is generated automatically or entered manually.",
            "The filtering engine compares traffic details with available rules.",
            "The result is displayed as allowed or blocked.",
            "The activity is stored in logs and can be exported as a CSV report.",
        ],
    )

    add_heading(doc, "9. Modules Description", 1)
    add_table(
        doc,
        ["Module", "Description"],
        [
            ["User Login", "Authenticates the administrator before allowing access to firewall controls."],
            ["Rule Creation", "Allows creation of rules using action, direction, IP/CIDR, port/range, and protocol."],
            ["Traffic Filtering", "Compares each traffic record against stored rules and applies allow or block decisions."],
            ["Activity Logging", "Stores filtering results with time, direction, IP address, port, protocol, action, and matched rule."],
            ["Report Generation", "Exports recorded traffic logs to a CSV file for review or submission."],
        ],
        [1.7, 4.8],
    )

    add_heading(doc, "10. Algorithm", 1)
    add_numbers(
        doc,
        [
            "Start the application.",
            "Display the login screen and validate administrator credentials.",
            "Load default firewall rules.",
            "Accept new rules from the user and validate IP address and port input.",
            "Generate or accept a traffic record containing direction, IP address, port, and protocol.",
            "Compare the traffic record with each firewall rule in order.",
            "If a rule matches, apply the rule action and stop further checking.",
            "If no rule matches, block the traffic using the default deny policy.",
            "Display the result in the traffic monitoring table.",
            "Update activity counters and store the log record.",
            "Export logs when the user requests a report.",
        ],
    )

    add_heading(doc, "11. Implementation Overview", 1)
    paragraph(
        doc,
        "The implementation uses a Rule data structure to store each firewall rule. Every rule contains an ID, action, direction, IP pattern, port pattern, protocol, and description. The matching function checks whether an incoming traffic record satisfies all rule conditions. IP matching supports exact IP addresses and CIDR networks such as 10.0.0.0/8. Port matching supports exact ports and ranges such as 1000-2000.",
    )
    paragraph(
        doc,
        "The GUI contains a login screen, a rule panel, a monitoring panel, and activity metrics. The monitoring section supports both automatic simulated traffic and manual traffic testing. The default policy is to block unmatched traffic, which reflects a security-focused firewall design.",
    )

    add_heading(doc, "12. Testing", 1)
    add_table(
        doc,
        ["Test Case", "Input", "Expected Result", "Status"],
        [
            ["Login with valid credentials", "admin / admin123", "Dashboard opens", "Pass"],
            ["Login with invalid credentials", "wrong username or password", "Error message appears", "Pass"],
            ["Block Telnet traffic", "TCP port 23", "Traffic is blocked", "Pass"],
            ["Allow web traffic", "TCP port 80 or 443", "Traffic is allowed", "Pass"],
            ["Block incoming MySQL", "Incoming TCP port 3306", "Traffic is blocked", "Pass"],
            ["Invalid rule input", "Incorrect IP or port", "Validation message appears", "Pass"],
            ["Export report", "Existing traffic logs", "CSV report is generated", "Pass"],
        ],
        [1.55, 1.75, 2.25, 0.95],
    )

    add_heading(doc, "13. Expected Outcome", 1)
    paragraph(
        doc,
        "The system simulates firewall operations by filtering network requests according to user-defined rules. It displays allowed and blocked traffic, keeps activity logs, and generates reports. The final outcome is an educational cybersecurity tool that helps students understand how firewall policies affect traffic flow.",
    )

    add_heading(doc, "14. Advantages and Limitations", 1)
    add_heading(doc, "14.1 Advantages", 2)
    add_bullets(
        doc,
        [
            "Simple graphical interface suitable for beginners.",
            "Demonstrates rule-based network filtering clearly.",
            "Uses only standard Python libraries.",
            "Supports IP, port, protocol, and direction-based filtering.",
            "Provides logs and report generation for analysis.",
        ],
    )
    add_heading(doc, "14.2 Limitations", 2)
    add_bullets(
        doc,
        [
            "It simulates traffic and does not capture real packets.",
            "It does not modify actual operating system firewall rules.",
            "User authentication is basic and intended only for demonstration.",
            "Database storage is not implemented in the current version.",
        ],
    )

    add_heading(doc, "15. Future Enhancements", 1)
    add_bullets(
        doc,
        [
            "Add MySQL or SQLite storage for users, rules, and logs.",
            "Add charts for allowed and blocked traffic analysis.",
            "Support importing and exporting firewall rule sets.",
            "Add role-based access for administrator and viewer accounts.",
            "Integrate real packet capture in a controlled lab environment.",
            "Generate PDF reports directly from the application.",
        ],
    )

    add_heading(doc, "16. Conclusion", 1)
    paragraph(
        doc,
        "The Firewall Simulation Tool successfully demonstrates the basic working principles of a firewall. It shows how rules can be created and applied to traffic records, how suspicious or unauthorized traffic can be blocked, and how activity logs can support later review. The project is suitable for cybersecurity students because it presents important network security concepts in a safe, understandable, and practical form.",
    )

    add_heading(doc, "17. Bibliography", 1)
    add_bullets(
        doc,
        [
            "Python Software Foundation. Python Standard Library Documentation.",
            "Tkinter Documentation for Python GUI Development.",
            "Basic networking and cybersecurity course materials.",
            "Introductory references on firewalls, ports, protocols, and access control policies.",
        ],
    )

    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build_report())
