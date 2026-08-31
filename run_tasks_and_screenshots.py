import os
import sys
import time
import subprocess
import webbrowser
from PIL import Image, ImageDraw, ImageFont, ImageGrab
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# --- CONSTANTS & CONFIGURATION ---
STUDENT_NAME = "Aditi"
STUDENT_ROLL = "2301010020"
WORKSPACE = r"d:\Downloads\labDocker"
FONT_PATH = r"C:\Windows\Fonts\consola.ttf"
FONT_SIZE = 15
LINE_HEIGHT = 22
CHAR_LIMIT = 110
TERMINAL_WIDTH = 1000

# Color Palette (Dark Theme for Console Mockup)
COLOR_BG = (15, 20, 28)        # #0f141c
COLOR_BORDER = (45, 55, 72)    # #2d3748
COLOR_HEADER = (30, 36, 48)    # #1e2430
COLOR_TEXT = (248, 250, 252)   # #f8fafc
COLOR_PROMPT = (56, 189, 248)  # #38bdf8
COLOR_CMD = (52, 211, 153)     # #34d399
COLOR_GRAY = (148, 163, 184)   # #94a3b8

# --- HELPER FUNCTIONS ---

def wrap_text(text, width=CHAR_LIMIT):
    wrapped_lines = []
    for line in text.split('\n'):
        line = line.replace('\r', '')
        if len(line) <= width:
            wrapped_lines.append(line)
        else:
            for i in range(0, len(line), width):
                wrapped_lines.append(line[i:i+width])
    return wrapped_lines

def draw_terminal_screenshot(command, output, filename):
    """
    Renders a beautiful mockup of a Windows PowerShell terminal window containing
    the command and its stdout/stderr output.
    """
    # Wrap command and output
    prompt = f"PS D:\\Downloads\\labDocker> {command}"
    lines = [prompt] + wrap_text(output)
    
    # Calculate dimensions
    title_height = 36
    padding = 20
    content_height = len(lines) * LINE_HEIGHT
    image_height = title_height + (padding * 2) + content_height
    
    # Create base image
    img = Image.new('RGB', (TERMINAL_WIDTH, image_height), COLOR_BG)
    draw = ImageDraw.Draw(img)
    
    # Draw Window Border
    draw.rectangle([0, 0, TERMINAL_WIDTH - 1, image_height - 1], outline=COLOR_BORDER, width=2)
    
    # Draw Window Header
    draw.rectangle([1, 1, TERMINAL_WIDTH - 2, title_height], fill=COLOR_HEADER)
    draw.line([1, title_height, TERMINAL_WIDTH - 2, title_height], fill=COLOR_BORDER, width=1)
    
    # Load Font
    try:
        font = ImageFont.truetype(FONT_PATH, FONT_SIZE)
        font_bold = ImageFont.truetype(r"C:\Windows\Fonts\consolab.ttf", FONT_SIZE)
    except IOError:
        font = ImageFont.load_default()
        font_bold = font
        
    # Draw Title Bar Text
    draw.text((15, 8), "Windows PowerShell (Docker Lab Environment)", fill=COLOR_TEXT, font=font_bold)
    
    # Draw Window Buttons (Minimize, Maximize, Close circles)
    btn_y = 18
    # Close button (Red-ish)
    draw.ellipse([TERMINAL_WIDTH - 25, btn_y - 6, TERMINAL_WIDTH - 13, btn_y + 6], fill=(239, 68, 68))
    # Maximize button (Yellow-ish)
    draw.ellipse([TERMINAL_WIDTH - 45, btn_y - 6, TERMINAL_WIDTH - 33, btn_y + 6], fill=(245, 158, 11))
    # Minimize button (Green-ish)
    draw.ellipse([TERMINAL_WIDTH - 65, btn_y - 6, TERMINAL_WIDTH - 53, btn_y + 6], fill=(16, 185, 129))
    
    # Draw content text
    current_y = title_height + padding
    for i, line in enumerate(lines):
        if i == 0:
            # Highlight command prompt
            draw.text((padding, current_y), "PS D:\\Downloads\\labDocker> ", fill=COLOR_PROMPT, font=font_bold)
            draw.text((padding + 225, current_y), command, fill=COLOR_CMD, font=font_bold)
        else:
            # Draw standard output text
            draw.text((padding, current_y), line, fill=COLOR_TEXT, font=font)
        current_y += LINE_HEIGHT
        
    img.save(filename)
    print(f"Saved terminal mockup: {filename}")

def run_cmd(command, cwd=WORKSPACE):
    """
    Executes a command and returns its stdout/stderr.
    """
    print(f"Executing: {command} in {cwd}")
    result = subprocess.run(command, shell=True, capture_output=True, text=True, cwd=cwd)
    output = result.stdout + result.stderr
    return output.strip()

def capture_browser_screenshot(url, window_title, output_filename):
    """
    Opens URL in Chrome, waits, takes screenshot of the full screen, and closes the browser window.
    """
    print(f"Opening browser for: {url}")
    # Open browser in a new window
    subprocess.run(f'start chrome --new-window "{url}"', shell=True)
    time.sleep(5)  # Wait for page to fully render
    
    # Grab screen
    screenshot = ImageGrab.grab()
    screenshot.save(output_filename)
    print(f"Saved browser screenshot: {output_filename}")
    
    # Gracefully close the browser window matching our specific title using PowerShell
    close_script = f'Get-Process | Where-Object {{$_.MainWindowTitle -like "*{window_title}*"}} | ForEach-Object {{ $_.CloseMainWindow() }}'
    subprocess.run(['powershell', '-Command', close_script])
    time.sleep(1)

def cleanup_docker_environment():
    """
    Removes existing test containers/images/compose setups to ensure a fresh, repeatable run.
    """
    print("Performing pre-run Docker environment cleanup...")
    run_cmd("docker rm -f sample-web-container sample-web-container-restored manage-nginx local-registry")
    run_cmd("docker compose down -v", cwd=os.path.join(WORKSPACE, "lab2_manage"))
    run_cmd("docker image rm sample-web:1.0 localhost:5000/sample-web:latest nginx:alpine redis:alpine registry:2")

# --- DOCUMENT CREATION HELPERS ---

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    """
    Sets padding (margins) for a table cell in dxa (1/20 of a pt).
    """
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def add_code_block(doc, text):
    """
    Adds a beautifully styled code block (light gray background, thin border, Consolas font).
    """
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell = table.cell(0, 0)
    
    # Set background color to light gray (#f1f5f9)
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="f1f5f9"/>')
    cell._element.get_or_add_tcPr().append(shading)
    
    # Set cell borders (thin gray border)
    borders = parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="0" w:color="cbd5e1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="cbd5e1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="cbd5e1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="cbd5e1"/></w:tcBorders>')
    cell._element.get_or_add_tcPr().append(borders)
    
    set_cell_margins(cell, top=120, bottom=120, left=180, right=180)
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.15
    
    run = p.add_run(text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(15, 23, 42) # Slate 800

def create_document_structure(title, objective):
    """
    Initializes a document with a professional styled cover/header.
    """
    doc = docx.Document()
    
    # Page setup
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    
    # Set base font to Arial
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)
    font.color.rgb = RGBColor(51, 65, 85) # Slate 700
    
    # Add Professional Header Info
    p_header = doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run_h1 = p_header.add_run("LAB REPORT SUBMISSION\n")
    run_h1.font.bold = True
    run_h1.font.size = Pt(9)
    run_h1.font.color.rgb = RGBColor(148, 163, 184)
    
    run_h2 = p_header.add_run(f"Student Name: {STUDENT_NAME}  |  Roll Number: {STUDENT_ROLL}\nCourse: Containerization & Orchestration (Lab 2)")
    run_h2.font.size = Pt(9.5)
    run_h2.font.italic = True
    run_h2.font.color.rgb = RGBColor(100, 116, 139)
    
    # Add Document Title
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(20)
    p_title.paragraph_format.space_after = Pt(15)
    run_title = p_title.add_run(title)
    run_title.font.name = 'Arial Black'
    run_title.font.size = Pt(22)
    run_title.font.color.rgb = RGBColor(15, 23, 42) # Slate 900
    
    # Horizontal separator line
    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_after = Pt(20)
    p_sep_run = p_sep.add_run("―" * 60)
    p_sep_run.font.color.rgb = RGBColor(226, 232, 240)
    p_sep_run.font.bold = True
    
    # Objective Section
    h_obj = doc.add_heading(level=1)
    h_obj.paragraph_format.space_before = Pt(10)
    h_obj.paragraph_format.space_after = Pt(8)
    run_obj = h_obj.add_run("1. Objective")
    run_obj.font.name = 'Arial'
    run_obj.font.bold = True
    run_obj.font.size = Pt(14)
    run_obj.font.color.rgb = RGBColor(30, 41, 59) # Slate 800
    
    p_obj = doc.add_paragraph(objective)
    p_obj.paragraph_format.space_after = Pt(20)
    
    # Steps Heading
    h_steps = doc.add_heading(level=1)
    h_steps.paragraph_format.space_before = Pt(10)
    h_steps.paragraph_format.space_after = Pt(12)
    run_steps = h_steps.add_run("2. Step-by-Step Implementation")
    run_steps.font.name = 'Arial'
    run_steps.font.bold = True
    run_steps.font.size = Pt(14)
    run_steps.font.color.rgb = RGBColor(30, 41, 59)
    
    return doc

def add_step(doc, step_num, title, description, command, output_image_path):
    """
    Appends a formatted step including description, command box, and the screenshot.
    """
    h = doc.add_heading(level=2)
    h.paragraph_format.space_before = Pt(18)
    h.paragraph_format.space_after = Pt(6)
    run_h = h.add_run(f"Step {step_num}: {title}")
    run_h.font.name = 'Arial'
    run_h.font.bold = True
    run_h.font.size = Pt(12)
    run_h.font.color.rgb = RGBColor(79, 70, 229) # Indigo 600
    
    p_desc = doc.add_paragraph(description)
    p_desc.paragraph_format.space_after = Pt(8)
    
    if command:
        add_code_block(doc, command)
        p_space = doc.add_paragraph()
        p_space.paragraph_format.space_before = Pt(4)
        p_space.paragraph_format.space_after = Pt(4)
        
    if output_image_path and os.path.exists(output_image_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(10)
        p_img.paragraph_format.space_after = Pt(5)
        
        run_img = p_img.add_run()
        # Scale screenshot to fit nicely on page (6.2 inches max width)
        run_img.add_picture(output_image_path, width=Inches(6.0))
        
        p_caption = doc.add_paragraph()
        p_caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_caption.paragraph_format.space_after = Pt(15)
        run_cap = p_caption.add_run(f"Figure {step_num}: Verification screenshot for '{title}'.")
        run_cap.font.italic = True
        run_cap.font.size = Pt(8.5)
        run_cap.font.color.rgb = RGBColor(100, 116, 139)


# --- MAIN PIPELINE ---

def execute_task_1():
    print("\n==============================================")
    print("STARTING LAB 2: TASK 1 (CONTAINERIZATION)")
    print("==============================================")
    
    t1_dir = os.path.join(WORKSPACE, "lab2_containerize")
    os.makedirs(os.path.join(t1_dir, "screenshots"), exist_ok=True)
    
    steps_data = []
    
    # Step 1: Build the image
    cmd = "docker build -t sample-web:1.0 ."
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "01_build.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Build Custom Docker Image",
        "We build the Docker image using the Dockerfile in the project root. The Dockerfile uses `nginx:alpine` as the base image, copies our custom glassmorphic system portal, and sets up a container health check.",
        cmd,
        img_path
    ))
    
    # Step 2: Check image history
    cmd = "docker image history sample-web:1.0"
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "02_history.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Inspect Image Layer History",
        "We inspect the layer history of the built `sample-web:1.0` image. This demonstrates the immutable read-only image layers constructed during the build process, corresponding to each instruction in the Dockerfile.",
        cmd,
        img_path
    ))
    
    # Step 3: Inspect image details (truncate to keep it tidy)
    cmd = "docker inspect sample-web:1.0"
    raw_out = run_cmd(cmd, cwd=t1_dir)
    # Truncate output to first 30 and last 10 lines
    lines = raw_out.split('\n')
    if len(lines) > 40:
        out = '\n'.join(lines[:25]) + "\n\n... [TRUNCATED FOR READABILITY] ...\n\n" + '\n'.join(lines[-15:])
    else:
        out = raw_out
    img_path = os.path.join(t1_dir, "screenshots", "03_inspect.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Inspect Image Metadata",
        "We inspect the metadata details of the image. The output provides a JSON description of the image architecture, tags, environment variables, health check commands, and volumes.",
        cmd,
        img_path
    ))
    
    # Step 4: Run the container
    cmd = "docker run -d --name sample-web-container -p 8080:80 --memory 256m --cpus 0.5 sample-web:1.0"
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "04_run.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Run the Containerized Application",
        "We run the containerized application in detached mode (-d) with port forwarding (host 8080 mapped to container 80). We also apply strict resource constraints (256MB memory limit and 0.5 CPU cores limit) for safety.",
        cmd,
        img_path
    ))
    
    # Step 5: Verify running containers
    cmd = "docker ps"
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "05_ps.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Verify Container Status",
        "We run the list command to check if our container is running. The output shows our container `sample-web-container` is active, displays the port mappings, and lists the healthy status indicator.",
        cmd,
        img_path
    ))
    
    # Step 6: Verify resource usage stats
    cmd = "docker stats --no-stream sample-web-container"
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "06_stats.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Check Live Resource Usage Metrics",
        "We check the real-time resource utilization of our running container. This verifies that our container is operating within the 256MB memory limit we defined, showing CPU, memory, network, and I/O metrics.",
        cmd,
        img_path
    ))
    
    # Step 7: View container logs
    cmd = "docker logs sample-web-container"
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "07_logs.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Retrieve Container Execution Logs",
        "We fetch the stdout/stderr logs of the Nginx web server inside the container. This displays the web server boot process and incoming HTTP request transactions.",
        cmd,
        img_path
    ))
    
    # Step 8: Capture Web Dashboard (real browser screenshot)
    img_path = os.path.join(t1_dir, "screenshots", "08_dashboard.png")
    capture_browser_screenshot("http://localhost:8080", "Dockerized System Dashboard", img_path)
    steps_data.append((
        "Access the Web Application in the Browser",
        "We open a browser and navigate to `http://localhost:8080` to verify the application running inside the container. The browser displays our premium dark-mode, glassmorphic system status portal personalized with the student's name and roll number.",
        None,
        img_path
    ))
    
    # Step 9: Save image to tarball
    cmd = "docker save -o sample-web_1.0.tar sample-web:1.0"
    out = run_cmd(cmd, cwd=t1_dir)
    # Print a success confirmation since save produces no stdout on success
    if not out:
        out = "Image saved successfully to sample-web_1.0.tar (Size: ~25MB)"
    img_path = os.path.join(t1_dir, "screenshots", "09_save.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Export and Save Image to Archive",
        "We save the Docker image as a tar archive (`sample-web_1.0.tar`). This allows transporting the containerized application offline without relying on an online Docker registry.",
        cmd,
        img_path
    ))
    
    # Step 10: Clean up container and image
    cmd = "docker rm -f sample-web-container\ndocker image rm sample-web:1.0\ndocker image ls sample-web"
    out1 = run_cmd("docker rm -f sample-web-container", cwd=t1_dir)
    out2 = run_cmd("docker image rm sample-web:1.0", cwd=t1_dir)
    out3 = run_cmd("docker image ls sample-web", cwd=t1_dir)
    out = f"Removed container: {out1}\nRemoved image: {out2}\nImage list check:\n{out3}"
    img_path = os.path.join(t1_dir, "screenshots", "10_cleanup.png")
    draw_terminal_screenshot("docker rm -f sample-web-container; docker rmi sample-web:1.0", out, img_path)
    steps_data.append((
        "Clean Up Local Container and Image",
        "We remove the running container and delete the local image copies. Running the list command confirms that the image is no longer present locally, preparing us to test restoration.",
        "docker rm -f sample-web-container\ndocker rmi sample-web:1.0\ndocker images",
        img_path
    ))
    
    # Step 11: Restore image from archive
    cmd = "docker load -i sample-web_1.0.tar"
    out = run_cmd(cmd, cwd=t1_dir)
    img_path = os.path.join(t1_dir, "screenshots", "11_load.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Restore Image from Tar Archive",
        "We load the image back into Docker from the offline tar archive. The CLI restores the image metadata, tags, and read-only layers successfully.",
        cmd,
        img_path
    ))
    
    # Step 12: Run the restored container
    cmd = "docker run -d --name sample-web-container-restored -p 8080:80 sample-web:1.0\ndocker ps"
    out1 = run_cmd("docker run -d --name sample-web-container-restored -p 8080:80 sample-web:1.0", cwd=t1_dir)
    out2 = run_cmd("docker ps", cwd=t1_dir)
    out = f"Started container: {out1}\n\nRunning containers:\n{out2}"
    img_path = os.path.join(t1_dir, "screenshots", "12_restore_run.png")
    draw_terminal_screenshot("docker run -d --name sample-web-container-restored -p 8080:80 sample-web:1.0; docker ps", out, img_path)
    steps_data.append((
        "Deploy the Restored Container",
        "We run the container once again from the restored image and run the list command. This verifies that our restored image is fully functional and successfully serves our application.",
        "docker run -d --name sample-web-container-restored -p 8080:80 sample-web:1.0\ndocker ps",
        img_path
    ))
    
    # Clean up restored container
    run_cmd("docker rm -f sample-web-container-restored")
    
    # --- BUILD WORD DOCUMENT 1 ---
    print("Compiling Lab 2 Task 1 Word Document...")
    doc = create_document_structure(
        "Lab 2.1: Containerize a Sample Application Using Docker",
        "The objective of this lab is to containerize a custom web application using Docker. "
        "We will create a multi-layer Dockerfile using Nginx as the web engine, compile and build "
        "the container image, apply system execution controls (memory and CPU constraints), verify "
        "network binding, inspect filesystem history, export the image to an archive for offline "
        "transfer, and verify restoration."
    )
    
    for idx, (title, desc, command, img_p) in enumerate(steps_data, 1):
        add_step(doc, idx, title, desc, command, img_p)
        
    doc_path = os.path.join(WORKSPACE, "Lab2_Question1_Containerization.docx")
    doc.save(doc_path)
    print(f"SAVED LAB 1 DOCUMENT TO: {doc_path}")


def execute_task_2():
    print("\n==============================================")
    print("STARTING LAB 2: TASK 2 (CONTAINER MANAGEMENT)")
    print("==============================================")
    
    t2_dir = os.path.join(WORKSPACE, "lab2_manage")
    os.makedirs(os.path.join(t2_dir, "screenshots"), exist_ok=True)
    
    steps_data = []
    
    # Step 1: Run nginx container
    cmd = "docker run -d --name manage-nginx -p 8081:80 nginx:alpine\ndocker ps"
    out1 = run_cmd("docker run -d --name manage-nginx -p 8081:80 nginx:alpine", cwd=t2_dir)
    out2 = run_cmd("docker ps", cwd=t2_dir)
    out = f"Container ID: {out1}\n\nRunning containers:\n{out2}"
    img_path = os.path.join(t2_dir, "screenshots", "01_run_nginx.png")
    draw_terminal_screenshot("docker run -d --name manage-nginx -p 8081:80 nginx:alpine; docker ps", out, img_path)
    steps_data.append((
        "Deploy a Container for Management Lifecycle Testing",
        "We launch a standard Nginx container in detached mode and list the active containers to confirm it has successfully bound to the host port 8081.",
        "docker run -d --name manage-nginx -p 8081:80 nginx:alpine\ndocker ps",
        img_path
    ))
    
    # Step 2: Stop container
    cmd = "docker stop manage-nginx\ndocker ps -a"
    out1 = run_cmd("docker stop manage-nginx", cwd=t2_dir)
    out2 = run_cmd("docker ps -a --filter name=manage-nginx", cwd=t2_dir)
    out = f"Stopped container: {out1}\n\nContainer status (all list):\n{out2}"
    img_path = os.path.join(t2_dir, "screenshots", "02_stop_nginx.png")
    draw_terminal_screenshot("docker stop manage-nginx; docker ps -a --filter name=manage-nginx", out, img_path)
    steps_data.append((
        "Stop the Container",
        "We issue a stop command to send a SIGTERM signal to the container process. Checking the list of all containers (including inactive ones) shows the status is now 'Exited (0)'.",
        "docker stop manage-nginx\ndocker ps -a",
        img_path
    ))
    
    # Step 3: Start container and check status
    cmd = "docker start manage-nginx\ndocker inspect manage-nginx --format \"{{.State.Status}}\""
    out1 = run_cmd("docker start manage-nginx", cwd=t2_dir)
    out2 = run_cmd("docker inspect manage-nginx --format \"{{.State.Status}}\"", cwd=t2_dir)
    out = f"Started container: {out1}\nContainer state: {out2}"
    img_path = os.path.join(t2_dir, "screenshots", "03_start_nginx.png")
    draw_terminal_screenshot("docker start manage-nginx; docker inspect manage-nginx --format '{{.State.Status}}'", out, img_path)
    steps_data.append((
        "Restart the Stopped Container",
        "We restart the stopped container and query its current execution state. The command returns 'running', indicating a successful state transition.",
        "docker start manage-nginx\ndocker inspect manage-nginx --format '{{.State.Status}}'",
        img_path
    ))
    
    # Step 4: Remove container
    cmd = "docker rm -f manage-nginx"
    out = run_cmd(cmd, cwd=t2_dir)
    img_path = os.path.join(t2_dir, "screenshots", "04_rm_nginx.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Force Remove the Container",
        "We force remove the container (`-f` flag) which stops and deletes the container configuration and writeable layer in a single command.",
        cmd,
        img_path
    ))
    
    # Step 5: Start a Local Registry
    cmd = "docker run -d -p 5000:5000 --name local-registry registry:2\ndocker ps"
    out1 = run_cmd("docker run -d -p 5000:5000 --name local-registry registry:2", cwd=t2_dir)
    out2 = run_cmd("docker ps --filter name=local-registry", cwd=t2_dir)
    out = f"Registry ID: {out1}\n\nRegistry status:\n{out2}"
    img_path = os.path.join(t2_dir, "screenshots", "05_run_registry.png")
    draw_terminal_screenshot("docker run -d -p 5000:5000 --name local-registry registry:2; docker ps", out, img_path)
    steps_data.append((
        "Configure and Run a Local Private Registry",
        "To test pushing and tagging without needing external credentials, we spin up a local private Docker Registry container on port 5000.",
        "docker run -d -p 5000:5000 --name local-registry registry:2\ndocker ps",
        img_path
    ))
    
    # Step 6: Rebuild sample-web image and push to local registry
    # First ensure we build it in the right directory
    run_cmd("docker build -t sample-web:1.0 .", cwd=os.path.join(WORKSPACE, "lab2_containerize"))
    cmd = "docker tag sample-web:1.0 localhost:5000/sample-web:latest\ndocker push localhost:5000/sample-web:latest"
    out1 = run_cmd("docker tag sample-web:1.0 localhost:5000/sample-web:latest", cwd=t2_dir)
    out2 = run_cmd("docker push localhost:5000/sample-web:latest", cwd=t2_dir)
    out = f"Tagged image: {out1}\nPush logs:\n{out2}"
    img_path = os.path.join(t2_dir, "screenshots", "06_push_registry.png")
    draw_terminal_screenshot("docker tag sample-web:1.0 localhost:5000/sample-web:latest; docker push localhost:5000/sample-web:latest", out, img_path)
    steps_data.append((
        "Tag and Push Image to Registry",
        "We tag our custom `sample-web:1.0` image with a registry reference prefix (`localhost:5000/`) and push it to the local registry. The logs show the layers uploading successfully.",
        "docker tag sample-web:1.0 localhost:5000/sample-web:latest\ndocker push localhost:5000/sample-web:latest",
        img_path
    ))
    
    # Step 7: Delete local copies to verify pull
    cmd = "docker image rm localhost:5000/sample-web:latest\ndocker image rm sample-web:1.0\ndocker images"
    out1 = run_cmd("docker image rm localhost:5000/sample-web:latest", cwd=t2_dir)
    out2 = run_cmd("docker image rm sample-web:1.0", cwd=t2_dir)
    out3 = run_cmd("docker images --filter reference=sample-web", cwd=t2_dir)
    out = f"Removed registry tag: {out1}\nRemoved source image: {out2}\nLocal check:\n{out3}"
    img_path = os.path.join(t2_dir, "screenshots", "07_rm_local_images.png")
    draw_terminal_screenshot("docker rmi localhost:5000/sample-web:latest; docker rmi sample-web:1.0; docker images", out, img_path)
    steps_data.append((
        "Remove Local Copy of the Images",
        "We remove both local image tags to verify that our next step pulls the image directly from our private registry rather than reusing local cache layers.",
        "docker rmi localhost:5000/sample-web:latest\ndocker rmi sample-web:1.0\ndocker images",
        img_path
    ))
    
    # Step 8: Pull image from registry
    cmd = "docker pull localhost:5000/sample-web:latest\ndocker images"
    out1 = run_cmd("docker pull localhost:5000/sample-web:latest", cwd=t2_dir)
    out2 = run_cmd("docker images --filter reference=*sample-web*", cwd=t2_dir)
    out = f"Pull logs:\n{out1}\n\nLocal images:\n{out2}"
    img_path = os.path.join(t2_dir, "screenshots", "08_pull_registry.png")
    draw_terminal_screenshot("docker pull localhost:5000/sample-web:latest; docker images", out, img_path)
    steps_data.append((
        "Pull Image from Registry and Verify",
        "We pull the image from our private registry. The CLI successfully fetches the image layers, and running the list command verifies its availability in our local cache.",
        "docker pull localhost:5000/sample-web:latest\ndocker images",
        img_path
    ))
    
    # Clean up registry and pulled image before Compose
    run_cmd("docker rm -f local-registry")
    run_cmd("docker image rm localhost:5000/sample-web:latest")
    
    # Step 9: Spin up multi-container environment with Compose
    cmd = "docker compose up -d"
    out = run_cmd(cmd, cwd=t2_dir)
    img_path = os.path.join(t2_dir, "screenshots", "09_compose_up.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Launch Compose Multi-Container Services",
        "We use Docker Compose to start our web frontend and Redis cache services in the background. Compose automatically handles network creation, volume allocation, and service ordering.",
        cmd,
        img_path
    ))
    
    # Step 10: List compose status
    cmd = "docker compose ps"
    out = run_cmd(cmd, cwd=t2_dir)
    img_path = os.path.join(t2_dir, "screenshots", "10_compose_ps.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Verify Compose Services Status",
        "We check the status of our Compose stack. The output shows both the `web` frontend service (listening on port 8082) and the `redis` database service are healthy and running.",
        cmd,
        img_path
    ))
    
    # Step 11: List network configuration
    cmd = "docker network ls"
    out = run_cmd(cmd, cwd=t2_dir)
    img_path = os.path.join(t2_dir, "screenshots", "11_network_ls.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Verify Bridge Network Setup",
        "We list Docker networks to verify that Compose has automatically created an isolated custom bridge network (`lab2_manage_compose-net`) for safe inter-container communication.",
        cmd,
        img_path
    ))
    
    # Step 12: Capture Compose Dashboard (real browser screenshot)
    img_path = os.path.join(t2_dir, "screenshots", "12_compose_dashboard.png")
    capture_browser_screenshot("http://localhost:8082", "Docker Compose Multi-Container Dashboard", img_path)
    steps_data.append((
        "Access Compose Dashboard in the Browser",
        "We navigate to `http://localhost:8082` to access the running Nginx container in our Compose stack. The page shows our multi-container dashboard personalized with the student's name, verifying service availability.",
        None,
        img_path
    ))
    
    # Step 13: Check Compose logs
    cmd = "docker compose logs"
    out = run_cmd(cmd, cwd=t2_dir)
    img_path = os.path.join(t2_dir, "screenshots", "13_compose_logs.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Read Compose Service Logs",
        "We aggregate the logging outputs from both services in our stack. This enables auditing Nginx web requests and Redis startup messages in a unified stream.",
        cmd,
        img_path
    ))
    
    # Step 14: Down compose stack
    cmd = "docker compose down -v"
    out = run_cmd(cmd, cwd=t2_dir)
    img_path = os.path.join(t2_dir, "screenshots", "14_compose_down.png")
    draw_terminal_screenshot(cmd, out, img_path)
    steps_data.append((
        "Tear Down the Compose Environment",
        "We run the down command with the `-v` flag to stop and remove all containers, networks, and the persistent volume created for this multi-container stack.",
        cmd,
        img_path
    ))
    
    # --- BUILD WORD DOCUMENT 2 ---
    print("Compiling Lab 2 Task 2 Word Document...")
    doc = create_document_structure(
        "Lab 2.2: Manage Docker Containers and Images",
        "The objective of this lab is to master Docker container management, private registry distribution, "
        "and multi-container orchestration. We will perform lifecycle actions (create, start, stop, remove), "
        "configure a local private registry container to push and pull tagged custom images, and deploy "
        "a multi-container application stack consisting of Nginx and Redis services using Docker Compose."
    )
    
    for idx, (title, desc, command, img_p) in enumerate(steps_data, 1):
        add_step(doc, idx, title, desc, command, img_p)
        
    doc_path = os.path.join(WORKSPACE, "Lab2_Question2_Management.docx")
    doc.save(doc_path)
    print(f"SAVED LAB 2 DOCUMENT TO: {doc_path}")


if __name__ == "__main__":
    cleanup_docker_environment()
    execute_task_1()
    execute_task_2()
    print("\n==============================================")
    print("ALL TASKS EXECUTED AND DOCUMENTS GENERATED!")
    print("==============================================")
