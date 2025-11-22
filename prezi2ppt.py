#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
╔═══════════════════════════════════════════════════════════╗
║           PREZI → POWERPOINT CONVERTER v2.0               ║
╚═══════════════════════════════════════════════════════════╝
"""

import requests, re, os, json, time, sys, io, argparse
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

# ══════════════════════════════════════════════════════════
# CONFIG
# ══════════════════════════════════════════════════════════

class Color:
    CYAN = '\033[96m'
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    RED = '\033[91m'
    BOLD = '\033[1m'
    END = '\033[0m'

def log(msg, level='info'):
    icons = {
        'info': f'{Color.CYAN}[•]{Color.END}',
        'success': f'{Color.GREEN}[✓]{Color.END}',
        'error': f'{Color.RED}[✗]{Color.END}',
        'wait': f'{Color.YELLOW}[⟳]{Color.END}'
    }
    print(f"{icons.get(level, '[•]')} {msg}")

def progress_bar(current, total):
    percent = 100 * (current / float(total))
    filled = int(40 * current // total)
    bar = '█' * filled + '░' * (40 - filled)
    sys.stdout.write(f'\r{Color.GREEN}Converting |{bar}| {percent:.1f}% {current}/{total}{Color.END}')
    sys.stdout.flush()

def print_header():
    print(f"""{Color.CYAN}{Color.BOLD}
╔═══════════════════════════════════════════════════════════╗
║  ██████╗ ██████╗ ███████╗███████╗██╗    ██████╗ ██████╗   ║
║  ██╔══██╗██╔══██╗██╔════╝╚══███╔╝██║    ╚════██╗██╔══██╗  ║
║  ██████╔╝██████╔╝█████╗    ███╔╝ ██║     █████╔╝██████╔╝  ║
║  ██╔═══╝ ██╔══██╗██╔══╝   ███╔╝  ██║    ██╔═══╝ ██╔═══╝   ║
║  ██║     ██║  ██║███████╗███████╗██║    ███████╗██║       ║
║  ╚═╝     ╚═╝  ╚═╝╚══════╝╚══════╝╚═╝    ╚══════╝╚═╝       ║
╚═══════════════════════════════════════════════════════════╝
{Color.END}""")

# ══════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════

def convert_prezi(prezi_id, save_json=False):
    api_url = f"https://prezi.com/api/v2/storyboard/{prezi_id}/"
    log("Connecting to Prezi API...")
    
    # Wait for Prezi to finish rendering
    for attempt in range(30):
        response = requests.get(api_url, timeout=60).json()
        
        if response.get('status') == 'wait':
            log(f"Rendering... ({response.get('progress', 'processing')})", 'wait')
            time.sleep(10)
            continue
        
        if 'steps' in response:
            data = response
            break
        
        time.sleep(5)
    else:
        log("API timeout or invalid response", 'error')
        return False
    
    # Create output directory
    os.makedirs("./presentations", exist_ok=True)
    
    total_slides = len(data['steps'])
    log(f"Found {Color.BOLD}{total_slides}{Color.END} slides", 'success')
    
    # Create PowerPoint presentation
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    print()
    for i, frame in enumerate(data['steps'], 1):
        progress_bar(i, total_slides)
        
        # Download slide image
        img_data = requests.get(frame['images'][0]['url']).content
        img = Image.open(io.BytesIO(img_data))
        
        # Save temporary image
        temp_path = f"temp_{i}.png"
        img.save(temp_path)
        
        # Create slide with black background
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        
        background = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 
            0, 0, 
            prs.slide_width, 
            prs.slide_height
        )
        background.fill.solid()
        background.fill.fore_color.rgb = RGBColor(0, 0, 0)
        background.line.fill.background()
        
        # Move background to back
        slide.shapes._spTree.remove(background._element)
        slide.shapes._spTree.insert(2, background._element)
        
        # Calculate image size to fill slide
        width_ratio = prs.slide_width / img.width
        height_ratio = prs.slide_height / img.height
        scale_ratio = max(width_ratio, height_ratio)
        
        new_width = int(img.width * scale_ratio)
        new_height = int(img.height * scale_ratio)
        
        # Center image on slide
        left = (prs.slide_width - new_width) / 2
        top = (prs.slide_height - new_height) / 2
        
        slide.shapes.add_picture(temp_path, left, top, new_width, new_height)
        os.remove(temp_path)
    
    # Save PowerPoint file
    output_path = f'presentations/{prezi_id}.pptx'
    prs.save(output_path)
    
    print(f"\n{Color.CYAN}{'═' * 63}{Color.END}")
    log(f"Saved {Color.BOLD}{output_path}{Color.END}", 'success')
    
    # Save JSON metadata if requested
    if save_json:
        json_path = f'presentations/{prezi_id}.json'
        with open(json_path, 'w') as f:
            json.dump(data, f, indent=2)
        log(f"Metadata saved to {json_path}", 'success')
    
    print(f"{Color.CYAN}{'═' * 63}{Color.END}\n")
    return True

# ══════════════════════════════════════════════════════════
# EXEC
# ══════════════════════════════════════════════════════════

if __name__ == "__main__":
    print_header()
    
    # Parse arguments
    parser = argparse.ArgumentParser(description='PREZI2PP')
    parser.add_argument('url', help='Prezi URL')
    parser.add_argument('--json', '-j', dest='save_json', action='store_true', help='Save JSON metadata')
    args = parser.parse_args()
    
    # Extract Prezi ID from URL
    prezi_id = re.findall(r'([a-z0-9_-]{12,})', args.url, re.I)
    
    if not prezi_id or "prezi.com/" not in args.url:
        log("Invalid Prezi URL", 'error')
        sys.exit(1)
    
    # Run conversion
    try:
        success = convert_prezi(prezi_id[0], args.save_json)
        sys.exit(0 if success else 1)
    except Exception as e:
        log(f"Error: {str(e)}", 'error')
        sys.exit(1)
