"""
PowerPoint Presenter Notes Generator
Sends slide screenshots to OpenRouter and adds AI-generated presenter notes

Usage:
    python add_notes.py presentation.pptx              # All slides
    python add_notes.py presentation.pptx 5-20         # Slides 5 to 20
    python add_notes.py presentation.pptx 1,3,5-10     # Specific slides and ranges

Output: Modifies the original file, saving after each slide (progress never lost)
"""

import sys
import os
import time
import tempfile
import shutil
import base64
import requests
from pptx import Presentation
from PIL import Image
from io import BytesIO

def load_config():
    """Load API key from config.env"""
    config = {}
    config_path = os.path.join(os.path.dirname(__file__), 'config.env')

    with open(config_path, 'r') as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith('#') and '=' in line:
                key, value = line.split('=', 1)
                config[key.strip()] = value.strip()

    return config

def load_prompt():
    """Load prompt template from prompt.txt"""
    prompt_path = os.path.join(os.path.dirname(__file__), 'prompt.txt')
    with open(prompt_path, 'r', encoding='utf-8') as f:
        return f.read()

def parse_slide_range(range_str, total_slides):
    """Parse slide range string like '1,3,5-10' into list of slide numbers (1-indexed)"""
    if not range_str:
        return list(range(1, total_slides + 1))

    slides = set()
    parts = range_str.replace(' ', '').split(',')

    for part in parts:
        if '-' in part:
            start, end = part.split('-', 1)
            start = int(start) if start else 1
            end = int(end) if end else total_slides
            slides.update(range(start, min(end, total_slides) + 1))
        else:
            num = int(part)
            if 1 <= num <= total_slides:
                slides.add(num)

    return sorted(slides)

def export_slides_as_images(pptx_path, output_dir):
    """Export all slides as PNG images using PowerPoint COM"""
    import win32com.client
    import pythoncom

    # Ensure absolute path
    pptx_path = os.path.abspath(pptx_path)
    output_dir = os.path.abspath(output_dir)

    pythoncom.CoInitialize()
    powerpoint = None
    presentation = None

    try:
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")

        # Open presentation
        presentation = powerpoint.Presentations.Open(pptx_path)

        # Export each slide as PNG
        for i, slide in enumerate(presentation.Slides, 1):
            img_path = os.path.join(output_dir, f"slide_{i}.png")
            slide.Export(img_path, "PNG", 1920, 1080)

    finally:
        # Clean up gracefully, ignore errors
        try:
            if presentation:
                presentation.Close()
        except:
            pass
        try:
            if powerpoint:
                powerpoint.Quit()
        except:
            pass
        pythoncom.CoUninitialize()

def image_to_base64(image_path):
    """Convert image to base64 string, resizing if needed"""
    img = Image.open(image_path)

    # Resize to reduce token usage (max 1024px on longest side)
    max_size = 1024
    if max(img.size) > max_size:
        ratio = max_size / max(img.size)
        new_size = (int(img.size[0] * ratio), int(img.size[1] * ratio))
        img = img.resize(new_size, Image.Resampling.LANCZOS)

    # Convert to base64
    buffer = BytesIO()
    img.save(buffer, format="PNG")
    return base64.b64encode(buffer.getvalue()).decode('utf-8')

def generate_notes(api_key, prompt_template, image_path, max_retries=3):
    """Generate presenter notes from slide screenshot using OpenRouter"""

    image_base64 = image_to_base64(image_path)

    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }

    payload = {
        "model": "google/gemini-2.0-flash-001",
        "messages": [
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": prompt_template
                    },
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/png;base64,{image_base64}"
                        }
                    }
                ]
            }
        ]
    }

    for attempt in range(max_retries):
        try:
            response = requests.post(
                "https://openrouter.ai/api/v1/chat/completions",
                headers=headers,
                json=payload,
                timeout=60
            )

            if response.status_code == 429:
                wait_time = 30 * (attempt + 1)
                print(f"Rate limited. Waiting {wait_time}s...", end=" ", flush=True)
                time.sleep(wait_time)
                continue

            response.raise_for_status()
            data = response.json()
            return data['choices'][0]['message']['content']

        except requests.exceptions.RequestException as e:
            if attempt < max_retries - 1:
                print(f"Retry {attempt + 1}...", end=" ", flush=True)
                time.sleep(5)
            else:
                raise e

    raise Exception("Max retries exceeded")

def add_notes_to_slide(slide, notes_text):
    """Add presenter notes to a slide"""
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = notes_text

def main():
    if len(sys.argv) < 2:
        print("Usage: python add_notes.py <presentation.pptx> [slide_range]")
        print("Examples:")
        print("  python add_notes.py slides.pptx           # All slides")
        print("  python add_notes.py slides.pptx 5-20      # Slides 5 to 20")
        print("  python add_notes.py slides.pptx 1,3,5-10  # Specific slides")
        sys.exit(1)

    input_file = sys.argv[1]
    range_arg = sys.argv[2] if len(sys.argv) > 2 else None

    if not os.path.exists(input_file):
        print(f"Error: File '{input_file}' not found")
        sys.exit(1)

    # Load configuration
    print("Loading configuration...")
    config = load_config()
    api_key = config.get('OPENROUTER_API_KEY', '')

    if not api_key or api_key == 'your_api_key_here':
        print("Error: Please set your OPENROUTER_API_KEY in config.env")
        print("Get a free key at: https://openrouter.ai/keys")
        sys.exit(1)

    # Load prompt
    prompt_template = load_prompt()

    # Load presentation to get slide count
    print(f"Loading presentation: {input_file}")
    prs = Presentation(input_file)
    total_slides = len(prs.slides)

    # Parse slide range
    slides_to_process = parse_slide_range(range_arg, total_slides)
    print(f"Total slides: {total_slides}")
    print(f"Processing slides: {slides_to_process[0]}-{slides_to_process[-1]} ({len(slides_to_process)} slides)\n")

    # Create temp directory for slide images
    temp_dir = tempfile.mkdtemp(prefix="pptx_slides_")

    try:
        # Export slides as images
        print("Exporting slides as images (this may take a moment)...")
        export_slides_as_images(input_file, temp_dir)
        print("Export complete.\n")

        # Process each slide
        for slide_num in slides_to_process:
            print(f"Slide {slide_num}/{total_slides}: ", end="", flush=True)

            slide = prs.slides[slide_num - 1]  # 0-indexed
            image_path = os.path.join(temp_dir, f"slide_{slide_num}.png")

            if not os.path.exists(image_path):
                print("Image not found, skipping")
                continue

            try:
                print("Generating notes...", end=" ", flush=True)
                notes = generate_notes(api_key, prompt_template, image_path)
                add_notes_to_slide(slide, notes)

                # Save after each slide to preserve progress
                prs.save(input_file)
                print("Saved!")

            except Exception as e:
                print(f"Error: {e}")
                add_notes_to_slide(slide, f"[Error generating notes: {e}]")
                prs.save(input_file)

            # Small delay between requests
            time.sleep(1)

    finally:
        # Cleanup temp directory
        shutil.rmtree(temp_dir, ignore_errors=True)

    print(f"\nDone! Notes added to: {input_file}")

if __name__ == "__main__":
    main()
