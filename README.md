# PPT Notes Maker

Automatically generate engaging presenter notes for PowerPoint slides using AI.

## What it does

- Takes a PowerPoint file as input
- Screenshots each slide and sends it to an AI model (via OpenRouter)
- Generates teacher-friendly presenter notes with hooks, key points, and engagement tips
- Adds the notes directly into the PowerPoint file

## Requirements

- Windows (uses PowerPoint COM automation)
- Microsoft PowerPoint installed
- Python 3.8+
- OpenRouter API key (free tier available)

## Setup

1. **Clone the repository**
   ```bash
   git clone https://github.com/Afzal632/PPT-Notes-maker.git
   cd PPT-Notes-maker
   ```

2. **Create virtual environment**
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   ```

3. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

4. **Get OpenRouter API key**
   - Go to https://openrouter.ai/keys
   - Sign up and create an API key (free credits included)

5. **Configure API key**
   - Copy `config.env.example` to `config.env`
   - Add your API key:
     ```
     OPENROUTER_API_KEY=your_api_key_here
     ```

## Usage

```bash
# Process all slides
python add_notes.py "presentation.pptx"

# Process specific range
python add_notes.py "presentation.pptx" 5-20

# Process specific slides
python add_notes.py "presentation.pptx" 1,3,5-10
```

## Customizing the Prompt

Edit `prompt.txt` to change how the AI generates notes. The default prompt creates notes with:
- Opening hooks to grab attention
- Key points with examples/analogies
- Engagement moments (questions, activities)
- Transition hints

## How it works

1. Opens PowerPoint via COM automation
2. Exports each slide as a PNG image
3. Sends each image to the AI model via OpenRouter API
4. Receives generated presenter notes
5. Adds notes to the slide's notes section
6. Saves after each slide (progress is never lost)

## Notes

- The script modifies the original PowerPoint file
- Make a backup if needed before running
- Progress is saved after each slide, so you can resume if interrupted
