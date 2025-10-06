# HTML to PowerPoint Presentation Converter

## Abstract

This presentation provides a comprehensive overview of Association Rule Mining, a fundamental technique in data mining and statistical learning. It begins by introducing the core concepts, including Affinity Analysis and Market Basket Analysis, using relatable examples to illustrate the principles. The material then delves into the formal definitions of key metrics such as Support, Confidence, Lift, and Conviction, complete with mathematical formulas and practical examples to solidify understanding. The presentation outlines the algorithmic approach to mining these rules, with a special focus on the widely-used Apriori algorithm. To bridge theory and practice, a significant portion is dedicated to demonstrating the implementation of association rule mining in Python, walking through the process step-by-step. The content is designed for learners and practitioners interested in uncovering hidden patterns and relationships within transactional datasets, providing both the theoretical foundation and the practical skills needed to apply these methods effectively.

---

## Technical Project Content

This project provides a complete solution for converting a web-based HTML presentation into a static PowerPoint (.pptx) file. The core of the project is a Python script that automates the process of capturing each HTML slide as an image and compiling these images into a presentation.

The project is structured into the following directories:

| Directory | Purpose |
| :--- | :--- |
| `html_files/` | Contains the source HTML files for the presentation. `index.html` acts as the main container. |
| `python_code/` | Holds the main Python script (`html_to_ppt.py`) and its dependencies (`requirements.txt`). |
| `snapshots/` | The output directory where screenshot images of each HTML slide are saved. |
| `powerpoint/` | The final output directory where the generated `presentation.pptx` file is stored. |

This structure separates the source files, the conversion logic, and the output artifacts, making the project easy to understand and manage.

---

## How to Use This Project

This project can be run on both Windows and Linux/macOS environments. The presentation can be viewed in two ways:

1.  **Browser-Based:** Open the `html_files/index.html` file in any modern web browser to view the interactive HTML presentation with navigation controls.
2.  **PowerPoint:** Run the Python script as described below to generate a `presentation.pptx` file, which can be viewed in Microsoft PowerPoint or other compatible software.

### Setup and Execution

Follow these steps to set up and run the conversion script.

**1. Download the Repository**

First, clone the repository to your local machine using Git.

```bash
# Replace with the actual repository URL
git clone https://github.com/your-username/html2ppt-project.git
cd html2ppt-project
```

**2. Create a Virtual Environment**

It is highly recommended to use a virtual environment to manage project dependencies. This keeps your global Python installation clean.

*   **Windows (PowerShell/CMD):**

    ```powershell
    # Create the virtual environment
    python -m venv .venv

    # Activate the virtual environment
    .\.venv\Scripts\Activate.ps1
    ```

*   **Linux / macOS (bash):**

    ```bash
    # Create the virtual environment
    python3 -m venv .venv

    # Activate the virtual environment
    source .venv/bin/activate
    ```

**3. Install Dependencies**

Install the required Python packages using pip.

```bash
pip install -r python_code/requirements.txt
```

**4. Run the Conversion Script**

The script requires two arguments: the path to the input folder (`html_files`) and the path to the main output folder. It also supports optional flags to control how slides are captured.

### Capture Modes

The script offers three different capture modes to handle various HTML slide layouts:

| Mode | Flag | Description | When to Use |
| :--- | :--- | :--- | :--- |
| **Standard** | *(default)* | Fixed viewport (1280x720) | Use for slides designed to fit in a fixed viewport without scrolling |
| **Full-Page** | `--full-page` or `-f` | Captures entire page height and fits it into one PowerPoint slide | Use when slides have scrollable content and you want to see everything on one slide (content will be smaller) |
| **Split-Pages** | `--split-pages` or `-s` | Captures entire page height and splits it into multiple PowerPoint slides | Use when slides have scrollable content and you want to maintain readability by splitting into multiple slides |

### Usage Examples

```bash
# Standard mode (default) - Fixed viewport 1280x720
python python_code/html_to_ppt.py html_files .

# Full-page mode - Capture entire height, fit into one slide
python python_code/html_to_ppt.py html_files . --full-page

# Split mode - Capture entire height, split into multiple slides
python python_code/html_to_ppt.py html_files . --split-pages

# Custom dimensions (for standard mode)
python python_code/html_to_ppt.py html_files . --width 1920 --height 1080
```

### Which Mode Should You Use?

*   **Standard Mode**: Best for presentations where each HTML slide is designed to fit within the viewport (no scrolling needed). This is the most common scenario and produces the cleanest results.

*   **Full-Page Mode**: Choose this when your HTML slides contain more content than fits in the viewport (you see scrollbars). The entire content will be captured and shrunk to fit one PowerPoint slide. This preserves the slide count but may make text smaller and harder to read.

*   **Split-Pages Mode**: Recommended when you have long HTML slides with lots of content. Each HTML slide will be automatically split into multiple PowerPoint slides (one per viewport height). This maintains readability but increases the total slide count.

**5. Expected Outcome**

After the script finishes, you will find:
*   **Image Snapshots:** A series of `.png` files in the `snapshots/` directory. In split mode, long slides will have multiple parts (e.g., `slide_01_part1.png`, `slide_01_part2.png`).
*   **PowerPoint File:** A single `presentation.pptx` file in the `powerpoint/` directory. Each PowerPoint slide contains exactly one PNG snapshot image, preserving the exact visual appearance of the HTML slides including mixed Hebrew/English text and mathematical formulas.

---

## Code Algorithm Explained

The `html_to_ppt.py` script follows a systematic process to perform the conversion:

1.  **Initialization:** The script starts by setting up the necessary input and output paths based on the command-line arguments. It uses Python's `pathlib` to ensure cross-platform compatibility (Windows, Linux, macOS).

2.  **Parse Slide Order:** It reads the `html_files/index.html` file to find the JavaScript array named `slides`. This array defines the correct sequence and titles for the presentation slides. This ensures the PowerPoint slides are in the same order as the HTML presentation.

3.  **Launch Web Driver:** The script initializes a headless Google Chrome browser instance using `selenium`. A headless browser runs in the background without a visible UI, which is ideal for automation. It sets a fixed window size (1280x720) to ensure consistent snapshot dimensions.

4.  **Capture Snapshots:** It iterates through the list of slides. For each slide, it opens the corresponding local HTML file in the headless browser. It waits for the page to fully load and then captures a screenshot, saving it as a `.png` file in the `snapshots/` folder.

5.  **Create PowerPoint Presentation:** Once all snapshots are captured, the script uses the `python-pptx` library to create a new, empty PowerPoint presentation with a 16:9 aspect ratio.

6.  **Add Images to Slides:** The script loops through the list of saved snapshot files. For each image, it adds a new blank slide to the presentation and places the image onto the slide, scaling it to fit the entire slide area.

7.  **Save Final File:** Finally, the completed presentation is saved as `presentation.pptx` in the `powerpoint/` directory.

---

## General Presentation Production Pipeline

This project is a specific implementation of a broader workflow for creating presentations from various content sources. The general pipeline can be summarized as follows:

*   **A. Get the Content:** Start with the raw presentation content, which could be a PDF document, a text file, a series of notes, or even a webpage.

*   **B. Convert to Presentation Script:** Structure the raw content into a slide-by-slide script. Each part of the script should correspond to a single slide, containing its title, bullet points, text, and descriptions of any visuals.

*   **C. Create HTML Presentation:** Use the script to generate a web-based presentation. HTML, CSS, and JavaScript are excellent for this, as they provide fine-grained control over layout, typography (especially for mixed languages like Hebrew and English), and animations. A main `index.html` file can be used to navigate between the individual slide `.html` files.

*   **D. Convert HTML to Snapshots:** Use an automated tool, like the Python script in this project, to programmatically open each HTML slide in a browser and take a high-resolution snapshot. This perfectly preserves the visual fidelity of the web rendering.

*   **E. Compile Snapshots into PowerPoint:** Collect all the generated image snapshots and insert them, one per slide, into a PowerPoint presentation. This final step produces a portable, easily shareable `.pptx` file that is a perfect visual replica of the original HTML version.

