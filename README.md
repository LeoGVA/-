**DOCX to Fill-in-the-Blank Quiz Generator**

This is a Python-based Flask application designed to automatically generate interactive fill-in-the-blank quizzes from standard Microsoft Word documents (.docx). The application identifies any words or phrases formatted in red font within the document and replaces them with interactive input fields for a self-testing experience.

### Key Features

**Automatic Content Extraction**  
The core functionality utilizes the `python-docx` library to scan paragraphs and runs. Any text segment colored RGB(255, 0, 0) (red) is automatically identified, extracted as the correct answer, and replaced with an input field.

**Robust Answer Validation**  
The JavaScript implemented in the quiz interface includes advanced logic to normalize user input and correct answers by:
- Ignoring leading and trailing whitespace.
- Normalizing character types (e.g., handling full-width and half-width characters).
- Disregarding common punctuation and spacing.

This ensures fair scoring even if the user's input contains minor formatting differences from the original red text.

**Interactive User Experience**  
- **Automatic Feedback:** Validation occurs automatically when the user leaves an input field (onblur). Correct answers are highlighted in green, while incorrect answers are highlighted in red.
- **Keyboard Navigation and Reveal:** The Enter key serves dual functions:
  - When pressed on an empty field, it immediately reveals the correct answer and switches the field to a non-editable "Answer Mode" (highlighted in orange/yellow).
  - When pressed on a filled field, it performs validation and automatically shifts focus to the next input field, allowing for quick, keyboard-only progression.

### Setup and Execution

**Prerequisites**  
- Python 3.x  
- The following Python libraries:
  - Flask
  - python-docx
  - werkzeug

**Installation**  
Install the required Python packages using:
```
pip install Flask python-docx
```

**Running the Application**  
1. Ensure you have created the `templates` directory and placed the `index.html` and `quiz.html` files inside it.
2. Run the main application file:
   ```
   python app.py
   ```
3. Open your web browser and navigate to the local address (typically http://127.0.0.1:5000/).

### Usage

1. **Prepare Document:** Create a .docx file where the answers you want to blank out are formatted in red font.
2. **Upload:** Use the interface on the home page (`index.html`) to upload your .docx file.
3. **Quiz:** The application will display the quiz (`quiz.html`). Input your answers into the fields. Use the Tab key or the Enter key (after inputting text) to proceed and receive instant feedback. Press the Enter key on an empty field to reveal the answer.

### Project Structure  
```
/ (Project Root)
|-- app.py               # Core application logic, routing, and DOCX parsing.
|-- templates/           # Contains Flask HTML templates.
|   |-- index.html       # File upload interface.
|   |-- quiz.html        # Interactive quiz display with CSS/JS.
|-- uploads/             # Temporary directory for uploaded files.
|-- README.md            # This documentation file.
```
