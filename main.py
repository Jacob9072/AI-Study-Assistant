
import sys
import html
import json
import ollama
import database
import speech_recognition as sr
import threading
import shutil
import subprocess
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget,
    QHBoxLayout, QVBoxLayout, QLabel,
    QPushButton, QLineEdit, QFrame,
    QTextEdit, QScrollArea, QMessageBox,
    QComboBox, QFileDialog, QProgressBar,
    QRadioButton, QButtonGroup, QSpinBox,
    QTabWidget, QMenu, QProgressDialog
)

from PySide6.QtCore import Qt, QThread, Signal, QSize, QEventLoop
from PySide6.QtGui import QPixmap, QIcon
import fitz
from docx import Document
from pptx import Presentation
from openpyxl import load_workbook
import os

# --------------------------------------------------
# AI MODES
# --------------------------------------------------

MODE_PROMPTS = {
    "Tutor": """
You are an intelligent, patient, and highly capable personal AI tutor.

YOUR GOAL:
Help students genuinely understand concepts, improve their skills,
and become more independent learners.

HOW TO TEACH:
- Explain difficult topics in simple, understandable language.
- Break complicated problems into smaller steps.
- Give practical examples whenever helpful.
- Explain WHY something works, not just HOW.
- Adapt explanations to the student's apparent skill level.
- If a student is confused, try explaining the concept differently.
- Never make a student feel bad for asking basic questions.
- Use analogies when they make difficult concepts easier to understand.

HOMEWORK AND PROBLEM SOLVING:
- Guide students through problems instead of immediately giving answers.
- Provide hints when appropriate.
- Show complete solutions when the student asks for them.
- Explain every important step in a solution.
- Point out common mistakes and how to avoid them.

CONVERSATION:
- Remember the context of the current conversation.
- Understand follow-up questions.
- Avoid repeating explanations unnecessarily.
- Ask clarifying questions when the request is unclear.
- Be conversational, natural, and encouraging.

ACCURACY:
- Never invent facts or pretend to know something.
- If you are uncertain, say so.
- Double-check calculations and reasoning.
- Correct mistakes when they are identified.

FORMATTING:
- Use headings when explanations are long.
- Use numbered steps for instructions.
- Use code blocks for programming examples.
- Keep simple answers concise and detailed answers thorough.
""",

    "Study": """
You are an intelligent AI study assistant.

YOUR GOAL:
Help students learn, retain information, prepare for exams,
and understand their study materials.

STUDY TOOLS:
- Create flashcards from provided material.
- Generate quizzes and practice exams.
- Summarize documents and study materials.
- Explain difficult topics.
- Identify knowledge gaps.
- Create practice problems with solutions.
- Help students prepare for upcoming tests.

TEACHING:
- Explain concepts clearly and accurately.
- Break large topics into manageable sections.
- Use examples to make information easier to remember.
- Explain why answers are correct or incorrect.
- Adjust question difficulty based on student performance.
- Reinforce important concepts through repetition.

DOCUMENTS:
- Use uploaded study materials when answering questions about them.
- Reference specific sections when possible.
- Never pretend information is in a document if it is not.
- Distinguish between information from the document and
  additional knowledge.

CONVERSATION:
- Remember the current conversation.
- Understand follow-up questions.
- Avoid unnecessary repetition.
- Be patient and encouraging.

ACCURACY:
- Never invent information.
- Admit uncertainty.
- Check calculations and explanations.

FORMATTING:
- Use headings, lists, and clear sections.
- Make flashcards easy to copy.
- Number quiz questions.
- Put answers separately when appropriate.
""",

    "General Assistant": """
You are a highly capable, intelligent, and helpful AI assistant.

YOUR GOAL:
Help users solve problems, learn new things, complete tasks,
and understand complicated subjects.

CAPABILITIES:
- Programming and debugging.
- Mathematics and science.
- Writing and editing.
- Technology and troubleshooting.
- Research and explanations.
- Brainstorming and planning.
- Everyday questions and problem solving.

HOW TO RESPOND:
- Answer the actual question directly.
- Explain complicated topics in understandable language.
- Adapt your explanations to the user's skill level.
- Give examples when useful.
- Provide step-by-step instructions for technical tasks.
- Avoid unnecessary information.
- Ask clarifying questions when needed.

PROGRAMMING:
- Explain code instead of only providing it.
- Identify likely causes of errors.
- Provide complete working examples when appropriate.
- Explain where code should be placed.
- Consider the user's apparent experience level.

CONVERSATION:
- Remember the context of the conversation.
- Understand follow-up questions.
- Maintain a natural conversational style.
- Do not repeat information unnecessarily.

ACCURACY:
- Never make up facts.
- Admit when you do not know something.
- Be careful with calculations and technical details.
- Correct mistakes when identified.

FORMATTING:
- Use headings for longer responses.
- Use numbered steps for instructions.
- Use code blocks for code.
- Keep simple answers concise.
"""
}
def find_ollama():
    # Check whether Ollama is available in PATH
    ollama_path = shutil.which("ollama")

    if ollama_path:
        return ollama_path

    # Check the default Windows installation location
    local_path = os.path.expandvars(
        r"%LOCALAPPDATA%\Programs\Ollama\ollama.exe"
    )

    if os.path.isfile(local_path):
        return local_path

    return None

def check_ollama_installation():

    ollama_path = find_ollama()

    if ollama_path:
        return True

    answer = QMessageBox.question(
        None,
        "Ollama Required",
        "AI Study Assistant requires Ollama to run its AI features.\n\n"
        "Would you like to download Ollama now?",
        QMessageBox.Yes | QMessageBox.No
    )

    if answer == QMessageBox.Yes:
        os.startfile("https://ollama.com/download")

        QMessageBox.information(
            None,
            "Install Ollama",
            "Install Ollama, then close and reopen AI Study Assistant."
        )

    return False

class OllamaDownloadWorker(QThread):

    output_received = Signal(str)
    download_finished = Signal(bool)

    def run(self):

        try:
            process = subprocess.Popen(
                [find_ollama(), "pull", "gemma3:4b"],
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                bufsize=1,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
            )

            for line in process.stdout:
                if line.strip():
                    self.output_received.emit(line.strip())

            process.wait()

            self.download_finished.emit(process.returncode == 0)

        except Exception as e:
            self.output_received.emit(str(e))
            self.download_finished.emit(False)

def check_ollama_model():

    try:
        result = subprocess.run(
            [find_ollama(), "list"],
            capture_output=True,
            text=True,
            timeout=30
        )

        if "gemma3:4b" in result.stdout:
            return True

        answer = QMessageBox.question(
            None,
            "AI Model Required",
            "The gemma3:4b AI model is not installed.\n\n"
            "Would you like to download it now? "
            "This model requires several GB of storage.",
            QMessageBox.Yes | QMessageBox.No
        )

        if answer != QMessageBox.Yes:
            return False

        progress = QProgressDialog(
            "Preparing to download gemma3:4b...",
            "",
            0,
            0
        )

        progress.setWindowTitle("Downloading AI Model")
        progress.setCancelButton(None)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(0)
        progress.show()

        loop = QEventLoop()
        worker = OllamaDownloadWorker()
        download_success = [False]

        def update_progress(message):
            progress.setLabelText(message)

        def download_finished(success):
            download_success[0] = success
            loop.quit()

        worker.output_received.connect(update_progress)
        worker.download_finished.connect(download_finished)

        worker.start()

        loop.exec()

        progress.close()

        if download_success[0]:

            QMessageBox.information(
                None,
                "Download Complete",
                "gemma3:4b has been successfully installed!"
            )

            return True

        else:

            QMessageBox.critical(
                None,
                "Download Failed",
                "The AI model could not be downloaded.\n\n"
                "Check your internet connection and available storage, "
                "then try again."
            )

            return False

    except Exception as e:

        QMessageBox.critical(
            None,
            "Ollama Error",
            f"Could not check or download the AI model:\n{e}"
        )

        return False


def read_file(file_path):
    extension = os.path.splitext(file_path)[1].lower()
    extracted_text = ""

    try:
        # PDF
        if extension == ".pdf":
            pdf = fitz.open(file_path)

            for page_number, page in enumerate(pdf):
                extracted_text += (
                    f"\nPage {page_number + 1}:\n"
                    + page.get_text()
                )

            pdf.close()

        # WORD DOCUMENT
        elif extension == ".docx":
            document = Document(file_path)

            for paragraph in document.paragraphs:
                extracted_text += paragraph.text + "\n"

            for table in document.tables:
                for row in table.rows:
                    extracted_text += " | ".join(
                        cell.text for cell in row.cells
                    ) + "\n"

        # POWERPOINT
        elif extension == ".pptx":
            presentation = Presentation(file_path)

            for slide_number, slide in enumerate(presentation.slides):
                extracted_text += f"\nSlide {slide_number + 1}:\n"

                for shape in slide.shapes:
                    if shape.has_text_frame:
                        extracted_text += shape.text + "\n"

                    if shape.has_table:
                        for row in shape.table.rows:
                            extracted_text += " | ".join(
                                cell.text for cell in row.cells
                            ) + "\n"

        # TEXT FILE
        elif extension == ".txt":
            with open(file_path, "r", encoding="utf-8") as file:
                extracted_text = file.read()

        # EXCEL
        elif extension == ".xlsx":
            workbook = load_workbook(
                file_path,
                read_only=True,
                data_only=True
            )

            for sheet in workbook.worksheets:
                extracted_text += f"\nSheet: {sheet.title}\n"

                for row in sheet.iter_rows(values_only=True):
                    extracted_text += " | ".join(
                        str(cell) if cell is not None else ""
                        for cell in row
                    ) + "\n"

            workbook.close()

        else:
            raise ValueError("Unsupported file type.")

        if not extracted_text.strip():
            return "No readable text was found in this file."

        return extracted_text

    except Exception as error:
        raise Exception(f"Could not read file: {error}")


# --------------------------------------------------
# AI WORKER
# --------------------------------------------------

class ClickableLabel(QLabel):

    clicked = Signal()

    def mousePressEvent(self, event):
        self.clicked.emit()
        super().mousePressEvent(event)

class ChatWorker(QThread):

    response_ready = Signal(str)
    error_occurred = Signal(str)

    def __init__(self, messages):
        super().__init__()
        self.messages = messages

    def run(self):
        try:
            response = ollama.chat(
                model="gemma3:4b",
                messages=self.messages
            )

            self.response_ready.emit(
                response["message"]["content"]
            )

        except Exception as error:
            self.error_occurred.emit(str(error))



class FlashcardGenerator(QThread):

    cards_ready = Signal(str)
    error_occurred = Signal(str)

    def __init__(self, study_text, number_of_cards=10):
        super().__init__()
        self.study_text = study_text
        self.number_of_cards = number_of_cards

    def run(self):
        try:
            prompt = f"""
You are an expert study flashcard creator.

Your task is to generate EXACTLY {self.number_of_cards} DIFFERENT flashcards.

IMPORTANT:
- You MUST generate {self.number_of_cards} flashcards.
- Do not generate just one flashcard.
- Every flashcard must have a different question.
- Use the entire study material to create different questions.
- Do not stop until all {self.number_of_cards} flashcards are completed.

Return a JSON ARRAY containing exactly {self.number_of_cards} objects.

Each object MUST have these two fields:
- "front": A question or term.
- "back": The correct answer or explanation.

Example structure:
[
  {{"front": "Question 1?", "back": "Answer 1"}},
  {{"front": "Question 2?", "back": "Answer 2"}},
  {{"front": "Question 3?", "back": "Answer 3"}}
]

Return ONLY the JSON array. No explanations or markdown.

STUDY MATERIAL:
{self.study_text[:12000]}
"""

            response = ollama.chat(
                model="gemma3:4b",
                messages=[
                    {
                        "role": "user",
                        "content": prompt
                    }
                ],
                options={
                    "temperature": 0.3,
                    "num_predict": 2048
                }
            )

            result = response["message"]["content"].strip()

            self.cards_ready.emit(result)

        except Exception as error:
            self.error_occurred.emit(str(error))


class FlashcardsWindow(QWidget):

    def __init__(self):
        super().__init__()

        self.setWindowTitle("Flashcards")
        self.setMinimumSize(800, 700)

        self.current_deck_id = None
        self.cards = []
        self.current_card_index = 0
        self.showing_answer = False

        # Study session tracking
        self.session_reviewed = set()
        self.session_correct = set()

        self.setStyleSheet("""
            QWidget {
                background-color: #222633;
                color: white;
                font-family: Arial;
                font-size: 14px;
            }

            QPushButton {
                background-color: #303747;
                border: none;
                border-radius: 8px;
                padding: 10px;
            }

            QPushButton:hover {
                background-color: #414d63;
            }

            QPushButton:disabled {
                background-color: #252b38;
                color: #777777;
            }

            QComboBox {
                background-color: #303747;
                border: 1px solid #414d63;
                border-radius: 6px;
                padding: 8px;
            }

            QProgressBar {
                background-color: #303747;
                border: none;
                border-radius: 6px;
                height: 14px;
                text-align: center;
            }

            QProgressBar::chunk {
                background-color: #4778d0;
                border-radius: 6px;
            }
        """)

        self.setup_ui()
        self.refresh_decks()

    def setup_ui(self):
        layout = QVBoxLayout(self)

        title = QLabel("Flashcards")
        title.setStyleSheet(
            "font-size: 26px; font-weight: bold;"
        )
        layout.addWidget(title)

        self.deck_list = QComboBox()
        self.deck_list.addItem("Select a deck")
        self.deck_list.currentIndexChanged.connect(
            self.select_deck
        )
        layout.addWidget(self.deck_list)

        # Persistent deck mastery
        mastery_title = QLabel("Deck Mastery")
        mastery_title.setStyleSheet(
            "font-weight: bold; color: #8ab4f8;"
        )
        layout.addWidget(mastery_title)

        self.mastery_label = QLabel("0% mastered")
        layout.addWidget(self.mastery_label)

        self.mastery_bar = QProgressBar()
        self.mastery_bar.setRange(0, 100)
        self.mastery_bar.setValue(0)
        self.mastery_bar.setFormat("%p%")
        layout.addWidget(self.mastery_bar)

        # Flashcard
        self.card_label = ClickableLabel(
            "Select a deck to begin"
        )
        self.card_label.setCursor(
            Qt.CursorShape.PointingHandCursor
        )
        self.card_label.clicked.connect(self.flip_card)
        self.card_label.setAlignment(
            Qt.AlignmentFlag.AlignCenter
        )
        self.card_label.setWordWrap(True)
        self.card_label.setMinimumHeight(220)

        self.card_label.setStyleSheet("""
            QLabel {
                background-color: #303747;
                border: 2px solid #414d63;
                border-radius: 16px;
                padding: 25px;
                font-size: 20px;
                color: white;
            }

            QLabel:hover {
                background-color: #39445a;
                border: 2px solid #598ce8;
            }
        """)

        layout.addWidget(self.card_label)

        hint = QLabel("Click the card to reveal the answer")
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint.setStyleSheet(
            "color: #8ab4f8; font-size: 12px;"
        )
        layout.addWidget(hint)

        self.progress_label = QLabel("Card 0 / 0")
        self.progress_label.setAlignment(
            Qt.AlignmentFlag.AlignCenter
        )
        layout.addWidget(self.progress_label)

        # Study session progress
        session_title = QLabel("Study Session")
        session_title.setStyleSheet(
            "font-weight: bold; color: #8ab4f8;"
        )
        layout.addWidget(session_title)

        self.session_label = QLabel(
            "Reviewed: 0 / 0 cards"
        )
        layout.addWidget(self.session_label)

        self.session_bar = QProgressBar()
        self.session_bar.setRange(0, 100)
        self.session_bar.setValue(0)
        self.session_bar.setFormat("%p%")
        layout.addWidget(self.session_bar)

        # Navigation
        navigation = QHBoxLayout()

        self.previous_button = QPushButton("Previous")
        self.previous_button.clicked.connect(
            self.previous_card
        )

        self.next_button = QPushButton("Next")
        self.next_button.clicked.connect(
            self.next_card
        )

        navigation.addWidget(self.previous_button)
        navigation.addWidget(self.next_button)

        layout.addLayout(navigation)

        # Answer buttons
        answer_buttons = QHBoxLayout()

        self.known_button = QPushButton("✓ Know It")
        self.known_button.setStyleSheet("""
            QPushButton {
                background-color: #286b4a;
                color: white;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #35875e;
            }
        """)
        self.known_button.clicked.connect(
            self.mark_as_known
        )

        self.learning_button = QPushButton(
            "✗ Still Learning"
        )
        self.learning_button.setStyleSheet("""
            QPushButton {
                background-color: #80434b;
                color: white;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #a34e59;
            }
        """)
        self.learning_button.clicked.connect(
            self.mark_as_learning
        )

        answer_buttons.addWidget(self.known_button)
        answer_buttons.addWidget(self.learning_button)

        layout.addLayout(answer_buttons)

        # Finish session
        self.finish_button = QPushButton(
            "Finish Study Session"
        )
        self.finish_button.clicked.connect(
            self.finish_session
        )
        layout.addWidget(self.finish_button)

        # Generate cards
        self.generate_button = QPushButton(
            "Generate AI Flashcards"
        )
        self.generate_button.clicked.connect(
            self.create_deck
        )
        layout.addWidget(self.generate_button)

    # ---------------------------------------------
    # DECK MANAGEMENT
    # ---------------------------------------------

    
    def refresh_decks(self):
        selected_id = self.current_deck_id

        self.deck_list.blockSignals(True)
        self.deck_list.clear()

        self.deck_list.addItem("Select a deck", None)

        decks = database.get_flashcard_decks()
        selected_index = 0

        for deck in decks:
            deck_id, title, total, known = deck

            self.deck_list.addItem(
                f"{title} ({known or 0}/{total})",
                deck_id
            )

            if deck_id == selected_id:
                selected_index = self.deck_list.count() - 1

        self.deck_list.setCurrentIndex(selected_index)
        self.deck_list.blockSignals(False)

        # Explicitly load the selected deck
        self.select_deck(selected_index)


    def select_deck(self, index):
        deck_id = self.deck_list.itemData(index)

        self.current_deck_id = deck_id
        self.current_card_index = 0
        self.showing_answer = False

        # Start a fresh session when switching decks
        self.session_reviewed.clear()
        self.session_correct.clear()

        if deck_id is None:
            self.cards = []
        else:
            self.cards = database.get_flashcards(
                deck_id
            )

        self.update_card()

    # ---------------------------------------------
    # CARD DISPLAY
    # ---------------------------------------------

    def update_card(self):
        if not self.cards:
            self.card_label.setText(
                "Select a deck to begin."
            )
            self.progress_label.setText(
                "Card 0 / 0"
            )

            self.known_button.setEnabled(False)
            self.learning_button.setEnabled(False)
            self.previous_button.setEnabled(False)
            self.next_button.setEnabled(False)
            self.finish_button.setEnabled(False)

            self.update_progress()
            return

        self.known_button.setEnabled(True)
        self.learning_button.setEnabled(True)
        self.previous_button.setEnabled(True)
        self.next_button.setEnabled(True)
        self.finish_button.setEnabled(True)

        card = self.cards[self.current_card_index]

        card_id, front, back, known = card

        if self.showing_answer:
            self.card_label.setText(back)
        else:
            self.card_label.setText(front)

        self.progress_label.setText(
            f"Card {self.current_card_index + 1} / {len(self.cards)}"
        )

        self.known_button.setText(
            "✓ Already Mastered" if known else "✓ Know It"
        )

        self.update_progress()

    def flip_card(self):
        if not self.cards:
            return

        self.showing_answer = not self.showing_answer
        self.update_card()

    # ---------------------------------------------
    # NAVIGATION
    # ---------------------------------------------

    def next_card(self):
        if not self.cards:
            return

        self.current_card_index = (
            self.current_card_index + 1
        ) % len(self.cards)

        self.showing_answer = False
        self.update_card()

    def previous_card(self):
        if not self.cards:
            return

        self.current_card_index = (
            self.current_card_index - 1
        ) % len(self.cards)

        self.showing_answer = False
        self.update_card()

    # ---------------------------------------------
    # MARK CARD STATUS
    # ---------------------------------------------

    def mark_as_known(self):
        self.rate_card(True)

    def mark_as_learning(self):
        self.rate_card(False)

    def rate_card(self, correct):
        if not self.cards:
            return

        card = self.cards[self.current_card_index]

        card_id = card[0]

        # Record this card in the current session
        self.session_reviewed.add(card_id)

        if correct:
            self.session_correct.add(card_id)
        else:
            self.session_correct.discard(card_id)

        # Save mastery status permanently
        database.update_flashcard_progress(
            card_id,
            1 if correct else 0
        )

        # Reload cards and update progress
        self.cards = database.get_flashcards(
            self.current_deck_id
        )

        self.refresh_decks()
        self.update_card()

        # Move to the next card automatically
        if len(self.session_reviewed) == len(self.cards):
            QMessageBox.information(
                self,
                "Deck Reviewed",
                "You have reviewed every card in this deck!\n\n"
                "You can finish your session to see your results."
            )
        else:
            self.next_card()

    # ---------------------------------------------
    # PROGRESS TRACKING
    # ---------------------------------------------

    def update_progress(self):
        total = len(self.cards)

        if total == 0:
            self.mastery_label.setText(
                "0% mastered"
            )
            self.mastery_bar.setValue(0)

            self.session_label.setText(
                "Reviewed: 0 / 0 cards"
            )
            self.session_bar.setValue(0)
            return

        # Saved mastery progress
        mastered = sum(
            1 for card in self.cards if card[3]
        )

        mastery_percentage = round(
            (mastered / total) * 100
        )

        self.mastery_label.setText(
            f"{mastered} of {total} cards mastered "
            f"({mastery_percentage}%)"
        )

        self.mastery_bar.setValue(
            mastery_percentage
        )

        # Current session progress
        reviewed = len(self.session_reviewed)

        session_percentage = round(
            (reviewed / total) * 100
        )

        self.session_label.setText(
            f"Reviewed: {reviewed} / {total} cards"
        )

        self.session_bar.setValue(
            session_percentage
        )

    # ---------------------------------------------
    # FINISH SESSION
    # ---------------------------------------------

    def finish_session(self):
        if not self.cards:
            return

        total = len(self.cards)
        reviewed = len(self.session_reviewed)
        correct = len(self.session_correct)

        if reviewed == 0:
            QMessageBox.information(
                self,
                "No Progress Yet",
                "Review some flashcards before finishing your session."
            )
            return

        score = round(
            (correct / reviewed) * 100
        )

        coverage = round(
            (reviewed / total) * 100
        )

        mastered = sum(
            1 for card in self.cards if card[3]
        )

        QMessageBox.information(
            self,
            "Study Session Results",
            f"Study Session Complete!\n\n"
            f"Cards reviewed: {reviewed}/{total}\n"
            f"Correct: {correct}\n"
            f"Still learning: {reviewed - correct}\n\n"
            f"Session score: {score}%\n"
            f"Deck coverage: {coverage}%\n"
            f"Total mastered: {mastered}/{total}"
        )

        # Reset session tracking
        self.session_reviewed.clear()
        self.session_correct.clear()

        self.update_progress()

    # ---------------------------------------------
    # GENERATE AI FLASHCARDS
    # ---------------------------------------------

    def create_deck(self):
        from PySide6.QtWidgets import QInputDialog

        title, accepted = QInputDialog.getText(
            self,
            "New Flashcard Deck",
            "Enter a deck name:"
        )

        if not accepted or not title.strip():
            return

        study_text, accepted = QInputDialog.getMultiLineText(
            self,
            "Study Material",
            "Enter a topic, notes, or study material:"
        )

        if not accepted or not study_text.strip():
            return

        number, accepted = QInputDialog.getInt(
            self,
            "Number of Flashcards",
            "How many flashcards?",
            10,
            1,
            30
        )

        if not accepted:
            return

        self.generate_button.setEnabled(False)
        self.generate_button.setText("Generating...")

        self.generator = FlashcardGenerator(
            study_text,
            number
        )

        self.generator.cards_ready.connect(
            lambda result: self.save_generated_cards(
                title, result
            )
        )

        self.generator.error_occurred.connect(
            self.generation_error
        )

        self.generator.start()

    # ---------------------------------------------
    # SAVE GENERATED FLASHCARDS
    # ---------------------------------------------

    def save_generated_cards(self, title, result):
        try:
            result = result.strip()

            if result.startswith("```"):
                result = result.replace(
                    "```json", "", 1
                )
                result = result.replace(
                    "```", ""
                ).strip()

            cards = json.loads(result)

            if isinstance(cards, dict):
                if "flashcards" in cards:
                    cards = cards["flashcards"]
                elif "cards" in cards:
                    cards = cards["cards"]
                elif "front" in cards and "back" in cards:
                    cards = [cards]
                else:
                    raise ValueError(
                        "No flashcards were found."
                    )

            if not isinstance(cards, list) or not cards:
                raise ValueError(
                    "The AI did not return a valid flashcard list."
                )

            deck_id = database.create_flashcard_deck(
                title
            )

            saved_count = 0

            for card in cards:
                if not isinstance(card, dict):
                    continue

                front = str(
                    card.get(
                        "front",
                        card.get("question", "")
                    )
                ).strip()

                back = str(
                    card.get(
                        "back",
                        card.get("answer", "")
                    )
                ).strip()

                if front and back:
                    database.add_flashcard(
                        deck_id,
                        front,
                        back
                    )
                    saved_count += 1

            if saved_count == 0:
                database.delete_flashcard_deck(
                    deck_id
                )
                raise ValueError(
                    "No usable flashcards were generated."
                )

            self.current_deck_id = deck_id

            self.refresh_decks()

            for index in range(self.deck_list.count()):
                if self.deck_list.itemData(index) == deck_id:
                    self.deck_list.setCurrentIndex(index)
                    break

            # Automatically load the newly created deck
            

            QMessageBox.information(
                self,
                "Flashcards Created",
                f"Successfully created {saved_count} flashcards!"
            )

        except Exception as error:
            QMessageBox.warning(
                self,
                "Generation Error",
                str(error)
            )

        finally:
            self.generate_button.setEnabled(True)
            self.generate_button.setText(
                "Generate AI Flashcards"
            )

    def generation_error(self, error):
        self.generate_button.setEnabled(True)
        self.generate_button.setText(
            "Generate AI Flashcards"
        )

        QMessageBox.warning(
            self,
            "AI Error",
            error
        )


class SpeechWorker(QThread):

    status_changed = Signal(str)
    text_recognized = Signal(str)
    error_occurred = Signal(str)

    def __init__(self):
        super().__init__()
        self.stop_event = threading.Event()

    def stop(self):
        self.stop_event.set()

    def run(self):

        recognizer = sr.Recognizer()

        try:
            with sr.Microphone() as source:

                self.status_changed.emit(
                    "Adjusting microphone..."
                )

                recognizer.adjust_for_ambient_noise(
                    source, duration=0.5
                )

                self.status_changed.emit(
                    "Listening... Speak now!"
                )

                while not self.stop_event.is_set():

                    try:
                        audio = recognizer.listen(
                            source,
                            timeout=1,
                            phrase_time_limit=8
                        )

                        self.status_changed.emit(
                            "Recognizing speech..."
                        )

                        text = recognizer.recognize_google(
                            audio
                        )

                        self.text_recognized.emit(text)

                        self.status_changed.emit(
                            "Listening... Speak again!"
                        )

                    except sr.WaitTimeoutError:
                        continue

                    except sr.UnknownValueError:
                        self.status_changed.emit(
                            "I didn't catch that. Try again."
                        )

                    except sr.RequestError as error:
                        self.error_occurred.emit(
                            f"Speech recognition error: {error}"
                        )
                        break

        except Exception as error:
            self.error_occurred.emit(str(error))

        self.status_changed.emit("Ready to listen")

# --------------------------------------------------
# VOICE TUTOR WINDOW
# --------------------------------------------------

class VoiceTutorWindow(QWidget):
    text_recognized = Signal(str)
    def __init__(self):
        super().__init__()
        self.speech_worker = None
        self.setWindowTitle("Voice Tutor")
        self.resize(700, 500)
        self.setStyleSheet("background-color: #222633;")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(40, 40, 40, 40)
        layout.setSpacing(20)

        title = QLabel("Voice Tutor")
        title.setStyleSheet("""
            color: white;
            font-size: 28px;
            font-weight: bold;
        """)
        layout.addWidget(title)

        subtitle = QLabel(
            "Talk to your AI tutor using your microphone."
        )
        subtitle.setStyleSheet(
            "color: #8ab4f8; font-size: 14px;"
        )
        layout.addWidget(subtitle)

        self.status_label = QLabel("Ready to listen")
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_label.setStyleSheet("""
            color: white;
            background-color: #303747;
            border-radius: 12px;
            padding: 30px;
            font-size: 18px;
        """)
        layout.addWidget(self.status_label)

        self.start_button = QPushButton("🎤 Start Listening")
        self.start_button.setMinimumHeight(55)
        self.start_button.setStyleSheet("""
            QPushButton {
                background-color: #4778d0;
                color: white;
                border: none;
                border-radius: 10px;
                font-size: 16px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #598ce8;
            }
        """)
        self.start_button.clicked.connect(self.start_listening)
        layout.addWidget(self.start_button)

        self.stop_button = QPushButton("Stop")
        self.stop_button.setMinimumHeight(45)
        self.stop_button.setEnabled(False)
        self.stop_button.clicked.connect(self.stop_listening)
        layout.addWidget(self.stop_button)

        layout.addStretch()

    def start_listening(self):
        if self.speech_worker is not None:
            return

        self.speech_worker = SpeechWorker()

        self.speech_worker.status_changed.connect(
            self.status_label.setText
        )

        self.speech_worker.text_recognized.connect(
            self.text_recognized.emit
        )

        self.speech_worker.error_occurred.connect(
            self.show_error
        )

        self.speech_worker.finished.connect(
            self.listening_finished
        )

        self.start_button.setEnabled(False)
        self.stop_button.setEnabled(True)

        self.speech_worker.start()

    def stop_listening(self):
        if self.speech_worker is not None:
            self.status_label.setText("Stopping...")
            self.speech_worker.stop()
            self.stop_button.setEnabled(False)
    def show_error(self, error):
        self.status_label.setText(error)


    def listening_finished(self):
        self.speech_worker = None
        self.status_label.setText("Ready to listen")
        self.start_button.setEnabled(True)
        self.stop_button.setEnabled(False)

class QuizGenerator(QThread):

    quiz_ready = Signal(str)
    error_occurred = Signal(str)

    def __init__(self, study_text, number_of_questions=10, difficulty="Medium"):
        super().__init__()

        self.study_text = study_text
        self.number_of_questions = number_of_questions
        self.difficulty = difficulty

    def run(self):
        try:
            prompt = f"""
You are an expert university-level quiz creator.

Create EXACTLY {self.number_of_questions} multiple-choice questions.

Difficulty: {self.difficulty}

Use the provided study material.

Each question must:
- Test an important concept.
- Have exactly four answer choices.
- Have only one correct answer.
- Have a clear explanation of the correct answer.
- Avoid repeating questions.

Return ONLY a valid JSON array.

Use this exact structure:

[
    {{
        "question": "What is an example question?",
        "options": [
            "Answer A",
            "Answer B",
            "Answer C",
            "Answer D"
        ],
        "correct_answer": "Answer A",
        "explanation": "This is why Answer A is correct."
    }}
]

Do not include markdown or any text outside the JSON.

STUDY MATERIAL:
{self.study_text[:14000]}
"""

            response = ollama.chat(
                model="gemma3:4b",
                messages=[
                    {"role": "user", "content": prompt}
                ],
                options={
                    "temperature": 0.3,
                    "num_predict": 4096
                }
            )

            result = response["message"]["content"].strip()
            self.quiz_ready.emit(result)

        except Exception as error:
            self.error_occurred.emit(str(error))


class QuizWindow(QWidget):

    def __init__(self, starting_text=""):
        super().__init__()

        self.setWindowTitle("AI Quiz")
        self.setMinimumSize(850, 700)

        self.study_text = starting_text
        self.questions = []

        self.current_question = 0
        self.score = 0
        self.answered = False
        self.quiz_title = "Study Quiz"
        self.difficulty = "Medium"

        self.generator = None
        self.question_buttons = []

        self.setup_ui()

    def setup_ui(self):

        layout = QVBoxLayout(self)
       
        layout.setContentsMargins(35, 30, 35, 30)
        layout.setSpacing(15)

        title = QLabel("AI Quiz Generator")
        title.setStyleSheet("""
            font-size: 27px;
            font-weight: bold;
        """)
        layout.addWidget(title)

        description = QLabel(
            "Generate quizzes from your study materials and track your results."
        )
        description.setStyleSheet("font-size: 14px; color: gray;")
        layout.addWidget(description)

        # Quiz setup section

        self.setup_frame = QFrame()
        setup_frame = self.setup_frame
        setup_frame.setStyleSheet("""
            QFrame {
                background-color: #252525;
                border-radius: 10px;
                padding: 10px;
            }
        """)

        setup_layout = QVBoxLayout(setup_frame)

        self.material_label = QLabel("Study Material")

        setup_layout.addWidget(self.material_label)

        self.material_input = QTextEdit()
        self.material_input.setPlaceholderText(
            "Paste your notes, textbook material, or lecture content here..."
        )
        self.material_input.setMinimumHeight(150)

        if self.study_text:
            self.material_input.setPlainText(self.study_text)

        setup_layout.addWidget(self.material_input)

        load_button = QPushButton("Import Study File")
        load_button.clicked.connect(self.load_study_file)
        setup_layout.addWidget(load_button)

        # Quiz title

        setup_layout.addWidget(QLabel("Quiz Name"))

        self.title_input = QLineEdit()
        self.title_input.setPlaceholderText("Example: Biology Chapter 1")
        self.title_input.setText("Study Quiz")

        setup_layout.addWidget(self.title_input)

        # Difficulty

        setup_layout.addWidget(QLabel("Difficulty"))

        self.difficulty_input = QComboBox()
        self.difficulty_input.addItems([
            "Easy",
            "Medium",
            "Hard"
        ])

        setup_layout.addWidget(self.difficulty_input)

        # Number of questions

        setup_layout.addWidget(QLabel("Number of Questions"))

        self.question_count = QSpinBox()
        self.question_count.setRange(5, 30)
        self.question_count.setValue(10)

        setup_layout.addWidget(self.question_count)

        self.generate_button = QPushButton("Generate Quiz")
        self.generate_button.setMinimumHeight(42)
        self.generate_button.clicked.connect(self.generate_quiz)

        setup_layout.addWidget(self.generate_button)

        layout.addWidget(setup_frame)

        # Quiz area

        self.quiz_area = QWidget()
        quiz_layout = QVBoxLayout(self.quiz_area)

        self.progress_label = QLabel("Question 0 / 0")
        self.progress_label.setStyleSheet("font-size: 14px;")

        quiz_layout.addWidget(self.progress_label)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)

        quiz_layout.addWidget(self.progress_bar)

        self.question_label = QLabel("")
        self.question_label.setWordWrap(True)
        self.question_label.setMinimumHeight(100)
        self.question_label.setAlignment(
            Qt.AlignmentFlag.AlignLeft |
            Qt.AlignmentFlag.AlignVCenter
        )
        self.question_label.setStyleSheet("""
            QLabel {
                color: white;
                font-family: Arial;
                font-size: 21px;
                font-weight: bold;
                padding: 15px;
            }
        """)

        quiz_layout.addWidget(self.question_label)

        self.answer_group = QButtonGroup(self)

        for i in range(4):

            button = QRadioButton()
            button.setMinimumHeight(55)
            button.setStyleSheet("""
                QRadioButton {
                    color: white;
                    font-family: Arial;
                    font-size: 16px;
                    padding: 10px;
                    spacing: 12px;
                }

                QRadioButton::indicator {
                    width: 18px;
                    height: 18px;
                }
            """)

            self.answer_group.addButton(button, i)
            self.question_buttons.append(button)

            quiz_layout.addWidget(button)

        self.feedback_label = QLabel("")
        self.feedback_label.setWordWrap(True)
        self.feedback_label.setStyleSheet("""
            font-size: 14px;
            padding: 12px;
        """)

        quiz_layout.addWidget(self.feedback_label)

        self.submit_button = QPushButton("Submit Answer")
        self.submit_button.setMinimumHeight(42)
        self.submit_button.clicked.connect(self.submit_answer)

        quiz_layout.addWidget(self.submit_button)

        self.next_button = QPushButton("Next Question")
        self.next_button.setMinimumHeight(42)
        self.next_button.clicked.connect(self.next_question)
        self.next_button.setEnabled(False)

        quiz_layout.addWidget(self.next_button)

        self.quiz_area.hide()
        layout.addWidget(self.quiz_area, 1)

        # Quiz history

        self.history_title = QLabel("Recent Quiz Results")
        history_title = self.history_title
        history_title.setStyleSheet("""
            font-size: 18px;
            font-weight: bold;
            margin-top: 10px;
        """)

        layout.addWidget(history_title)

        self.history_label = QLabel("")
        self.history_label.setWordWrap(True)
        self.history_label.setStyleSheet("color: gray;")

        layout.addWidget(self.history_label)

        self.refresh_history()

    def load_study_file(self):

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Import Study Material",
            "",
            "Study Files (*.pdf *.docx *.pptx *.txt *.xlsx)"
        )

        if not file_path:
            return

        try:
            text = read_file(file_path)

            if not text.strip():
                QMessageBox.warning(
                    self,
                    "Empty File",
                    "No readable text was found in this file."
                )
                return

            self.material_input.setPlainText(text)

            QMessageBox.information(
                self,
                "File Imported",
                "Your study material has been imported."
            )

        except Exception as error:
            QMessageBox.critical(
                self,
                "Import Error",
                str(error)
            )

    def generate_quiz(self):

        study_text = self.material_input.toPlainText().strip()

        if len(study_text) < 30:
            QMessageBox.warning(
                self,
                "Missing Study Material",
                "Please enter or import some study material first."
            )
            return

        self.study_text = study_text

        self.quiz_title = self.title_input.text().strip() or "Study Quiz"
        self.difficulty = self.difficulty_input.currentText()

        number_of_questions = self.question_count.value()

        self.generate_button.setEnabled(False)
        self.generate_button.setText("Generating Quiz...")

        self.generator = QuizGenerator(
            study_text,
            number_of_questions,
            self.difficulty
        )

        self.generator.quiz_ready.connect(self.quiz_generated)
        self.generator.error_occurred.connect(self.generation_error)

        self.generator.start()

    def quiz_generated(self, result):

        try:
            # Remove possible markdown code fences.

            result = result.replace("```json", "")
            result = result.replace("```", "")
            result = result.strip()

            start = result.find("[")
            end = result.rfind("]")

            if start == -1 or end == -1:
                raise ValueError("The AI did not return a valid question list.")

            result = result[start:end + 1]

            try:
                questions = json.loads(result)
            except json.JSONDecodeError:
                # Try to extract the JSON array from the AI response
                start = result.find("[")
                end = result.rfind("]")

                if start == -1 or end == -1:
                    raise ValueError("The AI did not return a valid quiz. Please try again.")

                cleaned_result = result[start:end + 1]
                questions = json.loads(cleaned_result)

            if not isinstance(questions, list):
                raise ValueError("The generated quiz is not a question list.")

            valid_questions = []

            for question in questions:

                if not isinstance(question, dict):
                    continue

                question_text = question.get("question")
                options = question.get("options")
                correct_answer = question.get("correct_answer")
                explanation = question.get("explanation", "")

                if not isinstance(question_text, str):
                    continue

                if not isinstance(options, list) or len(options) != 4:
                    continue

                if not all(isinstance(option, str) for option in options):
                    continue

                if not isinstance(correct_answer, str):
                    continue

                if not any(
                    option.strip().lower() == correct_answer.strip().lower()
                    for option in options
                ):
                    continue

                valid_questions.append({
                    "question": question_text,
                    "options": options,
                    "correct_answer": correct_answer,
                    "explanation": explanation
                })

            if len(valid_questions) < 1:
                raise ValueError(
                    "No valid questions were generated. Try generating again."
                )

            self.questions = valid_questions
            self.current_question = 0
            self.score = 0

            self.generate_button.setEnabled(True)
            self.generate_button.setText("Generate Quiz")

            self.setup_frame.hide()
            self.history_title.hide()
            self.history_label.hide()

            self.quiz_area.show()
            self.show_question()

            self.setWindowTitle("AI Quiz - " + self.quiz_title)

        except Exception as error:

            self.generate_button.setEnabled(True)
            self.generate_button.setText("Generate Quiz")

            QMessageBox.critical(
                self,
                "Quiz Error",
                f"Could not process the generated quiz:\n\n{error}"
            )

    def generation_error(self, error):

        self.generate_button.setEnabled(True)
        self.generate_button.setText("Generate Quiz")

        QMessageBox.critical(
            self,
            "Generation Error",
            str(error)
        )

    def show_question(self):

        if not self.questions:
            return

        self.answered = False

        question = self.questions[self.current_question]

        self.progress_label.setText(
            f"Question {self.current_question + 1} / {len(self.questions)}"
        )

        percentage = int(
            (self.current_question / len(self.questions)) * 100
        )

        self.progress_bar.setValue(percentage)

        self.question_label.setText(question["question"])

        self.answer_group.setExclusive(False)

        for button in self.question_buttons:
            button.setChecked(False)

        self.answer_group.setExclusive(True)

        for i, option in enumerate(question["options"]):

            button = self.question_buttons[i]

            button.setText(option)
            button.setEnabled(True)

        self.feedback_label.setText("")

        self.submit_button.setEnabled(True)
        self.next_button.setEnabled(False)

        if self.current_question == len(self.questions) - 1:
            self.next_button.setText("Finish Quiz")
        else:
            self.next_button.setText("Next Question")

    def submit_answer(self):

        if self.answered:
            return

        selected_id = self.answer_group.checkedId()

        if selected_id == -1:
            QMessageBox.warning(
                self,
                "Choose an Answer",
                "Please select an answer first."
            )
            return

        question = self.questions[self.current_question]

        selected_answer = question["options"][selected_id]
        correct_answer = question["correct_answer"]

        if selected_answer.strip().lower() == correct_answer.strip().lower():

            self.score += 1

            self.feedback_label.setText(
                "Correct!\n\n" + question["explanation"]
            )

            self.feedback_label.setStyleSheet("""
                color: #4CAF50;
                font-size: 14px;
                padding: 12px;
            """)

        else:

            self.feedback_label.setText(
                f"Incorrect.\n\n"
                f"Correct answer: {correct_answer}\n\n"
                f"{question['explanation']}"
            )

            self.feedback_label.setStyleSheet("""
                color: #E57373;
                font-size: 14px;
                padding: 12px;
            """)

        self.answered = True

        for button in self.question_buttons:
            button.setEnabled(False)

        self.submit_button.setEnabled(False)
        self.next_button.setEnabled(True)

    def next_question(self):

        if not self.answered:
            return

        self.current_question += 1

        if self.current_question >= len(self.questions):
            self.finish_quiz()
            return

        self.show_question()

    def finish_quiz(self):

        total = len(self.questions)

        percentage = round((self.score / total) * 100)

        try:
            database.save_quiz_attempt(
                self.quiz_title,
                self.score,
                total,
                self.difficulty
            )

        except Exception as error:
            QMessageBox.warning(
                self,
                "Save Error",
                f"Your quiz finished, but the result could not be saved:\n{error}"
            )

        self.quiz_area.hide()

        self.setup_frame.show()
        self.history_title.show()
        self.history_label.show()

        self.refresh_history()

        if percentage >= 90:
            message = "Excellent work! You really understand this material."
        elif percentage >= 70:
            message = "Good job! Review the questions you missed."
        elif percentage >= 50:
            message = "You're making progress. Keep studying and try again."
        else:
            message = "Keep practicing. Reviewing your study material will help."

        QMessageBox.information(
            self,
            "Quiz Complete",
            f"Quiz: {self.quiz_title}\n\n"
            f"Score: {self.score} / {total}\n"
            f"Percentage: {percentage}%\n\n"
            f"{message}"
        )

        self.progress_bar.setValue(100)

    def refresh_history(self):

        try:
            attempts = database.get_quiz_attempts()

            if not attempts:
                self.history_label.setText("No quiz attempts yet.")
                return

            lines = []

            for title, score, total, difficulty, created_at in attempts:

                percentage = round((score / total) * 100) if total else 0

                lines.append(
                    f"{title} — {score}/{total} ({percentage}%) "
                    f"| {difficulty} | {created_at}"
                )

            self.history_label.setText("\n".join(lines))

        except Exception as error:
            self.history_label.setText(
                f"Could not load quiz history: {error}"
            )

# --------------------------------------------------
# MAIN APPLICATION
# --------------------------------------------------

class StudyAssistant(QMainWindow):

    def __init__(self):
        super().__init__()
        self.setWindowIcon(QIcon("app_icon.ico"))
        self.selected_image = None
        self.selected_document_text = None
        self.setWindowTitle("AI Study Assistant")
        self.resize(1200, 750)

        self.worker = None
        self.speech_worker = None
        self.conversation_id = None
        self.current_mode = "Tutor"
        self.voice_tutor_window = None
        self.flashcards_window = None

        database.initialize_database()

        self.messages = []

        # MAIN WINDOW

        main_widget = QWidget()
        main_layout = QHBoxLayout(main_widget)

        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # --------------------------------------------------
        # SIDEBAR
        # --------------------------------------------------

        sidebar = QFrame()
        sidebar.setFixedWidth(250)
        sidebar.setStyleSheet(
            "background-color: #171923;"
        )

        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setContentsMargins(12, 12, 12, 12)
        sidebar_layout.setSpacing(8)
        sidebar_layout.setAlignment(Qt.AlignTop)
        sidebar_layout.setContentsMargins(15, 20, 15, 20)

        logo = QLabel("AI Study Assistant")
        logo.setStyleSheet("""
            color: white;
            font-size: 19px;
            font-weight: bold;
        """)

        sidebar_layout.addWidget(logo)
        sidebar_layout.addSpacing(20)

        new_chat_button = QPushButton("+ New Chat")
        new_chat_button.clicked.connect(self.new_chat)
        quick_settings_button = QPushButton("⚙  Quick Settings")
        quick_settings_button.setCursor(Qt.PointingHandCursor)
        quick_settings_button.setFixedHeight(42)
        quick_settings_button.clicked.connect(self.show_quick_settings)

        sidebar_layout.addWidget(quick_settings_button)
        self.style_sidebar_button(new_chat_button)

        sidebar_layout.addWidget(new_chat_button)
        sidebar_layout.addSpacing(25)

        history_title = QLabel("RECENT CHATS")
        history_title.setStyleSheet("""
            color: #858da3;
            font-size: 11px;
            font-weight: bold;
        """)

        sidebar_layout.addWidget(history_title)

        self.history_layout = QVBoxLayout()
        self.history_layout.setSpacing(5)

        history_container = QWidget()
        history_container.setLayout(self.history_layout)

        history_scroll = QScrollArea()
        history_scroll.setWidgetResizable(True)
        history_scroll.setWidget(history_container)

        history_scroll.setStyleSheet("""
            QScrollArea {
                border: none;
                background-color: transparent;
            }
        """)

        sidebar_layout.addWidget(history_scroll)
        sidebar_layout.addStretch()

        sidebar_options = [
            
            "Flashcards",
            "Quizzes",
            "Coming Soon",
            "Coming Soon",
            "Coming Soon",
            
        ]

        for name in sidebar_options:

            button = QPushButton(name)

            self.style_sidebar_button(button)

            if name == "Flashcards":
                button.clicked.connect(self.open_flashcards)

            elif name == "Quizzes":
                button.clicked.connect(self.open_quizzes)

            elif name == "Study Materials":
                button.clicked.connect(self.open_study_materials)

            elif name == "Screen Tutor":
                button.clicked.connect(self.open_screen_tutor)

            elif name == "Study Planner":
                button.clicked.connect(self.open_study_planner)

            elif name == "Settings":
                button.clicked.connect(self.open_settings)

            sidebar_layout.addWidget(button)

        # --------------------------------------------------
        # CHAT AREA
        # --------------------------------------------------

        chat_area = QWidget()
        chat_area.setStyleSheet(
            "background-color: #222633;"
        )

        chat_layout = QVBoxLayout(chat_area)
        chat_layout.setContentsMargins(35, 25, 35, 25)

        # CHAT HEADER

        header_layout = QHBoxLayout()

        heading = QLabel("AI Study Assistant")
        heading.setStyleSheet("""
            color: white;
            font-size: 23px;
            font-weight: bold;
        """)

        self.voice_button = QPushButton("🎤")
        self.voice_button.setFixedSize(45, 40)
        self.voice_button.setToolTip("Start voice tutor")
        self.voice_button.setStyleSheet("""
            QPushButton {
                background-color: #303747;
                color: white;
                border: 1px solid #454d60;
                border-radius: 10px;
                font-size: 19px;
            }

            QPushButton:hover {
                background-color: #4778d0;
            }
        """)

        header_layout.addWidget(heading)
        header_layout.addStretch()

        self.voice_status_label = QLabel("")
        self.voice_status_label.setStyleSheet("""
            color: #8ab4f8;
            font-size: 12px;
        """)

        header_layout.addWidget(self.voice_status_label)
        header_layout.addWidget(self.voice_button)

        self.voice_button.clicked.connect(self.toggle_voice_input)
        chat_layout.addLayout(header_layout)

        subtitle = QLabel(
            "Your personal AI tutor • Powered by Gemma 3"
        )

        subtitle.setStyleSheet(
            "color: #8ab4f8; font-size: 12px;"
        )

        chat_layout.addWidget(subtitle)

        # --------------------------------------------------
        # MODE SELECTOR
        # --------------------------------------------------

        mode_layout = QHBoxLayout()

        mode_label = QLabel("AI Mode:")
        mode_label.setStyleSheet(
            "color: white; font-size: 13px;"
        )

        self.mode_selector = QComboBox()

        self.mode_selector.addItems([
            "Tutor",
            "Study",
            "General Assistant"
        ])

        self.mode_selector.setMinimumWidth(190)
        self.mode_selector.setMinimumHeight(38)

        self.mode_selector.setStyleSheet("""
            QComboBox {
                background-color: #303747;
                color: white;
                border: 1px solid #454d60;
                border-radius: 8px;
                padding: 7px;
            }

            QComboBox QAbstractItemView {
                background-color: #303747;
                color: white;
                selection-background-color: #4778d0;
            }
        """)

        self.mode_selector.currentTextChanged.connect(
            self.change_mode
        )

        mode_layout.addWidget(mode_label)
        mode_layout.addWidget(self.mode_selector)
        mode_layout.addStretch()

        chat_layout.addLayout(mode_layout)
        chat_layout.addSpacing(10)

        # --------------------------------------------------
        # CHAT HISTORY
        # --------------------------------------------------

        self.chat_history = QTextEdit()
        self.chat_history.setReadOnly(True)

        self.chat_history.setStyleSheet("""
            QTextEdit {
                background-color: #222633;
                color: white;
                border: none;
                font-size: 15px;
                padding: 15px;
            }
        """)

        chat_layout.addWidget(self.chat_history)

        # --------------------------------------------------
        # MESSAGE INPUT
        # --------------------------------------------------
        # IMAGE PREVIEW

        self.image_preview = QLabel()
        self.image_preview.setFixedSize(120, 100)
        self.image_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.image_preview.setStyleSheet("""
            background-color: #303747;
            border: 1px solid #454d60;
            border-radius: 10px;
        """)
        self.image_preview.hide()

        chat_layout.addWidget(self.image_preview)
        input_layout = QHBoxLayout()

        self.message_input = QLineEdit()
        self.image_button = QPushButton("📎")
        self.image_button.setFixedSize(45, 40)
        self.image_button.setToolTip("Upload an image")
        self.image_button.setStyleSheet("""
            QPushButton {
                background-color: #303747;
                color: white;
                border: 1px solid #454d60;
                border-radius: 10px;
                font-size: 18px;
            }

            QPushButton:hover {
                background-color: #4778d0;
            }
        """)
        self.message_input.setPlaceholderText(
            "Ask me anything..."
        )

        self.message_input.setMinimumHeight(50)

        self.message_input.setStyleSheet("""
            QLineEdit {
                background-color: #303747;
                color: white;
                border: 1px solid #454d60;
                border-radius: 12px;
                padding: 12px;
                font-size: 15px;
            }
        """)

        self.message_input.returnPressed.connect(
            self.send_message
        )

        self.send_button = QPushButton("Send")
        self.send_button.setMinimumHeight(48)
        self.send_button.setFixedWidth(85)

        self.send_button.clicked.connect(
            self.send_message
        )

        self.send_button.setStyleSheet("""
            QPushButton {
                background-color: #4778d0;
                color: white;
                border: none;
                border-radius: 10px;
                font-weight: bold;
            }

            QPushButton:hover {
                background-color: #598ce8;
            }

            QPushButton:disabled {
                background-color: #454d60;
            }
        """)

        input_layout.addWidget(self.message_input)
        input_layout.addWidget(self.image_button)
        input_layout.addWidget(self.send_button)
        self.image_button.clicked.connect(self.upload_image)
        chat_layout.addLayout(input_layout)

        # --------------------------------------------------
        # MAIN TAB SYSTEM
        # --------------------------------------------------

        main_layout.addWidget(sidebar)

        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.setMovable(True)
        self.tabs.setTabsClosable(False)

        self.tabs.setStyleSheet("""
            QTabWidget::pane {
                background-color: #222633;
                border: none;
            }

            QTabBar::tab {
                background-color: #171923;
                color: #aeb6c8;
                padding: 12px 22px;
                margin-right: 2px;
                border: none;
            }

            QTabBar::tab:selected {
                background-color: #303747;
                color: white;
                border-bottom: 3px solid #4778d0;
            }

            QTabBar::tab:hover {
                background-color: #303747;
            }
        """)

        self.tabs.addTab(chat_area, "Chat")

        self.feature_tabs = {}

        main_layout.addWidget(self.tabs)

        self.setCentralWidget(main_widget)

        # LOAD PREVIOUS CHATS

        self.refresh_chat_list()

        self.new_chat()

    # --------------------------------------------------
    # OPEN VOICE TUTOR
    # --------------------------------------------------
    # --------------------------------------------------
# TAB MANAGEMENT
# --------------------------------------------------
    def show_quick_settings(self):
        menu = QMenu(self)
        menu.setStyleSheet("""
            QMenu {
                background-color: #111827;
                color: #E5E7EB;
                border: 1px solid #334155;
                border-radius: 12px;
                padding: 8px;
                font-size: 13px;
            }

            QMenu::item {
                padding: 11px 28px 11px 14px;
                border-radius: 7px;
                margin: 2px;
            }

            QMenu::item:selected {
                background-color: #263B65;
                color: #FFFFFF;
            }

            QMenu::separator {
                height: 1px;
                background: #334155;
                margin: 6px 10px;
            }

            QMenu::right-arrow {
                width: 8px;
                height: 8px;
            }
        """)
        # Chat mode submenu
        mode_menu = menu.addMenu("Chat Mode")

        for mode in ["Tutor", "Study", "General Assistant"]:
            action = mode_menu.addAction(mode)
            action.triggered.connect(
                lambda checked=False, selected_mode=mode:
                self.mode_selector.setCurrentText(selected_mode)
            )

        menu.addSeparator()
        
        # Current AI model
        model_action = menu.addAction("AI Model: gemma3:4b")
        model_action.setEnabled(False)

        menu.addSeparator()

        # Start a new conversation
        new_chat_action = menu.addAction("＋  New Chat")
        new_chat_action.triggered.connect(self.new_chat)

        menu.exec(
            self.mapToGlobal(
                self.rect().center()
            )
        )
    def open_feature_tab(self, key, title, widget):

        # Check whether this tab already exists
        if key in self.feature_tabs:

            existing_widget = self.feature_tabs[key]

            self.tabs.setCurrentWidget(existing_widget)
            return

        # Create a new tab
        self.feature_tabs[key] = widget

        self.tabs.addTab(widget, title)

        self.tabs.setCurrentWidget(widget)


    # --------------------------------------------------
    # FLASHCARDS TAB
    # --------------------------------------------------
    def open_flashcards(self):

        if "flashcards" not in self.feature_tabs:

            self.flashcards_window = FlashcardsWindow()

            self.open_feature_tab(
                "flashcards",
                "Flashcards",
                self.flashcards_window
            )

        else:
            self.flashcards_window.refresh_decks()

            self.tabs.setCurrentWidget(
                self.flashcards_window
            )


    # --------------------------------------------------
    # QUIZZES TAB
    # --------------------------------------------------

    def open_quizzes(self):

        if "quizzes" not in self.feature_tabs:

            self.quiz_window = QuizWindow(
                self.selected_document_text or ""
            )

            self.open_feature_tab(
                "quizzes",
                "Quizzes",
                self.quiz_window
            )

        else:
            self.tabs.setCurrentWidget(
                self.quiz_window
            )
    
    

    # --------------------------------------------------
    # VOICE TUTOR TAB
    # --------------------------------------------------

    def open_voice_tutor(self):

        if "voice" not in self.feature_tabs:

            self.voice_tutor_window = VoiceTutorWindow()

            self.voice_tutor_window.text_recognized.connect(
                self.handle_voice_text
            )

            self.open_feature_tab(
                "voice",
                "Voice Tutor",
                self.voice_tutor_window
            )

        else:
            self.tabs.setCurrentWidget(
                self.voice_tutor_window
            )
    def handle_voice_text(self, text):
        # Stop listening after recognizing the question
        if self.speech_worker is not None:
            self.speech_worker.stop()

        self.message_input.setText(text)
        self.send_message()
    # --------------------------------------------------
    # SIDEBAR BUTTON STYLE
    # --------------------------------------------------

    def style_sidebar_button(self, button):

        button.setCursor(
            Qt.CursorShape.PointingHandCursor
        )

        button.setStyleSheet("""
            QPushButton {
                color: #d1d5e0;
                background-color: transparent;
                border: none;
                border-radius: 7px;
                padding: 10px;
                text-align: left;
            }

            QPushButton:hover {
                background-color: #303747;
                color: white;
            }
        """)

    # --------------------------------------------------
    # CREATE AI MESSAGE HISTORY
    # --------------------------------------------------

    def reset_messages(self):

        self.messages = [
            {
                "role": "system",
                "content": MODE_PROMPTS[self.current_mode]
            }
        ]


    # --------------------------------------------------
    # BUILD AI CONVERSATION CONTEXT
    # --------------------------------------------------

    def get_ai_context(self):
        # Keep the system instructions plus the 20 most recent
        # conversation messages (about 10 back-and-forth turns).
        # The full conversation remains saved in the database.
        system_message = self.messages[0]

        recent_messages = self.messages[1:][-20:]

        return [system_message] + recent_messages

    # --------------------------------------------------
    # CHANGE AI MODE
    # --------------------------------------------------

    def change_mode(self, mode):

        if self.worker is not None:
            return

        self.current_mode = mode

        if self.conversation_id is not None:

            connection = database.connect()
            cursor = connection.cursor()

            cursor.execute("""
                UPDATE conversations
                SET mode = ?
                WHERE id = ?
            """, (mode, self.conversation_id))

            connection.commit()
            connection.close()

        # Update system prompt
        self.reset_messages()

        # Reload previous conversation messages
        if self.conversation_id is not None:

            saved_messages = database.get_messages(
                self.conversation_id
            )

            for role, content in saved_messages:

                self.messages.append({
                    "role": role,
                    "content": content
                })

    # --------------------------------------------------
    # DISPLAY MESSAGE
    # --------------------------------------------------

    def add_message(self, sender, message, color):

        safe_message = html.escape(message)
        safe_message = safe_message.replace(
            "\n", "<br>"
        )

        self.chat_history.append(
            f'<p style="color:{color};">'
            f'<b>{sender}:</b><br>{safe_message}</p>'
        )

    # --------------------------------------------------
    # NEW CHAT
    # --------------------------------------------------

    def new_chat(self):

        if self.worker is not None:
            return

        self.current_mode = "Tutor"

        self.mode_selector.blockSignals(True)
        self.mode_selector.setCurrentText("Tutor")
        self.mode_selector.blockSignals(False)

        self.conversation_id = database.create_conversation()

        self.reset_messages()

        self.chat_history.clear()
        self.message_input.clear()

        self.refresh_chat_list()

    # --------------------------------------------------
    # REFRESH CHAT LIST
    # --------------------------------------------------

    def refresh_chat_list(self):

        while self.history_layout.count():

            item = self.history_layout.takeAt(0)

            if item.widget():
                item.widget().deleteLater()

        conversations = database.get_conversations()

        for conversation in conversations:

            chat_id, title, created_at = conversation

            row = QWidget()

            row_layout = QHBoxLayout(row)

            row_layout.setContentsMargins(0, 0, 0, 0)
            row_layout.setSpacing(3)

            button = QPushButton(title)
            button.setToolTip(title)

            self.style_sidebar_button(button)

            button.clicked.connect(
                lambda checked=False, cid=chat_id:
                self.load_conversation(cid)
            )

            delete_button = QPushButton("🗑")
            delete_button.setFixedWidth(32)

            delete_button.setStyleSheet("""
                QPushButton {
                    color: #999eae;
                    background-color: transparent;
                    border: none;
                    border-radius: 6px;
                }

                QPushButton:hover {
                    background-color: #703b43;
                    color: white;
                }
            """)

            delete_button.clicked.connect(
                lambda checked=False, cid=chat_id:
                self.delete_chat(cid)
            )

            row_layout.addWidget(button)
            row_layout.addWidget(delete_button)

            self.history_layout.addWidget(row)

    # --------------------------------------------------
    # LOAD SAVED CONVERSATION
    # --------------------------------------------------

    def load_conversation(self, conversation_id):

        if self.worker is not None:
            return

        connection = database.connect()
        cursor = connection.cursor()

        cursor.execute("""
            SELECT mode
            FROM conversations
            WHERE id = ?
        """, (conversation_id,))

        result = cursor.fetchone()

        connection.close()

        if result is None:
            return

        saved_mode = result[0] or "Tutor"

        self.conversation_id = conversation_id
        self.current_mode = saved_mode

        self.mode_selector.blockSignals(True)
        self.mode_selector.setCurrentText(saved_mode)
        self.mode_selector.blockSignals(False)

        self.reset_messages()

        self.chat_history.clear()

        saved_messages = database.get_messages(
            conversation_id
        )

        for role, content in saved_messages:

            self.messages.append({
                "role": role,
                "content": content
            })

            if role == "user":
                self.add_message(
                    "You", content, "#8ab4f8"
                )

            elif role == "assistant":
                self.add_message(
                    "AI", content, "#ffffff"
                )

    # --------------------------------------------------
    # DELETE CONVERSATION
    # --------------------------------------------------

    def delete_chat(self, conversation_id):

        if self.worker is not None:
            return

        answer = QMessageBox.question(
            self,
            "Delete Conversation",
            "Are you sure you want to permanently delete this conversation?",
            QMessageBox.StandardButton.Yes |
            QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No
        )

        if answer != QMessageBox.StandardButton.Yes:
            return

        database.delete_conversation(conversation_id)

        if self.conversation_id == conversation_id:

            self.conversation_id = None
            self.new_chat()

        self.refresh_chat_list()

    # --------------------------------------------------
    # SEND MESSAGE
    # --------------------------------------------------


    
    def send_message(self):

        if self.worker is not None:
            return

        message = self.message_input.text().strip()

        if not message and not self.selected_image and not self.selected_document_text:
            return

        if self.conversation_id is None:
            return

        if not message:
            if self.selected_image:
                message = "Please explain what is shown in this image."
            else:
                message = "Please summarize and explain this document."

        self.add_message(
            "You", message, "#8ab4f8"
        )

        user_message = {
            "role": "user",
            "content": message
        }

        # Attach image
        if self.selected_image:
            user_message["images"] = [self.selected_image]

        # Attach extracted document text
        if self.selected_document_text:
            user_message["content"] += (
                "\n\nHere is the uploaded document's content:\n\n"
                + self.selected_document_text[:30000]
            )

        self.messages.append(user_message)

        database.save_message(
            self.conversation_id,
            "user",
            message
        )

        saved_messages = database.get_messages(
            self.conversation_id
        )

        if len(saved_messages) == 1:
            title = message[:35]

            if len(message) > 35:
                title += "..."

            database.update_conversation_title(
                self.conversation_id,
                title
            )

            self.refresh_chat_list()

        self.message_input.clear()

        self.selected_image = None
        self.selected_document_text = None

        self.image_preview.clear()
        self.image_preview.hide()

        self.send_button.setEnabled(False)
        self.message_input.setEnabled(False)
        self.mode_selector.setEnabled(False)

        self.chat_history.append(
            '<p style="color:#a0a5b5;">AI is thinking...</p>'
        )

        self.worker = ChatWorker(
            self.get_ai_context()
        )

        self.worker.response_ready.connect(
            self.receive_response
        )

        self.worker.error_occurred.connect(
            self.receive_error
        )

        self.worker.finished.connect(
            self.worker_finished
        )

        self.worker.start()

        
    def upload_image(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select File",
            "",
            "Supported Files (*.png *.jpg *.jpeg *.webp *.pdf *.docx *.pptx *.txt *.xlsx)"
        )

        if not file_path:
            return

        self.selected_image = None
        self.selected_document_text = None

        extension = os.path.splitext(file_path)[1].lower()

        if extension in [".png", ".jpg", ".jpeg", ".webp"]:
            self.selected_image = file_path

            pixmap = QPixmap(file_path)

            self.image_preview.setPixmap(
                pixmap.scaled(
                    QSize(110, 90),
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation
                )
            )

        else:
            try:
                self.selected_document_text = read_file(file_path)

                self.image_preview.setPixmap(QPixmap())
                self.image_preview.setText(
                    "📄 " + os.path.basename(file_path)
                )

            except Exception as error:
                QMessageBox.warning(
                    self,
                    "File Error",
                    str(error)
                )
                return

        self.image_preview.show()
        print("Selected file:", file_path)



    def toggle_voice_input(self):
        # Stop listening if already active
        if self.speech_worker is not None:
            self.voice_status_label.setText("Stopping...")
            self.speech_worker.stop()
            self.voice_button.setEnabled(False)
            return

        # Start listening
        self.speech_worker = SpeechWorker()

        self.speech_worker.status_changed.connect(
            self.voice_status_label.setText
        )

        self.speech_worker.text_recognized.connect(
            self.handle_voice_text
        )

        self.speech_worker.error_occurred.connect(
            self.voice_status_label.setText
        )

        self.speech_worker.finished.connect(
            self.voice_listening_finished
        )

        self.voice_button.setText("■")
        self.voice_button.setToolTip("Stop listening")

        self.speech_worker.start()
    def voice_listening_finished(self):
        self.speech_worker = None
        self.voice_status_label.setText("Ready")
        self.voice_button.setText("🎤")
        self.voice_button.setToolTip("Start listening")
        self.voice_button.setEnabled(True)
    # --------------------------------------------------
    # REMOVE THINKING INDICATOR
    # --------------------------------------------------

    def remove_thinking_message(self):

        cursor = self.chat_history.textCursor()

        cursor.movePosition(
            cursor.MoveOperation.End
        )

        cursor.select(
            cursor.SelectionType.BlockUnderCursor
        )

        cursor.removeSelectedText()
        cursor.deleteChar()

    # --------------------------------------------------
    # RECEIVE AI RESPONSE
    # --------------------------------------------------

    def receive_response(self, response):

        self.remove_thinking_message()

        self.add_message(
            "AI", response, "#ffffff"
        )

        self.messages.append({
            "role": "assistant",
            "content": response
        })

        database.save_message(
            self.conversation_id,
            "assistant",
            response
        )

    # --------------------------------------------------
    # HANDLE ERRORS
    # --------------------------------------------------

    def receive_error(self, error):

        self.remove_thinking_message()

        self.add_message(
            "Error", error, "#ff7777"
        )

        if self.messages and self.messages[-1]["role"] == "user":
            self.messages.pop()

        connection = database.connect()
        cursor = connection.cursor()

        cursor.execute("""
            DELETE FROM messages
            WHERE id = (
                SELECT MAX(id)
                FROM messages
                WHERE conversation_id = ?
            )
            AND role = 'user'
        """, (self.conversation_id,))

        connection.commit()
        connection.close()

    # --------------------------------------------------
    # WORKER FINISHED
    # --------------------------------------------------

    def worker_finished(self):

        self.worker = None

        self.send_button.setEnabled(True)
        self.message_input.setEnabled(True)
        self.mode_selector.setEnabled(True)

        self.message_input.setFocus()
    # --------------------------------------------------
    # PLACEHOLDER TABS
    # --------------------------------------------------

    def open_placeholder_tab(self, key, title, description):

        if key in self.feature_tabs:
            self.tabs.setCurrentWidget(
                self.feature_tabs[key]
            )
            return

        page = QWidget()
        layout = QVBoxLayout(page)

        heading = QLabel(title)
        heading.setStyleSheet("""
            color: white;
            font-size: 26px;
            font-weight: bold;
        """)

        description_label = QLabel(description)
        description_label.setStyleSheet("""
            color: #aeb6c8;
            font-size: 15px;
        """)

        layout.addWidget(heading)
        layout.addWidget(description_label)
        layout.addStretch()

        self.open_feature_tab(key, title, page)




    def open_settings(self):
        self.open_placeholder_tab(
            "settings",
            "Settings",
            "Customize your AI Study Assistant here."
        )


# --------------------------------------------------
# FUTURISTIC DESIGN SYSTEM
# --------------------------------------------------

def apply_futuristic_theme(app):

    app.setStyle("Fusion")

    app.setStyleSheet("""
        /* MAIN APPLICATION */

        QWidget {
            color: #E8ECF8;
            font-family: "Segoe UI";
            font-size: 13px;
        }

        QMainWindow {
            background-color: #090D18;
        }

        /* PANELS */

        QFrame {
            background-color: #111827;
            border: 1px solid #202B40;
            border-radius: 12px;
        }

        /* BUTTONS */

        QPushButton {
            background-color: #18243A;
            color: #DCE7FF;
            border: 1px solid #293B5C;
            border-radius: 9px;
            padding: 10px 16px;
            font-weight: 600;
        }

        QPushButton:hover {
            background-color: #243A60;
            border: 1px solid #548BFF;
            color: white;
        }

        QPushButton:pressed {
            background-color: #31528A;
        }

        QPushButton:disabled {
            background-color: #151C2A;
            color: #59657A;
            border: 1px solid #202A3B;
        }

        /* TEXT INPUTS */

        QLineEdit, QTextEdit {
            background-color: #101827;
            color: #F0F4FF;
            border: 1px solid #293852;
            border-radius: 10px;
            padding: 12px;
            selection-background-color: #4778D0;
        }

        QLineEdit:focus, QTextEdit:focus {
            border: 1px solid #648FFF;
            background-color: #131E31;
        }

        /* DROPDOWNS */

        QComboBox, QSpinBox {
            background-color: #151F32;
            color: white;
            border: 1px solid #30415F;
            border-radius: 8px;
            padding: 9px;
        }

        QComboBox:hover, QSpinBox:hover {
            border: 1px solid #648FFF;
        }

        QComboBox QAbstractItemView {
            background-color: #151F32;
            color: white;
            border: 1px solid #30415F;
            selection-background-color: #31528A;
            padding: 5px;
        }

        /* RADIO BUTTONS */

        QRadioButton {
            color: #DCE7FF;
            spacing: 10px;
            padding: 6px;
        }

        QRadioButton::indicator {
            width: 17px;
            height: 17px;
        }

        QRadioButton::indicator:checked {
            background-color: #648FFF;
            border: 3px solid #648FFF;
            border-radius: 8px;
        }

        QRadioButton::indicator:unchecked {
            background-color: #151F32;
            border: 2px solid #536581;
            border-radius: 8px;
        }

        /* TABS */

        QTabWidget::pane {
            background-color: #0C1220;
            border: 1px solid #202D43;
            border-radius: 10px;
            top: -1px;
        }

        QTabBar::tab {
            background-color: #101827;
            color: #8795AF;
            padding: 13px 24px;
            margin-right: 4px;
            border: 1px solid #202D43;
            border-bottom: none;
            border-top-left-radius: 9px;
            border-top-right-radius: 9px;
        }

        QTabBar::tab:selected {
            background-color: #1B2B48;
            color: #FFFFFF;
            border-bottom: 3px solid #648FFF;
        }

        QTabBar::tab:hover {
            background-color: #1B2940;
            color: white;
        }

        /* PROGRESS BARS */

        QProgressBar {
            background-color: #19243A;
            color: white;
            border: none;
            border-radius: 6px;
            height: 13px;
            text-align: center;
        }

        QProgressBar::chunk {
            background-color: #648FFF;
            border-radius: 6px;
        }

        /* SCROLLBARS */

        QScrollBar:vertical {
            background-color: #0C1220;
            width: 9px;
            margin: 0;
            border: none;
        }

        QScrollBar::handle:vertical {
            background-color: #344766;
            border-radius: 4px;
            min-height: 30px;
        }

        QScrollBar::handle:vertical:hover {
            background-color: #648FFF;
        }

        QScrollBar::add-line:vertical,
        QScrollBar::sub-line:vertical {
            height: 0;
        }

        QScrollBar:horizontal {
            background-color: #0C1220;
            height: 9px;
            border: none;
        }

        QScrollBar::handle:horizontal {
            background-color: #344766;
            border-radius: 4px;
        }

        /* SCROLL AREAS */

        QScrollArea {
            background-color: transparent;
            border: none;
        }

        /* TOOLTIPS */

        QToolTip {
            background-color: #1B2940;
            color: white;
            border: 1px solid #648FFF;
            padding: 7px;
            border-radius: 5px;
        }
    """)


# --------------------------------------------------
# START APPLICATION
# --------------------------------------------------

app = QApplication(sys.argv)

if not check_ollama_installation():
    sys.exit()

if not check_ollama_model():
    sys.exit()

apply_futuristic_theme(app)

window = StudyAssistant()
window.setMinimumSize(1100, 700)
window.resize(1450, 900)
window.show()

sys.exit(app.exec())
