
import sqlite3

DATABASE_NAME = "study_assistant.db"


def connect():
    return sqlite3.connect(DATABASE_NAME)


def initialize_database():
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS conversations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            mode TEXT DEFAULT 'Tutor',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS messages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            conversation_id INTEGER NOT NULL,
            role TEXT NOT NULL,
            content TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (conversation_id)
                REFERENCES conversations(id)
        )
    """)

    # Flashcard decks
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS flashcard_decks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # Individual flashcards
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS flashcards (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            deck_id INTEGER NOT NULL,
            front TEXT NOT NULL,
            back TEXT NOT NULL,
            known INTEGER DEFAULT 0,
            FOREIGN KEY (deck_id)
                REFERENCES flashcard_decks(id)
                ON DELETE CASCADE
        )
    """)

    # Add mode column to older databases
    cursor.execute("PRAGMA table_info(conversations)")
    columns = [column[1] for column in cursor.fetchall()]

    if "mode" not in columns:
        cursor.execute("""
            ALTER TABLE conversations
            ADD COLUMN mode TEXT DEFAULT 'Tutor'
        """)

    connection.commit()
    connection.close()


# --------------------------------------------------
# CONVERSATIONS
# --------------------------------------------------

def create_conversation(title="New Chat"):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute(
        "INSERT INTO conversations (title) VALUES (?)",
        (title,)
    )

    conversation_id = cursor.lastrowid

    connection.commit()
    connection.close()

    return conversation_id


def save_message(conversation_id, role, content):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        INSERT INTO messages (conversation_id, role, content)
        VALUES (?, ?, ?)
    """, (conversation_id, role, content))

    connection.commit()
    connection.close()


def get_conversations():
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        SELECT id, title, created_at
        FROM conversations
        ORDER BY id DESC
    """)

    conversations = cursor.fetchall()
    connection.close()

    return conversations


def get_messages(conversation_id):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        SELECT role, content
        FROM messages
        WHERE conversation_id = ?
        ORDER BY id ASC
    """, (conversation_id,))

    messages = cursor.fetchall()
    connection.close()

    return messages


def update_conversation_title(conversation_id, title):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        UPDATE conversations
        SET title = ?
        WHERE id = ?
    """, (title, conversation_id))

    connection.commit()
    connection.close()


def delete_conversation(conversation_id):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute(
        "DELETE FROM messages WHERE conversation_id = ?",
        (conversation_id,)
    )

    cursor.execute(
        "DELETE FROM conversations WHERE id = ?",
        (conversation_id,)
    )

    connection.commit()
    connection.close()


# --------------------------------------------------
# FLASHCARD DECKS
# --------------------------------------------------

def create_flashcard_deck(title):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        INSERT INTO flashcard_decks (title)
        VALUES (?)
    """, (title,))

    deck_id = cursor.lastrowid

    connection.commit()
    connection.close()

    return deck_id


def get_flashcard_decks():
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        SELECT
            d.id,
            d.title,
            COUNT(f.id),
            SUM(CASE WHEN f.known = 1 THEN 1 ELSE 0 END)
        FROM flashcard_decks d
        LEFT JOIN flashcards f ON d.id = f.deck_id
        GROUP BY d.id
        ORDER BY d.id DESC
    """)

    decks = cursor.fetchall()
    connection.close()

    return decks


def delete_flashcard_deck(deck_id):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute(
        "DELETE FROM flashcards WHERE deck_id = ?",
        (deck_id,)
    )

    cursor.execute(
        "DELETE FROM flashcard_decks WHERE id = ?",
        (deck_id,)
    )

    connection.commit()
    connection.close()


# --------------------------------------------------
# INDIVIDUAL FLASHCARDS
# --------------------------------------------------

def add_flashcard(deck_id, front, back):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        INSERT INTO flashcards (deck_id, front, back)
        VALUES (?, ?, ?)
    """, (deck_id, front, back))

    connection.commit()
    connection.close()


def get_flashcards(deck_id):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        SELECT id, front, back, known
        FROM flashcards
        WHERE deck_id = ?
        ORDER BY id ASC
    """, (deck_id,))

    cards = cursor.fetchall()
    connection.close()

    return cards


def update_flashcard_progress(card_id, known):
    connection = connect()
    cursor = connection.cursor()

    cursor.execute("""
        UPDATE flashcards
        SET known = ?
        WHERE id = ?
    """, (1 if known else 0, card_id))

    connection.commit()
    connection.close()
def save_quiz_attempt(title, score, total_questions, difficulty):
    conn = connect()
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS quiz_attempts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            score INTEGER NOT NULL,
            total_questions INTEGER NOT NULL,
            difficulty TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cursor.execute("""
        INSERT INTO quiz_attempts
        (title, score, total_questions, difficulty)
        VALUES (?, ?, ?, ?)
    """, (title, score, total_questions, difficulty))

    conn.commit()
    conn.close()


def get_quiz_attempts():
    conn = connect()
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS quiz_attempts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            score INTEGER NOT NULL,
            total_questions INTEGER NOT NULL,
            difficulty TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cursor.execute("""
        SELECT title, score, total_questions, difficulty, created_at
        FROM quiz_attempts
        ORDER BY id DESC
        LIMIT 20
    """)

    results = cursor.fetchall()
    conn.close()
    return results