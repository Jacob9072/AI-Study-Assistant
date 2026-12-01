
import speech_recognition as sr

recognizer = sr.Recognizer()

print("Testing microphone...")
print("Speak something after the microphone activates.")

try:
    with sr.Microphone() as source:
        recognizer.adjust_for_ambient_noise(source, duration=1)
        print("Listening...")
        audio = recognizer.listen(source, timeout=5, phrase_time_limit=10)

    print("Converting speech to text...")
    text = recognizer.recognize_google(audio)

    print("You said:", text)

except sr.WaitTimeoutError:
    print("No speech detected.")

except sr.UnknownValueError:
    print("Couldn't understand the audio.")

except sr.RequestError as error:
    print("Speech recognition service error:", error)

except Exception as error:
    print("Microphone error:", error)
