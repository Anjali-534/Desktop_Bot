# main.py
import os
import webbrowser
import time
import aiml
import speech_recognition as sr
import win32com.client

# ----------------- CONFIGURATION -----------------
AIML_DIR = "aiml"
BRAIN_FILE = "brain.brn"

# Map friendly site/app names -> what to open (URL or executable path)
COMMAND_MAP = {
    "youtube": "https://www.youtube.com",
    "google": "https://www.google.com",
    "wikipedia": "https://www.wikipedia.org",
    "stackoverflow": "https://stackoverflow.com",
    "notepad": "notepad.exe",
    "calculator": "calc.exe",
    # add more mappings here
    # "spotify": r"C:\Path\To\Spotify.exe"
}

# ----------------- INIT TTS -----------------
speaker = win32com.client.Dispatch("SAPI.SpVoice")
# Optional: list voices
# voices = speaker.GetVoices()
# for i in range(voices.Count): print(i, voices.Item(i).GetDescription())
# speaker.Voice = voices.Item(1)  # change index to choose different voice

def say(text):
    """Speak and print (for debugging)."""
    print("Jarvis:", text)
    try:
        speaker.Speak(text)
    except Exception as e:
        print("TTS error:", e)

# ----------------- INIT AIML KERNEL -----------------
kernel = aiml.Kernel()

# If brain file exists, load it (fast). Otherwise learn AIML files.
if os.path.exists(BRAIN_FILE):
    print("Loading brain from", BRAIN_FILE)
    kernel.loadBrain(BRAIN_FILE)
else:
    # load startup.xml to learn the listed .aiml files
    startup_path = os.path.join(AIML_DIR, "startup.xml")
    if not os.path.exists(startup_path):
        raise FileNotFoundError(f"Missing {startup_path}. Create the AIML folder and startup.xml.")
    print("Learning AIML files from startup.xml ...")
    kernel.learn(startup_path)
    # standard AIML startup magic phrase (used by many AIML setups) - ask kernel to LOAD AIML B
    kernel.respond("LOAD AIML B")
    print("Saving brain to", BRAIN_FILE)
    kernel.saveBrain(BRAIN_FILE)

# ----------------- SPEECH RECOGNITION -----------------
recognizer = sr.Recognizer()

def listen_once(timeout=8, phrase_time_limit=6):
    """
    Listen from microphone and return recognized text (or empty string on failure).
    """
    with sr.Microphone() as source:
        # adjust for ambient noise for short time
        recognizer.adjust_for_ambient_noise(source, duration=0.6)
        print("Listening...")
        try:
            audio = recognizer.listen(source, timeout=timeout, phrase_time_limit=phrase_time_limit)
        except sr.WaitTimeoutError:
            print("Listening timed out waiting for phrase.")
            return ""
    try:
        text = recognizer.recognize_google(audio, language="en-IN")
        print("You:", text)
        return text
    except sr.UnknownValueError:
        print("Speech not understood")
        return ""
    except sr.RequestError as e:
        print("Speech recognition service error:", e)
        return ""

def handle_open_command(target_raw):
    """
    Process a CMD_OPEN command target string.
    - If mapping exists in COMMAND_MAP -> open mapped URL or exe.
    - Else if target looks like a URL -> open in browser.
    - Else do a Google search.
    """
    target = target_raw.strip().lower()
    print("Open command target:", target)

    # mapped name
    if target in COMMAND_MAP:
        val = COMMAND_MAP[target]
        try:
            if val.startswith("http"):
                webbrowser.open(val)
            else:
                os.startfile(val)
            say(f"Opening {target}")
            return
        except Exception as e:
            say(f"Sorry, couldn't open {target}. {e}")
            return

    # direct URL (user may say "open example dot com" - we won't transform that here)
    if target.startswith("http") or ("." in target and " " not in target):
        url = target if target.startswith("http") else "https://" + target
        webbrowser.open(url)
        say(f"Opening {url}")
        return

    # fallback: search on Google
    search_url = "https://www.google.com/search?q=" + target.replace(" ", "+")
    webbrowser.open(search_url)
    say(f"Searching Google for {target}")

# ----------------- MAIN LOOP -----------------
def main_loop():
    say("Jarvis online. I am listening.")

    while True:
        text = listen_once()
        if not text:
            # if nothing recognized, continue listening
            continue

        # quick local exit commands
        lower = text.strip().lower()
        if lower in ("exit", "quit", "bye", "shutdown"):
            say("Goodbye. Shutting down.")
            break

        # AIML expects uppercase by convention, so convert
        aiml_input = text.upper()
        response = kernel.respond(aiml_input).strip()

        # If AIML returns a CMD_OPEN instruction we parse and execute it
        if response.upper().startswith("CMD_OPEN"):
            # response is "CMD_OPEN <target>"
            parts = response.split(None, 1)
            if len(parts) > 1:
                handle_open_command(parts[1])
            else:
                say("I didn't catch what to open. Please say again.")
            continue

        # Otherwise just speak AIML response
        if response:
            say(response)
        else:
            # If kernel didn't respond, provide a fallback
            say("I didn't understand that. Try saying 'open youtube' or 'open notepad'.")

if __name__ == "__main__":
    try:
        main_loop()
    except KeyboardInterrupt:
        say("Interrupted by user, shutting down.")
