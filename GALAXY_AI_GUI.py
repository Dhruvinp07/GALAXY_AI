from logging import root
import customtkinter as ctk
from datetime import datetime
from PIL import ImageGrab
import speech_recognition as sr
import win32com.client
import threading
import webbrowser
import requests
import os
import psutil
import random
from datetime import datetime
import json

API_KEY = "YOUR_WEATHER_API_KEY"
GOLD = "YOUR_GOLD_API_KEY"
NEWS_API = "YOUR_NEWS_API_KEY"

MOOD_ENGINE = True
# ------------------ SPEECH ------------------

speaker = win32com.client.Dispatch("SAPI.SpVoice")
speaker.Voice = speaker.GetVoices().Item(2)

# ------------------ MEMORY ------------------

MEMORY_FILE = "memory.json"
def load_memory():
    if os.path.exists(MEMORY_FILE):
        try:
            with open(MEMORY_FILE, "r") as f:
                return json.load(f)
        except:
            return {}
    return {}
memory = load_memory()

NOTES_FILE = "notes.json"
def load_notes():
    if os.path.exists(NOTES_FILE):
        try:
            with open(NOTES_FILE, "r") as f:
                return json.load(f)
        except:
            return []
    return []
notes = load_notes()

def save_memory():
    with open(MEMORY_FILE, "w") as f:
        json.dump(memory, f, indent=4)

def save_notes():
    with open(NOTES_FILE, "w") as f:
        json.dump(notes, f, indent=4)

def add_note(note):
    note = note.strip()
    if not note:
        speak("Please tell me what note to save.")
        return
    notes.append(note)
    save_notes()
    speak("Note saved successfully.")

def show_notes():
    if not notes:
        speak("You don't have any notes.")
        return
    notes_text = "\n".join(
        [f"{i+1}. {note}" for i, note in enumerate(notes)]
    )
    add_assistant_message(
        "📝 Notes:\n\n" + notes_text
    )
    speak(f"You currently have {len(notes)} notes.")

def delete_note(index):
    try:
        removed_note = notes.pop(index - 1)
        save_notes()
        speak(f"Deleted note: {removed_note}")
    except:
        speak("Invalid note number.")

def add_user_message(text):
    history_box.insert(
        "end",
        "\n👤 You\n",
        "user"
    )
    history_box.insert(
        "end",
        f"{text}\n"
    )
    history_box.see("end")

def add_assistant_message(text):
    history_box.insert(
        "end",
        "\n🌌 GALAXY\n",
        "assistant"
    )
    history_box.insert(
        "end",
        f"{text}\n"
    )
    history_box.see("end")

def add_system_message(text):
    history_box.insert(
        "end",
        f"{text}\n",
        "system"
    )
    history_box.see("end")

def speak(text):
    add_assistant_message(text)
    try:
        speaker.Speak(text)
    except Exception as e:
        print("Voice Error:", e)

def remember_memory(text):
    text = text.strip()
    if not text:
        speak("Please tell me what to remember.")
        return
    memory[text.lower()] = text
    save_memory()
    speak("I've saved that to memory.")

def recall_memory(query):
    query = query.lower().strip()
    for key, value in memory.items():
        if query in key:
            return value
    return None

def show_memories():
    if not memory:
        speak("I don't have any memories yet.")
        return
    memories_text = "\n".join(memory.values())
    add_assistant_message(
        "📖 Memories:\n\n" + memories_text
    )
    speak(f"I currently remember {len(memory)} things.")

def forget_memory(query):
    query = query.lower().strip()
    found_key = None
    for key in memory.keys():
        if query in key:
            found_key = key
            break
    if found_key:
        del memory[found_key]
        save_memory()
        speak("Memory removed successfully.")
    else:
        speak("I couldn't find that memory.")

def Galaxy_response(category):
    comments = {
        "startup": [
            "Welcome back.",
            "GALAXY online and awaiting instructions.",
            "All systems are operational.",
            "Ready for today's mission.",
            "Systems initialized successfully.",
            "Mission control is ready.",
            "Awaiting your instructions.",
            "Ready when you are.",
            "Good to see you again.",
            "Everything appears to be functioning normally.",
            "Another productive session begins.",
            "The system is fully operational.",
            "Standing by.",
            "GALAXY is ready for action.",
            "Welcome back. Let's build something amazing.",
            "Today's productivity level is yet to be determined.",
            "All systems check complete.",
            "Connection established. Ready to assist.",
            "Initialization successful.",
            "Your assistant is online."
        ],

        "chrome": [
            "Another adventure on the internet begins.",
            "Try not to open fifty tabs today.",
            "Chrome launched successfully."
        ],

        "calculator": [
            "Let's hope the math is in our favor.",
            "Numbers never lie. Usually.",
            "Calculator ready."
        ],

        "battery_low": [
            "I recommend locating a charger soon.",
            "Battery levels are becoming concerning.",
            "Power reserves are running low."
        ],

        "late_night": [
            "Interesting choice of working hours.",
            "The rest of the world is asleep.",
            "Still awake, I see."
        ]
    }
    return random.choice(comments.get(category, [""]))

# ------------------ GUI ------------------

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

app = ctk.CTk()
app.title("GALAXY AI Assistant")
app.geometry("1400x800")

# LEFT PANEL
left_frame = ctk.CTkFrame(app, width=250)
left_frame.pack(side="left", fill="y", padx=10, pady=10)

# VERSION LABEL
version_label = ctk.CTkLabel(
    left_frame,
    text="GALAXY v1.0",
    font=("Segoe UI", 12)
)
version_label.pack(side="bottom", pady=10)

# RIGHT PANEL
right_frame = ctk.CTkFrame(app)
right_frame.pack(side="right", fill="both", expand=True, padx=10, pady=10)

# TITLE
title = ctk.CTkLabel(
    right_frame,
    text="🌌 GALAXY",
    font=("Segoe UI", 42, "bold")
)

title.pack(pady=(20, 5))

#SUBTITLE
subtitle = ctk.CTkLabel(
    right_frame,
    text="Your Personal AI Assistant",
    font=("Segoe UI", 18)
)
subtitle.pack(pady=(0, 20))

#WELCOME
welcome_label = ctk.CTkLabel(
    right_frame,
    text="Welcome Back, Dhruvin",
    font=("Arial", 18)
)
welcome_label.pack(pady=(0, 15))

logo = ctk.CTkLabel(
    left_frame,
    text="🌌\nGALAXY",
    font=("Segoe UI", 28, "bold")
)
logo.pack(pady=20)

# CPU SETTINGS
cpu_frame = ctk.CTkFrame(
    left_frame,
    corner_radius=15
)
cpu_frame.pack(fill="x", padx=10, pady=10)
cpu_label = ctk.CTkLabel(
    cpu_frame,
    text="🔥 CPU\n0%",
    font=("Segoe UI", 16, "bold")
)
cpu_label.pack(pady=(10,5))
cpu_bar = ctk.CTkProgressBar(
    cpu_frame,
    width=180
)
cpu_bar.pack(pady=(0,10))

# RAM SETTINGS
ram_frame = ctk.CTkFrame(
    left_frame,
    corner_radius=15
)
ram_frame.pack(fill="x", padx=10, pady=10)
ram_label = ctk.CTkLabel(
    ram_frame,
    text="🧠 RAM\n0%",
    font=("Segoe UI", 16, "bold")
)
ram_label.pack(pady=(10, 5))
ram_bar = ctk.CTkProgressBar(
    ram_frame,
    width=180
)
ram_bar.pack(pady=(0, 10))

# BATTERY SETTINGS
battery_frame = ctk.CTkFrame(
    left_frame,
    corner_radius=15
)
battery_frame.pack(fill="x", padx=10, pady=10)
battery_label = ctk.CTkLabel(
    battery_frame,
    text="🔋 Battery\n0%",
    font=("Segoe UI", 16, "bold")
)
battery_label.pack(pady=(10, 5))
battery_bar = ctk.CTkProgressBar(
    battery_frame,
    width=180
)
battery_bar.pack(pady=(0, 10))

# DATE SETTINGS
date_frame = ctk.CTkFrame(
    left_frame,
    corner_radius=15
)
date_frame.pack(fill="x", padx=10, pady=10)
date_panel = ctk.CTkLabel(
    date_frame,
    text="📅 Date\nLoading...",
    font=("Segoe UI", 16, "bold")
)
date_panel.pack(pady=15)

# CLOCK
time_label = ctk.CTkLabel(
    right_frame,
    text="",
    font=("Segoe UI", 60, "bold")
)
time_label.pack(pady=(10, 0))

#DATE
date_label = ctk.CTkLabel(
    right_frame,
    text="",
    font=("Segoe UI", 18)
)
date_label.pack(pady=(0, 15))

# STATUS
status_label = ctk.CTkLabel(
    right_frame,
    text="Status: Ready",
    font=("Segoe UI", 18)
)
status_label.pack(pady=(5, 2))

# HISTORY
history_box = ctk.CTkTextbox(
    right_frame,
    width=900,
    height=520,
    corner_radius=15,
    font=("Segoe UI", 15)
)

history_box.pack(
    padx=20,
    pady=20,
    fill="both",
    expand=True
)

def update_time():
    now = datetime.now()
    time_label.configure(
        text=now.strftime("%I:%M %p")
    )
    date_label.configure(
        text=now.strftime("%A, %d %B %Y")
    )
    date_panel.configure(
        text=f"Date\n{now.strftime('%d %b %Y')}"
    )
    app.after(1000, update_time)

def update_system_info():
    cpu = psutil.cpu_percent()
    cpu_bar.set(cpu / 100)
    ram = psutil.virtual_memory().percent
    ram_bar.set(ram / 100)
    battery = psutil.sensors_battery()
    cpu_label.configure(
        text=f"🔥 CPU Usage\n{cpu}%"
    )
    ram_label.configure(
        text=f"🧠 RAM Usage\n{ram}%"
    )

    if battery:
        battery_bar.set(battery.percent / 100)
        battery_label.configure(
            text=f"🔋 Battery\n{battery.percent}%"
        )
    app.after(2000, update_system_info)

    if battery and battery.percent < 20:
        if random.random() < 0.05:
            speak(Galaxy_response("battery_low"))

def set_status(text):

    if text == "Listening...":
        status_label.configure(
            text="🎤 Listening...",
            text_color="#22C55E"
        )

    elif text == "Processing...":
        status_label.configure(
            text="⚙️ Processing...",
            text_color="#F59E0B"
        )

    else:
        status_label.configure(
            text="🟢 Ready",
            text_color="#3B82F6"
        )
# ------------------ GREETING ----------------

def startup_greeting():
    hour = datetime.now().hour
    if 5 <= hour < 12:
        greetings = [
            "Good morning. Systems are online.",
            "Good morning. Ready for today's mission.",
            "Morning. Everything is operational."
        ]

    elif 12 <= hour < 18:
        greetings = [
            "Good afternoon.",
            "Welcome back.",
            "GALAXY is online and ready."
        ]

    else:
        greetings = [
            "Good evening.",
            "Systems are operational.",
            "Welcome back. Ready when you are."
        ]

    return random.choice(greetings)

# ------------------ LISTEN ------------------

def listen():
    recognizer = sr.Recognizer()

    try:
        with sr.Microphone() as source:
            set_status("Listening...")
            recognizer.adjust_for_ambient_noise(source, duration=0.5)
            recognizer.energy_threshold = 300
            recognizer.dynamic_energy_threshold = True
            audio = recognizer.listen(
                source,
                timeout=8,
                phrase_time_limit=10
            )
            set_status("Processing...")
            command = recognizer.recognize_google(audio)
            print(f"Recognized: {command}")
            print("Heard:", command)
            add_user_message(command)
            history_box.see("end")
            return command.lower()
    except Exception as e:
        print("Speech Error:", e)
        return ""
    
# ------------------ WEATHER ------------------
def get_weather(city="Ahmedabad"):
    try:
        api_key = API_KEY
        url = (
            f"http://api.weatherapi.com/v1/current.json"
            f"?key={api_key}&q={city}&aqi=yes"
        )
        response = requests.get(url)
        data = response.json()
        if "error" in data:
            return None
        location = data["location"]["name"]
        region = data["location"]["region"]
        temp = data["current"]["temp_c"]
        feels_like = data["current"]["feelslike_c"]
        humidity = data["current"]["humidity"]
        condition = data["current"]["condition"]["text"]
        return {
            "location": location,
            "region": region,
            "temp": temp,
            "feels_like": feels_like,
            "humidity": humidity,
            "condition": condition
        }
    except Exception as e:
        print("Weather Error:", e)
        return None

# ------------------ daily price info ------------------

def usd_to_inr():

    try:
        url = "https://open.er-api.com/v6/latest/USD"
        response = requests.get(url)
        data = response.json()
        rate = data["rates"]["INR"]
        return f"1 US Dollar equals {rate:.2f} Indian Rupees"
    except Exception:
        return "Sorry, I could not get the exchange rate."

def bitcoin_price():
    try:
        url = (
            "https://api.coingecko.com/api/v3/simple/price"
            "?ids=bitcoin&vs_currencies=usd,inr"
        )
        response = requests.get(url)
        data = response.json()
        usd_price = data["bitcoin"]["usd"]
        inr_price = data["bitcoin"]["inr"]
        return (
            f"Bitcoin is {usd_price:,.0f} US Dollars. "
            f"Which is approximately {inr_price:,.0f} Indian Rupees."
        )
    except Exception as e:
        print("Bitcoin Error:", e)
        return "Sorry, I could not get Bitcoin price."

def gold_price():
    try:
        headers = {
            "x-access-token": GOLD
        }
        response = requests.get(
            "https://www.goldapi.io/api/XAU/INR",   # TODO: Replace with Indian retail gold rates API
            headers=headers
        )
        data = response.json()
        gold_24k = round(
            data["price_gram_24k"]
        )
        gold_22k = round(
            data["price_gram_22k"]
        )
        return (
            f"24 carat gold is {gold_24k} rupees per gram. "
            f"And 22 carat gold is {gold_22k} rupees per gram."
        )
    except Exception as e:
        print("Gold Error:", e)
    
        return "Sorry, I could not get gold price."

# ------------------ calculator ------------------

def calculate(command):
    try:
        expression = command.replace(
            "calculate", ""
        )
        expression = expression.replace(
            "plus", "+"
        )
        expression = expression.replace(
            "minus", "-"
        )
        expression = expression.replace(
            "times", "*"
        )
        expression = expression.replace(
            "multiplied by", "*"
        )
        expression = expression.replace(
            "divide by", "/"
        )
        expression = expression.replace(
            "divided by", "/"
        )
        answer = eval(expression)
        return f"The answer is {answer}"
    except Exception as e:
        print("Calculator Error:", e)
        return "Sorry, I could not calculate that."

# ------------------ NEWS ------------------

def get_news():
    try:
        categories = {
            "Business": "business india",
            "Sports": "india sports",
            "Technology": "technology india",
            "General": "india"
        }
        for title, query in categories.items():
            url = (
                f"https://newsapi.org/v2/everything?"
                f"q={query}"
                f"&sortBy=publishedAt"
                f"&language=en"
                f"&pageSize=1"
                f"&apiKey={NEWS_API}"
            )
            response = requests.get(url)
            data = response.json()
            if data["status"] == "ok" and data["articles"]:
                headline = data["articles"][0]["title"]
                speak(f"{title} update.")
                speak(headline)

    except Exception as e:
        print("News Error:", e)
        speak("Sorry, I could not get today's news.")
    
# ------------------ ASSISTANT ------------------

def assistant_loop():
    while True:
        command = listen()

        if not command:
            set_status("Ready")
            continue

        if "google" in command:
            speak("Opening Google")
            webbrowser.open("https://www.google.com")

        elif "youtube" in command:
            speak("Opening YouTube")
            webbrowser.open("https://www.youtube.com")

        elif "notepad" in command:
            speak("Opening Notepad")
            os.system("notepad")

        elif command == "calculator" or command == "open calculator":
            speak("Opening Calculator")
            os.system("calc")
            if random.random() < 0.30:
                speak(Galaxy_response("calculator"))

        elif "paint" in command:
            speak("Opening Paint")
            os.system("mspaint")

        elif "command prompt" in command or "cmd" in command:
            speak("Opening Command Prompt")
            os.system("start cmd")

        elif "file explorer" in command or "explorer" in command:
            speak("Opening File Explorer")
            os.system("explorer")

        elif "task manager" in command:
            speak("Opening Task Manager")
            os.system("taskmgr")

        elif "settings" in command:
            speak("Opening Settings")
            os.system("start ms-settings:")

        elif "chrome" in command:
            speak("Opening Chrome")
            os.system("start chrome")
            if random.random() < 0.30:
                speak(Galaxy_response("chrome"))

        elif "time" in command:
            current_time = datetime.now().strftime("%I:%M %p")
            speak(f"The time is {current_time}")

        elif "date" in command:
            today = datetime.now().strftime("%d %B %Y")
            speak(f"Today's date is {today}")

        elif any(word in command for word in ["exit", "quit", "bye", "goodbye", "stop"]):
            speak("Goodbye sir")
            app.quit()
            break

        elif "screenshot" in command:
            speak("Taking screenshot")
            filename = datetime.now().strftime(
                "screenshot_%Y%m%d_%H%M%S.png"
        )
            screenshot = ImageGrab.grab()
            screenshot.save(filename)
            speak("Screenshot saved")

        elif "downloads" in command:
            speak("Opening Downloads folder")
            os.startfile(os.path.join(os.path.expanduser("~"), "Downloads"))

        elif "documents" in command:
            speak("Opening Documents folder")
            os.startfile(os.path.join(os.path.expanduser("~"), "Documents"))

        elif "gmail" in command:
            speak("Opening Gmail")
            webbrowser.open("https://mail.google.com")

        elif "lock computer" in command:
            speak("Locking computer")
            os.system("rundll32.exe user32.dll,LockWorkStation")

        elif "weather" in command:
            city = "Ahmedabad"
            if "weather in" in command:
                city = command.replace("weather in", "").strip()
            speak(f"Getting weather for {city}")
            weather = get_weather(city)
            if weather:
                message = (
                    f"Current weather in {weather['location']} is "
                    f"{weather['condition']} with temperature "
                    f"{weather['temp']} degrees Celsius. "
                    f"Humidity is {weather['humidity']} percent."
                )
                add_assistant_message(message)
                speak(message)
            else:
                speak("Sorry, I could not get the weather.")

        elif command == "weather":
            speak(
                "Getting weather for your current location"
            )
            weather_info = get_weather("auto:ip")
            speak(weather_info)

        elif "usd to inr" in command:
            speak("Getting exchange rate")
            result = usd_to_inr()
            speak(result)

        elif "bitcoin price" in command:
            speak("Getting Bitcoin price")
            result = bitcoin_price()
            speak(result)

        elif "gold price" in command:
            speak("Getting gold price")
            result = gold_price()
            speak(result)

        elif "calculate" in command:
            result = calculate(command)
            speak(result)

        elif "open downloads" in command:
            speak("Opening Downloads")
            os.startfile(os.path.join(os.path.expanduser("~"), "Downloads"))

        elif "open documents" in command:
            speak("Opening Documents")
            os.startfile(os.path.join(os.path.expanduser("~"), "Documents"))

        elif "open desktop" in command:
            speak("Opening Desktop")
            os.startfile(os.path.join(os.path.expanduser("~"), "Desktop"))

        elif "open pictures" in command:
            speak("Opening Pictures")
            os.startfile(os.path.join(os.path.expanduser("~"), "Pictures"))

        elif "news" in command:
            speak("Here is your news briefing.")
            get_news()

        elif "vs code" in command:
            speak("Opening VS Code")
            os.system("code")
            
            if random.random() < 0.30:
                speak(random.choice([
                    "Developer mode activated.",
                    "Time to build something impressive.",
                    "Let's create something amazing."
                ]))

        elif command.startswith("remember"):
            text = command.replace("remember", "", 1).strip()
            remember_memory(text)
        
        elif command.startswith("what is"):
            query = command.replace("what is", "", 1).strip()
            result = recall_memory(query)
            if result:
                speak(result)
            else:
                speak("I don't remember that.")
        
        elif "show memory" in command or "show memories" in command:
            show_memories()

        elif "forget" in command:
            query = command.replace("forget", "", 1).strip()
            forget_memory(query)

        elif command.startswith("add note"):
            note = command.replace(
                "add note",
                "",
                1
            ).strip()
            add_note(note)

        elif command in ["show notes", "show note"]:
            show_notes()
        elif command.startswith("delete note"):
            try:
                number = int(
                    command.replace(
                        "delete note",
                        ""
                    ).strip()
                )
                delete_note(number)
            except:
                speak("Please provide a valid note number.")
        
        else:
            speak("Sorry, I don't know that command yet.")
        set_status("Ready")

# ------------------ START ------------------

update_time()
update_system_info()

add_system_message("🚀 GALAXY Started")
add_system_message("🎤 Voice System Ready")

speaker.Speak(startup_greeting())

threading.Thread(
    target=assistant_loop,
    daemon=True
).start()
app.mainloop()
