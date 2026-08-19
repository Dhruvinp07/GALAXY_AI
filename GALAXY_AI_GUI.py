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

API_KEY = "c67d5c1ed00a4f34a5a110000261907"
GOLD = "goldapi-7e236d0f5f26cc2e5040fb609584fb58-io"
NEWS_API = "7a64c08c5fd74955aac8c2a76dd783d6"
# ------------------ SPEECH ------------------

speaker = win32com.client.Dispatch("SAPI.SpVoice")
speaker.Voice = speaker.GetVoices().Item(2)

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
        speak("Warning. Battery is below twenty percent.")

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

# ------------------ LISTEN ------------------

def listen():
    recognizer = sr.Recognizer()

    try:
        with sr.Microphone() as source:
            set_status("Listening...")
            recognizer.adjust_for_ambient_noise(source, duration=1)
            audio = recognizer.listen(source)
            set_status("Processing...")
            command = recognizer.recognize_google(audio)
            add_user_message(command)
            history_box.see("end")
            return command.lower()
    except:
        return ""
    
# ------------------ WEATHER ------------------
def get_weather(city):

    url = (
        f"http://api.weatherapi.com/v1/current.json"
        f"?key={API_KEY}&q={city}&aqi=yes"
    )

    try:
        response = requests.get(url)
        data = response.json()
        temp = data["current"]["temp_c"]
        condition = data["current"]["condition"]["text"]
        humidity = data["current"]["humidity"]
        return (
            f"In {city}, temperature is {temp} degrees Celsius. "
            f"Weather is {condition}. "
            f"Humidity is {humidity} percent."
        )
    except:
        return "Sorry, I could not get the weather."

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

        elif "weather in " in command:
            city = command.replace(
                "weather in",
                ""
            ).strip()

            speak(
                f"Getting weather for {city}"
            )
            weather_info = get_weather(city)
            speak(weather_info)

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

        elif command == "news":
            speak("Here is your news briefing.")
            get_news()
        
        else:
            speak("Sorry, I don't know that command yet.")
        set_status("Ready")

# ------------------ START ------------------

update_time()
update_system_info()

add_system_message("🚀 GALAXY Started")
add_system_message("🎤 Voice System Ready")

speaker.Speak("Welcome back sir")

threading.Thread(
    target=assistant_loop,
    daemon=True
).start()

app.mainloop()