import pyttsx3
import pythoncom
import win32com.client

print("Testing pyttsx3...")
try:
    engine = pyttsx3.init()
    engine.say("Teste pyttsx3 funcionando")
    engine.runAndWait()
    print("pyttsx3 OK")
except Exception as e:
    print(f"pyttsx3 FAILED: {e}")

print("\nTesting SAPI Direct...")
try:
    pythoncom.CoInitialize()
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    speaker.Speak("Teste SAPI direto funcionando")
    print("SAPI OK")
except Exception as e:
    print(f"SAPI FAILED: {e}")
