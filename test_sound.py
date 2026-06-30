# test_sound.py
import win32com.client

print("Attempting to speak...")
try:
    # Microsoft SAPI (Speech API) ko shuru karein
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    
    # Ek test sentence bolein
    speaker.Speak("Hello, this is a sound test.")
    
    print("Test complete. You should have heard a voice.")
except Exception as e:
    print(f"An error occurred: {e}")