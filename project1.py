# install libraries
import cv2
import mediapipe as mp
import numpy as np
import os
import threading
import time
import queue
import win32com.client
import pythoncom
# important things of mediapipe tasks api and drawing
from mediapipe.tasks import python
from mediapipe.tasks.python import vision  # <<< this line is more important
from mediapipe.framework.formats import landmark_pb2
# === Step 2: Global Variables and new Speech Function ===
latest_result = None
result_lock = threading.Lock()
speech_queue = queue.Queue()
# Speaker thread new function (pywin32 ke saath)
def speaker_thread_function():
    """words out from queue"""
    pythoncom.CoInitialize()
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    while True:
        try:
            text_to_speak = speech_queue.get()
            if text_to_speak == 'QUIT':
                break
            speaker.Speak(text_to_speak)
        except Exception as e:
            print(f"Speech error: {e}")
    pythoncom.CoUninitialize()
# callback function for mediapipe
def result_callback(result: vision.GestureRecognizerResult, output_image: mp.Image, timestamp_ms: int):
    """Callback function to receive and process detection results from MediaPipe."""
    global latest_result
    with result_lock:
        latest_result = result
# === Step 3: MediaPipe Gesture Recognizer setup ===
script_dir = os.path.dirname(os.path.abspath(__file__))
model_path = os.path.join(script_dir, 'gesture_recognizer.task')
base_options = python.BaseOptions(model_asset_path=model_path)
options = vision.GestureRecognizerOptions(
    base_options=base_options,
    running_mode=vision.RunningMode.LIVE_STREAM,
    result_callback=result_callback,
    min_hand_detection_confidence=0.3,
    min_tracking_confidence=0.3
)
recognizer = vision.GestureRecognizer.create_from_options(options)
# === Step 4: words and gestures are match ===
word_mapping = {
    'Open_Palm': 'Hello', 'Thumb_Up': 'Thank You', 'Victory': 'Sorry',
    'Closed_Fist': 'No', 'Pointing_Up': 'One', 'Thumb_Down': 'Bad',
    'I_Love_You': 'I Love You', 'None': ''
}
mp_drawing = mp.solutions.drawing_utils
mp_hands = mp.solutions.hands
last_spoken_word = ""
# === Step 5: Speaker Thread Start===
speaker_thread = threading.Thread(target=speaker_thread_function, daemon=True)
speaker_thread.start()
# === Step 6: Webcam Start and main loop start ===
cap = cv2.VideoCapture(0)
timestamp = 0
print("Webcam started... Press 'q' to quit.")
while cap.isOpened():
    ret, frame = cap.read()
    if not ret: break
    frame = cv2.flip(frame, 1)
    rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
    mp_image = mp.Image(image_format=mp.ImageFormat.SRGB, data=rgb_frame)
    timestamp += 1
    recognizer.recognize_async(mp_image, timestamp)
    with result_lock:
        local_result = latest_result
    top_gesture = ""
    if local_result:
        if local_result.hand_landmarks:
            for hand_landmarks in local_result.hand_landmarks:
                hand_landmarks_proto = landmark_pb2.NormalizedLandmarkList()
                hand_landmarks_proto.landmark.extend([
                    landmark_pb2.NormalizedLandmark(x=landmark.x, y=landmark.y, z=landmark.z) for landmark in hand_landmarks
                ])
                landmark_drawing_spec = mp_drawing.DrawingSpec(color=(0, 255, 0), thickness=2, circle_radius=2)
                connection_drawing_spec = mp_drawing.DrawingSpec(color=(0, 255, 0), thickness=2, circle_radius=2)
                mp_drawing.draw_landmarks(
                    frame, hand_landmarks_proto, mp_hands.HAND_CONNECTIONS,
                    landmark_drawing_spec, connection_drawing_spec)
        if local_result.gestures and local_result.gestures[0]:
            top_gesture_data = local_result.gestures[0][0]
            confidence_score = top_gesture_data.score
            if confidence_score > 0.4:
                top_gesture = top_gesture_data.category_name
    current_word = ""
    if top_gesture in word_mapping:
        current_word = word_mapping[top_gesture]
    if current_word:
        cv2.rectangle(frame, (0, 0), (frame.shape[1], 50), (245, 117, 16), -1)
        cv2.putText(frame, current_word, (20, 35), cv2.FONT_HERSHEY_SIMPLEX, 1, (255, 255, 255), 2, cv2.LINE_AA)
        if current_word != last_spoken_word:
            last_spoken_word = current_word
            speech_queue.put(current_word)
    else:
        last_spoken_word = ""
    cv2.imshow('Hand Gesture Interpreter', frame)
    if cv2.waitKey(1) & 0xFF == ord('q'):
        break
# === Step 7: end all the process ===
speech_queue.put('QUIT')
speaker_thread.join()
recognizer.close()
cap.release()
cv2.destroyAllWindows()