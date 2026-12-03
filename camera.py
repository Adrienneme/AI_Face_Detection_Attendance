"""Live camera, pretrained models, and cosine matching."""
import json
from time import monotonic
import cv2
import numpy as np
import onnxruntime as ort
from download_models import MODELS

# Starting values for a classroom experiment. Validate with your own camera.
LIVE_MIN  = 0.85   # must be this "real" to continue
MATCH_MIN = 0.45   # similarity needed to say "this is student X"
NEW_MAX   = 0.28   # below this = stranger
MIN_LEAD  = 0.07   # best match must beat 2nd best by this much

class Scanner:
    def __init__(self):
        for filename in ("yunet.onnx", "sface.onnx", "minifasnet.onnx", "yolox.onnx"):
            if not (MODELS / filename).is_file():
                raise FileNotFoundError("Run download_models.py first.")
        self.detector = cv2.FaceDetectorYN.create(str(MODELS / "yunet.onnx"), "", (640, 480))
        self.recognizer = cv2.FaceRecognizerSF.create(str(MODELS / "sface.onnx"), "")
        self.live = ort.InferenceSession(str(MODELS / "minifasnet.onnx"), providers=["CPUExecutionProvider"])

        self.objects = cv2.dnn.readNetFromONNX(str(MODELS / "yolox.onnx"))
        self.next_object_check = 0
        self.last_object = None

    def scan_object(self, frame):
        """Classify the most confident non-person object in the central scan area."""
        if monotonic() < self.next_object_check:
            return self.last_object
        height, width = frame.shape[:2]
        size = max(1, int(min(height, width) * 0.85))
        x, y = (width-size)//2, (height-size)//2
        region = frame[y:y+size, x:x+size]
        blob = cv2.dnn.blobFromImage(region, size=(640, 640))
        self.objects.setInput(blob)
        self.last_object = object_label(self.objects.forward()[0])
        self.next_object_check = monotonic() + 0.8
        return self.last_object

    def faces(self, frame):
        self.detector.setInputSize((frame.shape[1], frame.shape[0]))
        _, faces = self.detector.detect(frame)
        return [] if faces is None else faces

    def live_score(self, frame, face):
        height, width = frame.shape[:2]
        x, y, w, h = face[:4]
        scale = min(2.7, (width-1)/w, (height-1)/h)
        cx, cy = x + w/2, y + h/2
        left, right = max(0, int(cx-w*scale/2)), min(width, int(cx+w*scale/2)+1)
        top, bottom = max(0, int(cy-h*scale/2)), min(height, int(cy+h*scale/2)+1)
        crop = frame[top:bottom, left:right]
        # V2 expects unnormalized BGR pixel values and class 1 means live.
        blob = cv2.dnn.blobFromImage(crop, size=(80, 80))
        logits = self.live.run(None, {self.live.get_inputs()[0].name: blob})[0].ravel()
        weights = np.exp(logits - logits.max())
        return float(weights[1] / weights.sum())

    def template(self, frame, face):
        aligned = self.recognizer.alignCrop(frame, face)
        vec = self.recognizer.feature(aligned).ravel()
        return vec / np.linalg.norm(vec)

def identify(vector, users):
    scores = sorted(((float(np.dot(vector, json.loads(row[3]))), row[0]) for row in users), reverse=True)
    if not scores or scores[0][0] < NEW_MAX:
        return "new", None
    score, user_id = scores[0]
    if score >= MATCH_MIN and (len(scores) == 1 or score - scores[1][0] >= MIN_LEAD):
        return "known", user_id
    return "uncertain", None

def object_label(predictions):
    # YOLOX COCO output: box, objectness, then 80 class probabilities.
    classes = predictions[:, 5:].argmax(axis=1)
    scores = predictions[:, 4] * predictions[np.arange(len(classes)), 5+classes]
    candidates = np.flatnonzero((classes != 0) & (scores >= 0.65))
    if not len(candidates):
        return None
    best = candidates[np.argmax(scores[candidates])]
    labels = {24:"backpack", 26:"handbag", 39:"bottle", 41:"cup", 62:"screen",
              63:"laptop", 65:"remote control", 66:"keyboard", 67:"phone", 73:"book"}
    return labels.get(int(classes[best]), "object")
