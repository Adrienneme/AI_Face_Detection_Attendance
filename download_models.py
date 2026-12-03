"""One-time download. Inference runs locally afterwards."""
from pathlib import Path
from urllib.request import urlopen, Request
from shutil import copyfileobj

MODELS = Path(__file__).resolve().parent / "models"
ZOO = "https://media.githubusercontent.com/media/opencv/opencv_zoo/main/models/"
SOURCES = {
    "yolox.onnx": ZOO + "object_detection_yolox/object_detection_yolox_2022nov.onnx",
    "yunet.onnx": ZOO + "face_detection_yunet/face_detection_yunet_2023mar.onnx",
    "sface.onnx": ZOO + "face_recognition_sface/face_recognition_sface_2021dec.onnx",
    "minifasnet.onnx": "https://github.com/yakhyo/face-anti-spoofing/releases/download/weights/MiniFASNetV2.onnx",
}

if __name__ == "__main__":
    import onnxruntime as ort
    MODELS.mkdir(exist_ok=True)
    for name, url in SOURCES.items():
        dest = MODELS / name
        if dest.exists():
            try:
                ort.InferenceSession(str(dest), providers=["CPUExecutionProvider"])
                print("Ready:", name)
                continue
            except Exception:
                print("Replacing unreadable model:", name)
        temp = dest.with_suffix(".part")
        print("Downloading", name, flush=True)
        try:
            with urlopen(Request(url, headers={"User-Agent": "FaceDesk"}), timeout=90) as src, temp.open("wb") as out:
                copyfileobj(src, out)
            ort.InferenceSession(str(temp), providers=["CPUExecutionProvider"])
            temp.replace(dest)
        finally:
            temp.unlink(missing_ok=True)
