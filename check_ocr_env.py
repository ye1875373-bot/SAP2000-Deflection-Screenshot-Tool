# -*- coding: utf-8 -*-
import sys
import os

print("Python Executable:", sys.executable)
print("Python Version:", sys.version)
print("sys.path:")
for p in sys.path:
    print("  ", p)

print("\n--- Testing Imports ---")
try:
    import numpy
    print("numpy:", numpy.__version__)
except Exception as e:
    print("numpy ERROR:", e)

try:
    import cv2
    print("cv2:", cv2.__version__)
except Exception as e:
    print("cv2 ERROR:", e)

try:
    import onnxruntime
    print("onnxruntime:", onnxruntime.__version__)
except Exception as e:
    print("onnxruntime ERROR:", e)

try:
    from rapidocr_onnxruntime import RapidOCR
    print("RapidOCR imported successfully!")
    ocr = RapidOCR()
    print("RapidOCR instantiated successfully!")
except Exception as e:
    import traceback
    print("RapidOCR ERROR:")
    traceback.print_exc()
