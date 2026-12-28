import json

transcript_path = r"C:\Users\YOUR_USER\.gemini\antigravity\brain\47834124-43b7-4a8a-83b4-9b5444837d32\.system_generated\logs\transcript_full.jsonl"
with open(transcript_path, "r", encoding="utf-8") as f:
    line0 = json.loads(f.readline())
    print("Full content of Line 0:")
    print(repr(line0.get("content", "")))
