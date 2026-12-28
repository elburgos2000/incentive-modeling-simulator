import json

transcript_path = r"C:\Users\YOUR_USER\.gemini\antigravity\brain\47834124-43b7-4a8a-83b4-9b5444837d32\.system_generated\logs\transcript_full.jsonl"
with open(transcript_path, "r", encoding="utf-8") as f:
    for i, line in enumerate(f):
        data = json.loads(line)
        c = data.get("content", "")
        print(f"Line {i}: type={data.get('type')}, source={data.get('source')}, length={len(c)}")
        if "USER_REQUEST" in c or "Tracker" in c:
            print(f"Found match in line {i}! First 100 chars: {c[:100]}")
