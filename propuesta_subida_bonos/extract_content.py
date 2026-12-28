import json
import os
import re

transcript_path = r"C:\Users\YOUR_USER\.gemini\antigravity\brain\47834124-43b7-4a8a-83b4-9b5444837d32\.system_generated\logs\transcript_full.jsonl"

with open(transcript_path, "r", encoding="utf-8") as f:
    first_line = f.readline()
    data = json.loads(first_line)
    user_content = data.get("content", "")

print(f"Extracted user content length: {len(user_content)} characters")

# Save user_content to raw_dump.txt for direct inspection and processing
dump_path = r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\raw_dump.txt"
with open(dump_path, "w", encoding="utf-8") as f:
    f.write(user_content)

print(f"Saved raw dump to {dump_path}")
