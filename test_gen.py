import sys
import os
from app import generate_ai_text

api_key = os.environ.get("DEEPSEEK_API_KEY", "")
if not api_key:
    print("Error: DEEPSEEK_API_KEY not found in environment.")
    sys.exit(1)

prompt = "写一段关于石漕沟水库地质背景的内容，不少于50字。"
result = generate_ai_text(prompt, api_key)
print(f"Result: {result}")
