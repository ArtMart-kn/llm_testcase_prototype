import json, re, time, os
from core.prompts import SYSTEM, build_prompt, ANALYSIS_PROMPT
from core.schemas import GenerationResult, TestCase

def parse_json(text):
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip(), flags=re.I)
    start, end = cleaned.find("{"), cleaned.rfind("}")
    if start < 0 or end < start: raise ValueError("Модель не повернула JSON")
    return json.loads(cleaned[start:end+1])

def call_model(provider, model, prompt, temperature, base_url="", system=SYSTEM):
    if provider.startswith("Ollama"):
        import requests
        response = requests.post(base_url.rstrip("/") + "/api/chat", json={
            "model": model, "stream": False, "format": "json",
            "options": {"temperature": temperature},
            "messages": [{"role": "system", "content": system}, {"role": "user", "content": prompt}]
        }, timeout=300)
        response.raise_for_status()
        return response.json()["message"]["content"]
    if provider.startswith("Anthropic"):
        import anthropic
        key = os.getenv("ANTHROPIC_API_KEY")
        if not key: raise ValueError("Не задано ANTHROPIC_API_KEY у .env")
        client = anthropic.Anthropic(api_key=key)
        response = client.messages.create(model=model, max_tokens=8000, temperature=temperature,
            system=system, messages=[{"role": "user", "content": prompt}])
        return "".join(block.text for block in response.content if getattr(block, "type", "") == "text")
    from google import genai
    from google.genai import types
    key = os.getenv("GEMINI_API_KEY")
    if not key: raise ValueError("Не задано GEMINI_API_KEY у .env")
    client = genai.Client(api_key=key)
    response = client.models.generate_content(model=model, contents=system + "\n\n" + prompt,
        config=types.GenerateContentConfig(temperature=temperature, response_mime_type="application/json"))
    return response.text

def generate_test_cases(specification, provider, model, strategy, temperature, max_cases, base_url=""):
    start = time.perf_counter()
    if strategy == "Two-stage":
        analysis = call_model(provider, model, ANALYSIS_PROMPT + specification, temperature, base_url,
                              "Ти QA-аналітик. Аналізуй тільки наведені вимоги. Не вигадуй факти.")
        prompt = build_prompt(specification + "\n\nАНАЛІЗ ПЕРШОГО ЕТАПУ:\n" + analysis, "Structured prompt", max_cases)
        raw = call_model(provider, model, prompt, temperature, base_url)
        raw_saved = "ANALYSIS:\n" + analysis + "\n\nGENERATION:\n" + raw
    else:
        prompt = build_prompt(specification, strategy, max_cases)
        raw = call_model(provider, model, prompt, temperature, base_url)
        raw_saved = raw
    payload = parse_json(raw)
    cases = [TestCase.model_validate(item) for item in payload.get("test_cases", [])]
    if not cases: raise ValueError("У відповіді JSON немає тест-кейсів")
    # Normalize duplicate/missing identifiers while preserving supplied IDs where possible.
    seen = set()
    for index, case in enumerate(cases, 1):
        if not case.id or case.id in seen: case.id = f"TC-{index:03d}"
        seen.add(case.id)
    return GenerationResult(test_cases=cases[:max_cases], generation_time_seconds=time.perf_counter()-start, raw_response=raw_saved)
