import os
from google import genai


def main() -> int:
    key = os.getenv("GOOGLE_API_KEY") or os.getenv("GEMINI_API_KEY")
    if not key:
        print("Falta API key: define GOOGLE_API_KEY o GEMINI_API_KEY")
        return 2

    client = genai.Client(api_key=key)
    try:
        shown = 0
        for m in client.models.list():
            name = getattr(m, "name", None) or str(m)
            if "gemini" in name:
                print(name)
                shown += 1
                if shown >= 100:
                    break
        if shown == 0:
            print("No se encontraron modelos 'gemini' en la lista.")
            return 1
        return 0
    finally:
        client.close()


if __name__ == "__main__":
    raise SystemExit(main())

