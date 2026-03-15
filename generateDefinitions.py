import openpyxl
from openpyxl.styles import Font
import requests
import time

# ⚠️ Put here your Merriam-Webster API Key
API_KEY = "460be6c1-142a-4a5e-865e-be8a87020b23"

def get_definition(word):
    url = f"https://www.dictionaryapi.com/api/v3/references/collegiate/json/{word}?key={API_KEY}"
    try:
        response = requests.get(url)
        data = response.json()

        if data and isinstance(data[0], dict):
            shortdef = data[0].get("shortdef", [])
            if shortdef:
                return "; ".join(shortdef)
        return ""
    except Exception as e:
        print(f"❌ Error searching for '{word}': {e}")
        return ""

def main():
    # Open existing Excel file
    try:
        workbook = openpyxl.load_workbook("1000_english_words.xlsx")
    except FileNotFoundError:
        print("❌ File '1000_english_words.xlsx' not found!")
        print("👉 Run first: python generateWords.py")
        return

    sheet = workbook.active

    # Count total words (ignoring the header)
    total = sheet.max_row - 1
    filled = 0
    skipped = 0

    print(f"📖 Reading file with {total} words...")
    print("🔍 Searching for definitions in Merriam-Webster...\n")

    for row in range(2, sheet.max_row + 1):
        word = sheet[f"A{row}"].value
        definition = sheet[f"B{row}"].value

        # Skip if definition already exists
        if definition:
            skipped += 1
            continue

        print(f"🔍 Searching ({row-1}/{total}): {word}")
        definition = get_definition(word)
        sheet[f"B{row}"] = definition
        filled += 1

        # Time sleep to avoid overloading the API
        time.sleep(0.1)

        # Backup for each 100 words
        if filled % 100 == 0:
            workbook.save("1000_english_words.xlsx")
            print(f"💾 Saved Backup! ({filled} definitions filled)")

    # Save final file
    workbook.save("1000_english_words.xlsx")

    print(f"\n✅ Process finished!")
    print(f"📄 File: 1000_english_words.xlsx")
    print(f"📝 Total words: {total}")
    print(f"✍️  Definitions filled: {filled}")
    print(f"⏭️  Definitions skipped (already existed): {skipped}")

if __name__ == "__main__":
    main()