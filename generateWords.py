from wordfreq import top_n_list
import openpyxl
from openpyxl.styles import Font
import random

def main():
    # Get list of common English words
    words = top_n_list("en", 5000)

    # Filter only alphabetical words
    filtered_words = [w for w in words if w.isalpha()]

    # Select 1000 random words
    selected_words = random.sample(filtered_words, 1000)

    # Sort in alphabetical order
    selected_words.sort()

    # Create Excel file
    workbook = openpyxl.Workbook()
    sheet = workbook.active

    # Define style for headers (bold)
    bold_font = Font(bold=True)

    # Add column headers
    sheet["A1"] = "Word"
    sheet["B1"] = "Definition"
    sheet["A1"].font = bold_font
    sheet["B1"].font = bold_font

    # Adjust column widths
    sheet.column_dimensions["A"].width = 25
    sheet.column_dimensions["B"].width = 80

    # Add words to the Excel file
    for i, word in enumerate(selected_words, start=2):
        sheet[f"A{i}"] = word
        sheet[f"B{i}"] = ""

    # Save file
    workbook.save("1000_english_words.xlsx")

    print("✅ File generated successfully!")
    print("📄 Name: 1000_english_words.xlsx")
    print(f"📝 Total words: {len(selected_words)}")
    print("🔤 sorted alphabetically")
    print("📌 Column 'Definition' is empty")
    print("\n👉 Now run: python generateDefinitions.py")

if __name__ == "__main__":
    main()