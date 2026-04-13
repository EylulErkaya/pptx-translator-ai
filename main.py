import os
from pptx import Presentation
from deep_translator import GoogleTranslator

INPUT_FOLDER = "input_files"
OUTPUT_FOLDER = "output_files"

translator = GoogleTranslator(source='en', target='tr')

# output klasörü yoksa oluştur
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

def translate_pptx(input_path, output_path):
    prs = Presentation(input_path)

    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    text = paragraph.text.strip()
                    
                    if text:
                        try:
                            translated = translator.translate(text)
                            paragraph.text = translated
                        except Exception as e:
                            print(f"Hata: {text} -> {e}")

    prs.save(output_path)


# klasördeki tüm pptx dosyalarını işle
for file_name in os.listdir(INPUT_FOLDER):
    if file_name.endswith(".pptx"):
        input_path = os.path.join(INPUT_FOLDER, file_name)
        output_path = os.path.join(OUTPUT_FOLDER, f"tr_{file_name}")

        print(f"Çevriliyor: {file_name}")
        translate_pptx(input_path, output_path)

print("\n✅ Tüm dosyalar çevrildi!")