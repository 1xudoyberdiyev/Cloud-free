"""
Facebook Insights SMM Xisobot Generator
Avtomatik ravishda Facebook Insights Excel faylini o'qib, 
chiroyli hisobot tayyorlaydi.
"""

import os
import sys
from analyzer import FacebookInsightsAnalyzer
from report_generator import ReportGenerator

def main():
    print("=" * 60)
    print("  Facebook Insights SMM Xisobot Generator")
    print("=" * 60)
    
    # Excel fayl yo'lini so'rash
    if len(sys.argv) > 1:
        file_path = sys.argv[1]
    else:
        print("\nFacebook Insights Excel faylini kiriting:")
        file_path = input("Fayl yo'li (masalan: facebook_insights.xlsx): ").strip()
    
    if not os.path.exists(file_path):
        print(f"\n❌ Xato: '{file_path}' fayl topilmadi!")
        print("Iltimos, to'g'ri fayl yo'lini kiriting.")
        sys.exit(1)
    
    print(f"\n✅ Fayl topildi: {file_path}")
    print("\n📊 Ma'lumotlar tahlil qilinmoqda...")
    
    try:
        # Ma'lumotlarni tahlil qilish
        analyzer = FacebookInsightsAnalyzer(file_path)
        data = analyzer.analyze()
        
        print("✅ Tahlil tugadi!")
        print("\n📝 Xisobot tayyorlanmoqda...")
        
        # Xisobot yaratish
        generator = ReportGenerator(data)
        output_file = generator.generate()
        
        print(f"\n🎉 Xisobot muvaffaqiyatli yaratildi!")
        print(f"📁 Fayl: {output_file}")
        print("\n" + "=" * 60)
        
    except Exception as e:
        print(f"\n❌ Xato yuz berdi: {str(e)}")
        print("\nMuammo haqida batafsil:")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()
