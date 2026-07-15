from src.excel_processor import process_all_excel


if __name__ == "__main__":
    out_path = process_all_excel()
    print(f"Готово. Итоговый файл: {out_path}")

