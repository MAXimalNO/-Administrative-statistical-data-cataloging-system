import sys
from logic import process_excel_files, process_and_move_subfolders
from gui import FileManagerApp
from PyQt6.QtWidgets import QApplication


def main():
    """
    Точка входа приложения.
    - Инициализирует корневую папку для хранения файлов.
    - Выполняет предварительную обработку подпапок и файлов.
    - Запускает графический интерфейс приложения.
    """
    # Определение корневой папки для хранения файлов
    root_folder = "project"

    # Обработка подпапок: перемещение файлов в корневую папку и удаление пустых подпапок
    process_and_move_subfolders(root_folder)

    # Обработка всех Excel-файлов в корневой папке (разделение и создание txt-файлов)
    process_excel_files(root_folder)

    # Инициализация и запуск графического интерфейса
    app = QApplication(sys.argv)
    window = FileManagerApp(root_folder)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()