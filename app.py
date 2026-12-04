"""Application entry point."""

from tkinter import messagebox

from database.db import BACKUP_DIR
from ui.app_window import AppWindow


if __name__ == "__main__":
    try:
        app = AppWindow()
        app.mainloop()
    except Exception as exc:
        messagebox.showerror(
            "Falha ao iniciar o Comparador de Preços",
            f"O app encontrou um erro e não conseguiu continuar.\n\nDetalhes: {exc}\n\nSe o erro envolver o banco de dados, procure uma cópia em: {BACKUP_DIR}",
        )
