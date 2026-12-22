import logging

from ui_app import AjazzApp


if __name__ == "__main__":
    logging.basicConfig(level=logging.WARNING)
    app = AjazzApp()
    app.mainloop()
