from dotenv import load_dotenv
from controller import ReportController

def main():
    load_dotenv()
    app = ReportController()
    app.run()

if __name__ == "__main__":
    main()
