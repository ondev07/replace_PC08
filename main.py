"""Main entry point for the application"""
import tkinter as tk
import os
import sys

# Add current directory to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ui import MainWindow


def main():
    """Main function"""
    # Get the directory where this script is located
    base_path = os.path.dirname(os.path.abspath(__file__))
    
    # Create root window
    root = tk.Tk()
    
    # Create main window
    app = MainWindow(root, base_path)
    
    # Run the application
    root.mainloop()


if __name__ == "__main__":
    main()
