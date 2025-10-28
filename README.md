# 🤖 chatgpchris PDF Merger & Splitter

A simple, graphical user interface (GUI) application for **Windows** designed for merging and splitting PDF files quickly.

---

## 🛠️ How to Create and Run the App

This application is built as a single Python script that handles its own setup.

1.  **Prerequisites:** Ensure you have **Python 3.x** installed on your Windows system.
2.  **Download:** Save the file `chatgpchris_pdf_merger_splitter.py` to your computer.
3.  **Initial Run:** Run the script once.

### Automatic Setup

* **Dependency Installation:** The script will automatically check for and install the necessary Python libraries (**`pikepdf`** and **`pywin32`**) upon its first execution.
* **Desktop Shortcut:** A desktop shortcut named **`chatgpchris_pdf_merger_splitter.lnk`** will be automatically created on your desktop.

### Future Use

After the first run, you can launch the application by either:
* Double-clicking the **Desktop Shortcut** (`.lnk` file).
* Running the original **Python script** again.

---

## ⚙️ Technologies Used

This application relies on the following key Python components:

* **Python (3.x):** The core programming language used to build the application logic and GUI.
* **Tkinter:** Python's standard GUI library, used to create the simple, native desktop window and its elements (buttons, labels, entry boxes).
* **`pikepdf`:** A powerful Python library for **reading, manipulating, and writing PDF files**. This library handles all the complex operations of page extraction (splitting) and document concatenation (merging).
* **`pywin32` (Specifically `win32com`):** A module that provides access to many of the **Windows API** features from Python. In this application, it is used specifically to **create the desktop shortcut (`.lnk`)** file for ease of use.

## Disclaimer:

This software is a neutral tool for modifying PDF documents. The user is solely responsible for ensuring that they have the legal right (e.g., ownership, license, or explicit permission) to merge or split any PDF files they process using this application. The developer is not responsible for any copyright infringement or violation of digital rights management (DRM) that may result from the misuse of this tool.
