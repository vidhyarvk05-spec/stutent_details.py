# 📄 Automated Lab Record Generator

A Python and Streamlit web application that automates the creation of formatted college laboratory records. Students can enter their academic details, upload raw Python (`.py`) experiment scripts, and automatically generate a print-ready Microsoft Word (`.docx`) manual complete with a cover page, index table, source code, and real-time execution outputs.

---

## ✨ Key Features

* **Dynamic Student Details Form:** Interactive sidebar to enter College Name, Department, Student Name, Register Number, Year/Semester, Subject Code, and Submission Date.
* **Automated Cover Page & Index Table:** Generates a structured cover page with a bordered student metadata table and a pre-filled Index table on Page 2.
* **Live Code Execution & Output Capture:** Runs each uploaded `.py` script safely in an isolated temporary environment via `subprocess` and captures standard output or error logs automatically.
* **Standardized Lab Formatting:** Formats every experiment with consistent headings for **Aim**, **Program Code** (monospaced `Consolas` font), **Output**, and **Result**, separated by clean page breaks.
* **One-Click `.docx` Download:** Exports the final document named dynamically using the student's register number and subject code (e.g., `710023104001_CS3491_Lab_Record.docx`).

---

## 🛠️ Tech Stack

* **Language:** Python 3.10+
* **Web Interface:** [Streamlit](https://streamlit.io)
* **Document Generation:** [python-docx](https://readthedocs.io)
* **Process Execution:** Python `subprocess` & `tempfile`

---

## 📂 Project Structure

```text
auto-lab-record-generator/
├── app.py              # Main Streamlit web application & DOCX generator
├── requirements.txt    # Python dependencies
└── README.md           # Project documentation
```

---

## 🚀 Getting Started

### 1. Clone the Repository
```bash
git clone https://github.com
cd auto-lab-record-generator
```

### 2. Install Dependencies
Make sure Python is installed, then install the required packages:
```bash
pip install -r requirements.txt
```
*(Or install directly via `pip install streamlit python-docx`)*

### 3. Run the Application
Launch the Streamlit server using:
```bash
python -m streamlit run app.py
```
The web interface will open automatically in your browser at `http://localhost:8501`.

---

## 📖 How to Use

1. **Fill in Student Details:** Open the left sidebar and enter your college, department, name, register number, semester, and subject information.
2. **Upload Experiments:** Click **Browse files** and select one or more `.py` files (naming them sequentially like `exp01_hello_world.py`, `exp02_sorting.py` keeps the index sorted).
3. **Generate & Download:** Click **Generate Lab Record (.docx)** and download your ready-to-print Word document.

---

## 🔮 Future Enhancements

* [ ] Add support for C, C++, and Java source file execution.
* [ ] Integrate an LLM API to auto-generate **Algorithms** and **Viva Questions** for each experiment.
* [ ] Add direct `.pdf` export alongside `.docx`.
* [ ] Batch generation mode using a student roster `.csv` file.

---

## 📄 License

This project is open-source and available under the [MIT License](LICENSE).
# stutent_details.py
