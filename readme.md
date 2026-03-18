# eBay Product Scraper (Python)

This guide explains **only how to install requirements and run the project**.

---

## 1️⃣ Prerequisites

Make sure you have the following installed:

* **Python 3.10 or newer**
* **pip** (comes with Python)

Check versions:

```bash
python --version
pip --version
```

---

## 2️⃣ Install Requirements

From the project root folder, run:

```bash
pip install -r requirements.txt
```

If `requirements.txt` does not exist, install manually:

```bash
pip install requests beautifulsoup4 lxml openpyxl
```

---

## 3️⃣ Run the Scraper

Activate your virtual environment if you are using one:

```bash
source .venv/bin/activate   # macOS / Linux
```

Then run:

```bash
python main.py
```

---

## 4️⃣ Output

* Excel files (`.xlsx`) will be generated automatically
* Each **category** creates a **separate Excel file**
* Files are saved in the **same folder** as `main.py`

---

## 5️⃣ Notes

* The script uses **mobile eBay pages** to avoid blocking
* Do not run too frequently (wait a few seconds between runs)

---

✅ Done! The scraper should now run successfully.
