# 🎓 Student Registration System


A modern <b>Python Tkinter Desktop Application</b> for managing student records efficiently.

![App Screenshot](Screenshot.png)


---

# 📌 Overview

The **Student Registration System** is a desktop application developed using **Python and Tkinter** that allows users to manage student information easily.

The system provides a simple graphical interface to:

✔ Register new students  
✔ Store student data in Excel  
✔ Upload profile pictures  
✔ Search student records  
✔ Update student information  

All student records are stored in an **Excel file (.xlsx)** while profile images are stored locally.

---

# ✨ Features

🧑‍🎓 Student Registration  
🔎 Search students by Registration Number  
📝 Update student records  
📸 Upload student profile image  
📊 Excel-based data storage  
🧹 Reset form instantly  
💻 Simple GUI interface  

---

# 🧾 Stored Information

The system records the following information:

| Field | Description |
|------|-------------|
| Registration Number | Unique student ID |
| Name | Student full name |
| Class | Academic class |
| Gender | Male / Female |
| Date of Birth | Student DOB |
| Registration Date | Date of entry |
| Religion | Student religion |
| Skills | Student skills |
| Father Name | Parent information |
| Mother Name | Parent information |
| Father Occupation | Parent job |
| Mother Occupation | Parent job |

---

# 🛠 Technologies Used

| Technology | Purpose |
|-----------|--------|
| Python | Main programming language |
| Tkinter | GUI development |
| Pillow (PIL) | Image handling |
| OpenPyXL | Excel file management |
| Pathlib | File system handling |

---

# 📂 Project Structure


Student-Registration-System
│
├── main.py
├── student_data.xlsx
│
├── images
│ ├── focus.png
│ ├── search.png
│ └── loading-arrow.png
│
└── student_Image


---

# ⚙ Installation

### 1️⃣ Clone the repository

```bash
git clone https://github.com/yourusername/student-registration-system.git
2️⃣ Install dependencies
pip install pillow openpyxl xlrd
3️⃣ Run the application
python main.py
🖼 Screenshot

Add a screenshot of your program here.

![App Screenshot](Screenshot.png)
🧠 How It Works

1️⃣ The program checks if student_data.xlsx exists.

2️⃣ If the file does not exist, the program automatically creates it.

3️⃣ Student information is saved into the Excel file.

4️⃣ Profile images are stored inside:

student_Image/
🚀 Future Improvements

This project can be improved by adding:

Student delete functionality

Login system

SQLite / MySQL database

Advanced search

Export to PDF

Dark mode UI

👨‍💻 Author

Mohammadreza Gharahgozlee

📍 Gatineau, Quebec, Canada
💻 GitHub:
https://github.com/rezagharahgozli

⭐ If you like this project

Give it a ⭐ on GitHub