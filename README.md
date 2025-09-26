# 📁 About the Project

This project was developed as a customized process automation solution for repetitive tasks and cloud-based document management.

## ⚙️ Automated Report Download and Upload with Heroku

Automates the daily download of a PDF file from a web source, processes it locally, and uploads it to a specific folder in SharePoint.  
The entire workflow is implemented in Python and hosted on Heroku, which runs it daily at **10:00 a.m. (Ecuador time).**

## 🧠 Technologies Used

- Python 3.x  
- Heroku (Scheduler + Dynos)  
- OneDrive/SharePoint API  
- Selenium  
- Requests  
- Logging
- Token Azure

## 🗂️ Project Structure
project/
│
├── worker.py               # Main script that runs the entire flow
├── requirements.txt        # Required dependencies for the Heroku environment
├── runtime.txt             # Python version used in Heroku
└── Procfile                # Defines how the script is executed on Heroku
└── .....


## 📄 Rights

This project is the property of **WellPerf**.  
Developed and adapted by **Kevin Maldonado** for the purpose of automating and improving document management processes.

© 2025 WellPerf. All rights reserved.

