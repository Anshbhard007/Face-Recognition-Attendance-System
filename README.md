# Face Recognition Attendance System

A desktop-based attendance management system built with Python and computer vision. The application uses face detection and recognition to identify registered individuals, record attendance, and generate attendance reports.

> **Project status:** Under development

## Overview

The Face Recognition Attendance System is designed to simplify attendance tracking using a webcam. It provides an interface for managing people, capturing face samples, recording attendance, and viewing attendance history.

The system is intended for educational institutions, classrooms, and small organizations.

## Features

- Face detection using OpenCV YuNet
- Face recognition using OpenCV SFace
- Webcam-based attendance marking
- Person enrollment and face sample capture
- Attendance records stored in SQLite
- Attendance history and search
- Dashboard for attendance statistics
- Export attendance data to CSV
- Monthly attendance reports
- Modern desktop user interface
- Error handling for camera and recognition issues

*Features may change as development progresses.*

## Technologies Used

| Technology | Purpose |
|---|---|
| Python | Application development |
| OpenCV | Face detection and recognition |
| YuNet | Face detection model |
| SFace | Face recognition model |
| NumPy | Numerical operations |
| SQLite | Local database |
| Pandas | Attendance data processing |
| Tkinter / ttk | Desktop GUI |
| Pillow | Image processing |

## Project Structure

```text
Face-Recognition-Attendance-System/
│
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
│
├── models/
│   └── Model files
│
├── database/
│   └── SQLite database
│
└── exports/
    └── Generated reports
```

The actual structure may change as the project develops.

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/Anshbhard007/Face-Recognition-Attendance-System.git
```

### 2. Navigate to the project directory

```bash
cd Face-Recognition-Attendance-System
```

### 3. Create a virtual environment

```bash
python -m venv .venv
```

Activate it on Windows:

```powershell
.venv\Scripts\activate
```

### 4. Install dependencies

```bash
pip install -r requirements.txt
```

## Run the Application

Start the application using:

```bash
python app.py
```

Make sure your webcam is connected and available.

## How to Use

1. Launch the application.
2. Register a person by entering their details.
3. Capture face samples using the webcam.
4. Start the attendance session.
5. Allow the system to detect and recognize registered faces.
6. Review attendance records and reports.

## Face Recognition

The application uses OpenCV's YuNet model for face detection and SFace for face recognition.

The recognition process generally includes:

1. Detecting a face in the camera frame.
2. Aligning and preprocessing the detected face.
3. Extracting a face feature representation.
4. Comparing it with registered face representations.
5. Identifying the person when the similarity score meets the configured threshold.

Face recognition is not perfect. Accuracy can be affected by lighting, camera quality, face angle, and changes in appearance.

## Database

Attendance information is stored locally using SQLite.

The database may contain:

- Person details
- Face recognition data
- Attendance timestamps
- Attendance status
- Check-in and check-out records

## Privacy and Security

This project processes biometric data, which requires careful handling.

- Obtain consent before collecting face data.
- Do not upload personal face images or biometric data to a public repository.
- Keep the attendance database private.
- Store credentials securely using environment variables.
- Restrict access to attendance records.
- Use the system in accordance with applicable privacy and data protection requirements.

## Future Improvements

- Advanced attendance analytics
- PDF and Excel report generation
- Class and timetable management
- Email and WhatsApp notifications
- Improved liveness detection
- Backup and restore functionality
- Role-based access control

## Contributing

Contributions, suggestions, and bug reports are welcome.

1. Fork the repository.
2. Create a new branch.
3. Make your changes.
4. Submit a pull request.

## Disclaimer

This project is developed for educational and demonstration purposes. Face recognition results may not always be accurate. Attendance records should be reviewed when necessary.

## Author

Ansh Bhardwaj

GitHub: [Anshbhard007](https://github.com/Anshbhard007)
