# Spirometry Report Generator

Desktop application to streamline the generation of medical spirometry reports. Developed for use in hospitals and healthcare centers.

## 🎯 Purpose

This application was created to streamline the workflow at the hospital where I work, enabling fast and structured spirometry report generation. It benefits both medical staff and secretarial personnel, making patient reports and medical records available more quickly.

## ✨ Features

- **Fast report generation**: Creates Word documents with a single click
- **Intuitive interface**: Designed with CustomTkinter for ease of use
- **Multiple respiratory pattern support**: Normal, Obstructive, Restrictive, Mixed
- **Bronchodilator test**: Option to mark positive results
- **Excel batch loading**: Process patient batches from Excel files
- **6-minute walk test**: Optional integration with exercise testing
- **Insurance reports**: Automatic generation of additional documents for insurance companies
- **Large, readable text**: Optimized for elderly patients with better spacing and typography

## 📸 Screenshots

### Main Interface
Modern dark-themed interface designed to facilitate medical data entry.

![Main Interface](screenshots/01-interfaz-principal.png)

### Complete Workflow
Form filled with patient data, moderate obstructive pattern, and bronchodilator positive option marked.

![Complete Form](screenshots/02-formulario-completo.png)

### Successful Generation
Confirmation of successfully generated reports, ready to deliver to the patient.

![Success Message](screenshots/03-generacion-exitosa.png)

## 📋 Requirements

- Python 3.8+
- Windows 7 or higher

## 🚀 Installation

### Option 1: Executable (Recommended)
1. Download `SpirometryReportGenerator.exe` from the `dist/` folder
2. Place it in the desired location
3. Run directly

### Option 2: From source code
```bash
# Clone repository
git clone https://github.com/tonysoprano33/espiro-informes.git
cd espiro-informes

# Install dependencies
pip install -r requirements.txt

# Run
python main.py
```

## 📦 Dependencies

```
customtkinter>=5.0.0
python-docx>=0.8.11
pandas>=1.5.0
openpyxl>=3.0.0
```

## 📝 Usage

1. **Enter patient data**: Name, ID, referring physician
2. **Complete values**: SpO2, Heart Rate
3. **Select pattern**: Normal, Obstructive, Restrictive, or Mixed
4. **Mark options**: Positive bronchodilator, include walk test, etc.
5. **Generate report**: Click "Generate Report" or load from Excel

Reports are automatically saved to the `Informes/YYYY-MM-DD/` folder

## 🏥 Usage Context

Application developed for professional use in hospitals and healthcare centers where respiratory function studies are performed. It facilitates:

- Reduced report generation time
- Format standardization
- Better organization of medical records
- Optimized workflow between physicians and administrative staff

## 🔧 Project Structure

```
espiro/
├── main.py                      # Main application
├── requirements.txt             # Dependencies
├── README.md                    # This file
├── screenshots/                # UI screenshots
├── dist/
│   └── GeneradorInformesRespiratorios.exe  # Executable
└── Informes/                    # Output folder (auto-generated)
```

## 📄 License

Internal use / Proprietary

## 👤 Author

Developed by a healthcare professional to optimize daily work at the hospital.

---

*Optimizing medical workflow, one report at a time.*
