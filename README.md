# Employee Time Clock System

A desktop application for managing employee clock-in and clock-out records with Excel and CSV export functionality.

![Time Clock System](https://img.shields.io/badge/Python-3.7+-blue.svg) ![Platform](https://img.shields.io/badge/Platform-Windows-lightgrey.svg) ![License](https://img.shields.io/badge/License-MIT-green.svg)

## 🚀 Quick Start

### Option 1: Download Pre-built Executable (Easiest)
1. Download the latest `TimeClockSystem.exe` from the [Releases](../../releases) page
2. Double-click to run - **No installation required!**
3. Works on any Windows PC (7, 8, 10, 11)

### Option 2: Build from Source
1. **Clone this repository**:
   ```bash
   git clone https://github.com/yourusername/employee-time-clock-system.git
   cd employee-time-clock-system
   ```

2. **Install Python dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application**:
   ```bash
   python ClockInOutManagementSystem.py
   ```

## 🛠️ Build Your Own Executable

Create a standalone `.exe` file that works on any Windows PC:
```bash
  python UniversalExecutableBuilder.py
```

**That's it!** The script will:
- ✅ Check and install all dependencies
- ✅ Auto-detect your Python environment
- ✅ Create a universal executable in `dist/TimeClockSystem.exe`

## 📋 Features

### 👤 User Mode
- **Employee Selection**: Choose from dropdown menu
- **One-Click Clock In/Out**: Simple time recording
- **Real-Time Display**: View today's attendance records instantly
- **Multiple Sessions**: Support for breaks, overtime, and shift work
- **Automatic Duration Calculation**: Hours and minutes worked

### 🔧 Admin Mode
- **Secure Access**: Password protected (default: `admin123`)
- **Employee Management**: Add/remove employees easily
- **Complete Records View**: See all attendance data in organized table
- **Excel and CSV Export**: All data saved in `.xlsx` or `.csv` format
- **Data Management**: Clear records when needed
- **Settings**: Change admin password

## 💾 Data Storage

- **📊 Excel/CSV Files**: All records automatically saved in `attendance_records.xlsx` or `.csv`
- **⚙️ Configuration**: Settings stored in `config.json`
- **📁 Portable**: All files created in the same folder as the application

## 🖥️ Screenshots

### Main Interface
- Clean, intuitive design
- Real-time clock display
- Easy employee selection
- Large, clear buttons for clock in/out

### Admin Panel
- Comprehensive records view
- Employee management tools
- Data export capabilities

## 🔧 Technical Specifications

- **Language**: Python 3.7+
- **GUI Framework**: Tkinter (built-in)
- **Excel/CSV Integration**: OpenPyXL and CSV module
- **Packaging**: PyInstaller
- **Platform**: Windows (7, 8, 10, 11)
- **Executable Size**: ~15-20MB (all dependencies included)
- **Dependencies**: None (for end users running the .exe)

## 📁 Project Structure

- **ClockInOutManagementSystem.py** - Main application
- **build_exe.py** - Build script for creating .exe  
- **requirements.txt** - Python dependencies
- **README.md** - This file
- **.gitignore** - Git ignore rules

## 🎯 Use Cases

- **Small Businesses**: Track employee hours easily
- **Remote Teams**: Simple time logging solution
- **Freelancers**: Personal time tracking
- **Small Offices**: Replace paper timesheets
- **Project Teams**: Track work sessions

## 🚀 Getting Started for End Users

1. **Download** the `TimeClockSystem.exe` file
2. **Place it** in any folder on your computer
3. **Double-click** to run
4. **Set up employees** via Admin Mode
5. **Start tracking time!**

## 👨‍💻 Getting Started for Developers

1. **Clone the repository**
2. **Install dependencies**: `pip install -r requirements.txt`
3. **Run directly**: `python ClockInOutManagementSystem.py`
4. **Build executable**: `python UniversalExecutableBuilder.py`

## ❓ Frequently Asked Questions

**Q: Does this work on Mac or Linux?**  
A: Currently Windows only. The Python source code can run on other platforms, but the executable builder is Windows-specific.

**Q: Can I customize the employee list?**  
A: Yes! Use Admin Mode to add/remove employees easily.

**Q: Where are my records stored?**  
A: In an Excel file called `attendance_records.xlsx` or CSV file in the same folder as the application, depending on your settings.

**Q: Can I backup my data?**  
A: Yes! Simply copy the `attendance_records.xlsx` (or `.csv`) and `config.json` files.

**Q: Is my data secure?**  
A: Data is stored locally on your computer. Admin functions are password protected.

## 🤝 Contributing

Contributions are welcome! Please feel free to:

1. **Fork** the repository
2. **Create** a feature branch (`git checkout -b feature/amazing-feature`)
3. **Commit** your changes (`git commit -m 'Add some amazing feature'`)
4. **Push** to the branch (`git push origin feature/amazing-feature`)
5. **Open** a Pull Request

## 🐛 Bug Reports & Feature Requests

Found a bug or have a feature request? Please [open an issue](../../issues) with:
- Clear description of the problem/request
- Steps to reproduce (for bugs)
- Your Windows version and Python version (if applicable)

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- Built with Python and Tkinter
- Excel integration powered by OpenPyXL
- Executable creation with PyInstaller

## 📞 Support

If you encounter any issues:

1. **Check** that all files are in the same directory
2. **Run** `pip install -r requirements.txt` if building from source
3. **Try** running `python UniversalExecutableBuilder.py` to rebuild the executable
4. **Open an issue** on GitHub with details about your problem

---

**⭐ If this project helps you, please consider giving it a star on GitHub!**

**Made with ❤️ for businesses and teams who want simple, effective time tracking.**