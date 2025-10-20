Software Print Label ID Card NICO Tobelo (Labrint)
Status: Archived Project — built for employee ID and visitor card management.

Labrint is a Microsoft Access-based system designed to generate, store, and mass-print employee and visitor ID cards for an internal HR department.  
It allows admins to filter by department, export records, and generate printable layouts directly from Access forms and reports.

Originally created as a small-scale in-house solution to simplify badge management before migrating to web-based tools.

Key Features:
- Employee record management and Visitor Card Printer by Quantity
- QR Code Identification Creator and Printer (Using Employee ID).
- Filter by department.
- Auto-fill ID card templates with profile photos
- Mass-print ID cards by selected group
- Built-in VBA automation for printing
- Database integration with employee master data

Technologies Used: 
- Microsoft Access 2016 (.accdb)
- VBA (Visual Basic for Applications) for form automation
- Access Reports for ID card templates
- Optional connection to Excel for import/export

Labrint-Access-Project/
 ├── Labrint.accdb               # Main Access project file
 ├── README.txt                  # Project description
 ├── exports/                    # Exported VBA Classes and SQL Modules
 └── screenshots/                # Example screenshots of UI and reports

Instructions (Indonesian)

Folder LABRINT terdapat Database Access yang mengandung Software Print Label tersebut.
Dalam folder juga terdapat foto-foto karyawan yang bisa ditunjukan dalam software tersebut.
Ketika mengakses Employee Database, pada column Foto terdapat path (E:) secara default. Ini dapat diubah dalam software, tetapi, untuk dapat memperlihat foto-foto dalam software, maka harus diletakan di tempat penyimpanan dalam perangkat dengan path name (E:)

Apabila tidak ada foto dalam Employee Database, maka ikuti Langkah-Langkah tersebut: 
1. Masuk dalam folder "Photos".
2. Pencet Ctrl + A
3. Kick Kanan dan klik "Copy as Path" atau pencet Ctrl + Shift + C
4. Masuk pada Employee Database dan dibawah Column "Foto" di table yang didisplay, tekan Ctrl + V.
5. Aksi tersebut akan menggantikan path foto dibawahnya dengan path yang baru saja di copy.


Untuk menjalankan Executable, bisa gunakan Microsoft Access Runtime. Bisa didownload pada link berikut: 
https://support.microsoft.com/en-gb/office/download-and-install-microsoft-365-access-runtime-185c5a32-8ba9-491e-ac76-91cbe3ea09c9 (Download yang x64). 

Namun, lebih baik menggunakan Microsoft Access untuk kegunaaan Maksimal. Microsoft Access dapat diperoleh dalam NAS IT pada folder Software, and menginstall installer dalam folder "Microsoft Project". 


Notes
This project was built as an internal prototype and is no longer under development.  
It’s kept here for reference and educational purposes.

Author
Created by Muhammad Alvan Ismail
[GitHub Profile] (https://github.com/AlvanIsmail)