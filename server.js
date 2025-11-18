const express = require('express');
const multer = require('multer');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const app = express();
app.use(cors());
app.use(express.static('public'));

// --- File Upload Configuration ---
const storage = multer.diskStorage({
    destination: (req, file, cb) => {
        const dir = './uploads';
        if (!fs.existsSync(dir)) fs.mkdirSync(dir);
        cb(null, dir);
    },
    filename: (req, file, cb) => {
        // Save image with timestamp to prevent duplicates
        cb(null, Date.now() + '-' + file.originalname);
    }
});
const upload = multer({ storage: storage });

// --- Excel Helper Function ---
const EXCEL_FILE = 'Tournament_Entries.xlsx';

function saveToExcel(data) {
    let workbook;
    
    // 1. Load existing workbook or create new one
    if (fs.existsSync(EXCEL_FILE)) {
        workbook = XLSX.readFile(EXCEL_FILE);
    } else {
        workbook = XLSX.utils.book_new();
    }

    // 2. Sanitize Category Name (Excel sheets can't have special chars like / \ ? * [ ])
    // We'll use the Category name as the Sheet Name
    let sheetName = data.category.replace(/[\\/?*[\]]/g, "");
    
    // Excel sheet names max length is 31 chars
    if (sheetName.length > 31) {
        sheetName = sheetName.substring(0, 31);
    }

    // 3. Prepare the Row Data
    const newRow = {
        "Full Name": data.name,
        "Phone": data.phone,
        "Email": data.email,
        "Gender": data.gender,
        "Age": data.age,
        "Category": data.category,
        "Partner Name": data.partnerName || "N/A",
        "Amount Paid": data.amountPaid,
        "Transaction ID": data.transactionId,
        "Screenshot": data.screenshotPath, // Local path to image
        "Date Registered": new Date().toLocaleString()
    };

    // 4. Check if Sheet exists for this Category
    let worksheet = workbook.Sheets[sheetName];
    
    if (worksheet) {
        // Append to existing sheet
        const existingData = XLSX.utils.sheet_to_json(worksheet);
        existingData.push(newRow);
        const newWorksheet = XLSX.utils.json_to_sheet(existingData);
        workbook.Sheets[sheetName] = newWorksheet;
    } else {
        // Create new sheet
        const newWorksheet = XLSX.utils.json_to_sheet([newRow]);
        XLSX.utils.book_append_sheet(workbook, newWorksheet, sheetName);
    }

    // 5. Write file
    XLSX.writeFile(workbook, EXCEL_FILE);
}

// --- Routes ---

// Register Endpoint
app.post('/register', upload.single('paymentScreenshot'), (req, res) => {
    try {
        const formData = req.body;
        
        // Add file path to data object
        const dataToSave = {
            ...formData,
            screenshotPath: req.file ? req.file.path : 'No Image'
        };

        // Save to Excel
        saveToExcel(dataToSave);

        console.log(`New Entry added to sheet: ${formData.category}`);
        res.status(200).json({ success: true, message: "Registered and saved to Excel!" });

    } catch (err) {
        console.error(err);
        res.status(500).json({ success: false, message: "Server Error: Could not save to Excel." });
    }
});

// Admin Endpoint (Optional: Read Excel data as JSON for frontend)
app.get('/admin/data', (req, res) => {
    if (!fs.existsSync(EXCEL_FILE)) {
        return res.json([]); 
    }
    const workbook = XLSX.readFile(EXCEL_FILE);
    let allData = [];
    
    workbook.SheetNames.forEach(sheetName => {
        const sheetData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
        allData.push({ category: sheetName, participants: sheetData });
    });
    
    res.json(allData);
});

// Start Server
app.listen(3000, () => {
    console.log("Server running at http://localhost:3000");
    console.log("Data will be saved to 'Tournament_Entries.xlsx'");
});