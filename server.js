const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');
const cors = require('cors');

const app = express();
const PORT = 3000;

// Middleware
app.use(cors());
app.use(express.static('.')); // Serve all files from current directory
app.use(express.json());

// Configure multer for file uploads
const storage = multer.diskStorage({
    destination: (req, file, cb) => {
        const uploadDir = 'uploads/';
        if (!fs.existsSync(uploadDir)) {
            fs.mkdirSync(uploadDir);
        }
        cb(null, uploadDir);
    },
    filename: (req, file, cb) => {
        cb(null, Date.now() + '-' + file.originalname);
    }
});

const upload = multer({ 
    storage: storage,
    fileFilter: (req, file, cb) => {
        if (file.mimetype.includes('excel') || file.mimetype.includes('spreadsheetml')) {
            cb(null, true);
        } else {
            cb(new Error('Please upload only Excel files'));
        }
    },
    limits: { fileSize: 10 * 1024 * 1024 } // 10MB limit
});

// Routes
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'index.html'));
});

app.get('/upload.html', (req, res) => {
    res.sendFile(path.join(__dirname, 'upload.html'));
});

// Analyze Excel endpoint
app.post('/analyze', upload.single('excelFile'), (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ 
                success: false, 
                error: 'No file uploaded' 
            });
        }

        // Read the uploaded Excel file
        const workbook = XLSX.readFile(req.file.path);
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        // Convert to JSON
        const data = XLSX.utils.sheet_to_json(worksheet);
        
        if (data.length === 0) {
            return res.status(400).json({ 
                success: false, 
                error: 'Excel file is empty' 
            });
        }

        // Initialize counters
        const counts = {
            Dayscholar_FN: 0,
            Dayscholar_AN: 0,
            Hosteller_FN: 0,
            Hosteller_AN: 0
        };

        let totalStudents = 0;
        let dayscholars = 0;
        let hostellers = 0;
        let fnSession = 0;
        let anSession = 0;

        // Process each row
        data.forEach(row => {
            totalStudents++;
            
            const session = (row.Session || row.session || '').toString().toUpperCase();
            const studentType = (row.StudentType || row.studentType || row['Student Type'] || '').toString();
            
            let isDayscholar = false;
            let isHosteller = false;
            
            // Check student type
            if (studentType.toLowerCase().includes('dayscholar') || 
                studentType.toLowerCase().includes('day scholar')) {
                isDayscholar = true;
                dayscholars++;
            } else if (studentType.toLowerCase().includes('hosteller')) {
                isHosteller = true;
                hostellers++;
            }
            
            // Check session and update counts
            if (session === 'FN') {
                fnSession++;
                if (isDayscholar) counts.Dayscholar_FN++;
                if (isHosteller) counts.Hosteller_FN++;
            } else if (session === 'AN') {
                anSession++;
                if (isDayscholar) counts.Dayscholar_AN++;
                if (isHosteller) counts.Hosteller_AN++;
            }
        });

        // Create summary object
        const summary = {
            totalStudents,
            dayscholars,
            hostellers,
            fnSession,
            anSession
        };

        // Generate result workbook
        const resultWorkbook = XLSX.utils.book_new();
        
        // Summary sheet
        const summaryData = [
            ['Analysis Report', ''],
            ['Generated Date', new Date().toLocaleString()],
            ['', ''],
            ['SUMMARY', 'Count'],
            ['Total Students', summary.totalStudents],
            ['Total Dayscholars', summary.dayscholars],
            ['Total Hostellers', summary.hostellers],
            ['FN Session Students', summary.fnSession],
            ['AN Session Students', summary.anSession],
            ['', ''],
            ['DETAILED BREAKDOWN', 'Count'],
            ['Dayscholar - FN Session', counts.Dayscholar_FN],
            ['Dayscholar - AN Session', counts.Dayscholar_AN],
            ['Hosteller - FN Session', counts.Hosteller_FN],
            ['Hosteller - AN Session', counts.Hosteller_AN]
        ];
        
        const summarySheet = XLSX.utils.aoa_to_sheet(summaryData);
        XLSX.utils.book_append_sheet(resultWorkbook, summarySheet, 'Summary');

        // Raw data sheet (optional)
        const rawDataSheet = XLSX.utils.json_to_sheet(data);
        XLSX.utils.book_append_sheet(resultWorkbook, rawDataSheet, 'Original Data');

        // Save result file
        const resultFileName = `analysis-result-${Date.now()}.xlsx`;
        const resultFilePath = path.join('uploads', resultFileName);
        XLSX.writeFile(resultWorkbook, resultFilePath);

        // Send response
        res.json({
            success: true,
            data: {
                counts,
                summary
            },
            downloadUrl: `/download/${resultFileName}`
        });

    } catch (error) {
        console.error('Analysis error:', error);
        res.status(500).json({ 
            success: false, 
            error: error.message || 'Analysis failed' 
        });
    }
});

// Download endpoint
app.get('/download/:filename', (req, res) => {
    const filePath = path.join(__dirname, 'uploads', req.params.filename);
    
    if (fs.existsSync(filePath)) {
        res.download(filePath, `analysis-report-${Date.now()}.xlsx`, (err) => {
            if (err) {
                console.error('Download error:', err);
            }
            // Clean up file after download (optional)
            setTimeout(() => {
                if (fs.existsSync(filePath)) {
                    fs.unlinkSync(filePath);
                }
            }, 5000);
        });
    } else {
        res.status(404).send('File not found');
    }
});

// Clean up uploaded files (optional cleanup function)
function cleanupOldFiles() {
    const uploadsDir = 'uploads/';
    if (fs.existsSync(uploadsDir)) {
        const files = fs.readdirSync(uploadsDir);
        const now = Date.now();
        
        files.forEach(file => {
            const filePath = path.join(uploadsDir, file);
            const stats = fs.statSync(filePath);
            const fileAge = now - stats.mtimeMs;
            
            // Delete files older than 1 hour
            if (fileAge > 60 * 60 * 1000) {
                fs.unlinkSync(filePath);
                console.log(`Cleaned up old file: ${file}`);
            }
        });
    }
}

// Schedule cleanup every hour
setInterval(cleanupOldFiles, 60 * 60 * 1000);

// Start server
app.listen(PORT, () => {
    console.log(`Server running at http://localhost:${PORT}`);
    console.log(`Access the application at http://localhost:${PORT}/index.html`);
    console.log(`Analysis portal at http://localhost:${PORT}/upload.html`);
});