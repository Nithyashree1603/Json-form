const express = require('express');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 5000;

// Excel file configuration
const EXCEL_FILE_PATH = path.join(__dirname, 'form-data.xlsx');
const WORKSHEET_NAME = 'FormSubmissions';

// Middleware
app.use(cors({
  origin: [
    'http://localhost:3000', // React default
    'http://localhost:5173', // Vite default
    'http://localhost:4173' // Vite preview
  ],
  credentials: true,
  methods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'],
  allowedHeaders: ['Content-Type', 'Authorization']
}));

app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));

// Helper function to save data to Excel
const saveToExcel = (formData) => {
  try {
    let workbook;
    let worksheet;
    let existingData = [];

    // Check if Excel file already exists
    if (fs.existsSync(EXCEL_FILE_PATH)) {
      // Read existing workbook
      workbook = XLSX.readFile(EXCEL_FILE_PATH);
      
      // Check if worksheet exists
      if (workbook.SheetNames.includes(WORKSHEET_NAME)) {
        worksheet = workbook.Sheets[WORKSHEET_NAME];
        // Convert existing worksheet to JSON to get existing data
        existingData = XLSX.utils.sheet_to_json(worksheet);
      }
    } else {
      // Create new workbook
      workbook = XLSX.utils.book_new();
    }

    // Prepare new row data with timestamp
    const newRow = {
      ...formData,
      submittedAt: new Date().toISOString(),
      id: Date.now() // Simple ID based on timestamp
    };

    // Add new data to existing data
    existingData.push(newRow);

    // Create new worksheet with all data
    const newWorksheet = XLSX.utils.json_to_sheet(existingData);

    // Add or update worksheet in workbook
    if (workbook.SheetNames.includes(WORKSHEET_NAME)) {
      // Replace existing worksheet
      workbook.Sheets[WORKSHEET_NAME] = newWorksheet;
    } else {
      // Add new worksheet
      XLSX.utils.book_append_sheet(workbook, newWorksheet, WORKSHEET_NAME);
    }

    // Save workbook to file
    XLSX.writeFile(workbook, EXCEL_FILE_PATH);

    console.log(`✅ Data saved to Excel: ${EXCEL_FILE_PATH}`);
    return { success: true, rowCount: existingData.length };
  } catch (error) {
    console.error('❌ Error saving to Excel:', error);
    return { success: false, error: error.message };
  }
};

// Helper function to read data from Excel
const readFromExcel = () => {
  try {
    if (!fs.existsSync(EXCEL_FILE_PATH)) {
      return { success: true, data: [] };
    }

    const workbook = XLSX.readFile(EXCEL_FILE_PATH);
    
    if (!workbook.SheetNames.includes(WORKSHEET_NAME)) {
      return { success: true, data: [] };
    }

    const worksheet = workbook.Sheets[WORKSHEET_NAME];
    const data = XLSX.utils.sheet_to_json(worksheet);

    return { success: true, data };
  } catch (error) {
    console.error('❌ Error reading from Excel:', error);
    return { success: false, error: error.message };
  }
};

// Root route - fixes "Cannot GET /" error
app.get('/', (req, res) => {
  res.json({
    message: 'JsonForms Backend API Server is running!',
    status: 'success',
    timestamp: new Date().toISOString()
  });
});

// Health check endpoint
app.get('/health', (req, res) => {
  res.json({
    status: 'healthy',
    uptime: process.uptime(),
    timestamp: new Date().toISOString()
  });
});

// API Routes for your JsonForms app
app.post('/api/submit-form', (req, res) => {
  try {
    const formData = req.body;
    console.log('Received form data:', formData);

    // Save to Excel automatically
    const saveResult = saveToExcel(formData);

    if (saveResult.success) {
      res.json({
        success: true,
        message: `Form data saved to Excel successfully! Total records: ${saveResult.rowCount}`,
        data: formData,
        timestamp: new Date().toISOString(),
        excelPath: EXCEL_FILE_PATH
      });
    } else {
      res.status(500).json({
        success: false,
        message: 'Form received but failed to save to Excel',
        error: saveResult.error,
        data: formData
      });
    }
  } catch (error) {
    console.error('Error processing form data:', error);
    res.status(500).json({
      success: false,
      message: 'Error processing form data',
      error: error.message
    });
  }
});

// Get all saved form data from Excel
app.get('/api/form-data', (req, res) => {
  try {
    const readResult = readFromExcel();

    if (readResult.success) {
      res.json({
        success: true,
        data: readResult.data,
        count: readResult.data.length,
        message: `Retrieved ${readResult.data.length} records from Excel`
      });
    } else {
      res.status(500).json({
        success: false,
        message: 'Error reading data from Excel',
        error: readResult.error
      });
    }
  } catch (error) {
    console.error('Error fetching form data:', error);
    res.status(500).json({
      success: false,
      message: 'Error fetching form data',
      error: error.message
    });
  }
});

// Get Excel file info
app.get('/api/excel-info', (req, res) => {
  try {
    const fileExists = fs.existsSync(EXCEL_FILE_PATH);
    let fileStats = null;
    let recordCount = 0;

    if (fileExists) {
      fileStats = fs.statSync(EXCEL_FILE_PATH);
      const readResult = readFromExcel();
      if (readResult.success) {
        recordCount = readResult.data.length;
      }
    }

    res.json({
      success: true,
      excelFile: {
        path: EXCEL_FILE_PATH,
        exists: fileExists,
        recordCount: recordCount,
        lastModified: fileStats ? fileStats.mtime : null,
        size: fileStats ? fileStats.size : 0
      }
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      message: 'Error getting Excel file info',
      error: error.message
    });
  }
});

// Upload endpoint for file handling (if needed)
app.post('/api/upload', (req, res) => {
  try {
    // Handle file uploads here
    res.json({
      success: true,
      message: 'File uploaded successfully'
    });
  } catch (error) {
    console.error('Upload error:', error);
    res.status(500).json({
      success: false,
      message: 'Upload failed',
      error: error.message
    });
  }
});

// Error handling middleware
app.use((err, req, res, next) => {
  console.error(err.stack);
  res.status(500).json({
    success: false,
    message: 'Something went wrong!',
    error: process.env.NODE_ENV === 'development' ? err.message : 'Internal server error'
  });
});

// Handle 404 routes - Fixed wildcard syntax
app.use((req, res) => {
  res.status(404).json({
    success: false,
    message: `Route ${req.originalUrl} not found`
  });
});

// Start server
app.listen(PORT, () => {
  console.log(`🚀 Server running on port ${PORT}`);
  console.log(`🌍 Access at: http://localhost:${PORT}`);
  console.log(`📊 Health check: http://localhost:${PORT}/health`);
});

module.exports = app;