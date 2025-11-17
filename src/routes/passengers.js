const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const fs = require('fs');
const {
  getAllPassengers,
  getPassengerById,
  addPassengers,
  updatePassenger,
  deletePassenger,
  readPassengers,
  UPLOADS_DIR,
  ensureDirectories,
  deleteFileRecord
} = require('../utils/fileStorage');

const router = express.Router();

ensureDirectories();

const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    cb(null, UPLOADS_DIR);
  },
  filename: (req, file, cb) => {
    cb(null, path.basename(file.originalname));
  }
});

const upload = multer({
  storage: storage,
  fileFilter: (req, file, cb) => {
    const allowedExtensions = ['.xlsx'];
    const ext = path.extname(file.originalname).toLowerCase();
    if (allowedExtensions.includes(ext)) {
      cb(null, true);
    } else {
      cb(new Error('Only Excel files (.xlsx) are allowed'));
    }
  },
  limits: { fileSize: 1 * 1024 * 1024 }
});

const VALID_GENDERS = ['Male', 'Female', 'Unknown'];
const FLIGHT_REGEX = /^[A-Z0-9]{2}[0-9]{2,4}$/;
const NAME_REGEX = /^[A-Z][a-z]{0,19}$/;
const NATIONALITY_REGEX = /^[A-Z]{3}$/;

const columnKeys = {
  firstName: ['First Name', 'First name', 'FirstName', 'first_name'],
  lastName: ['Last Name', 'Last name', 'LastName', 'last_name'],
  gender: ['Gender', 'gender'],
  dateOfBirth: ['Date of Birth', 'Date of birth', 'DateOfBirth', 'DOB', 'date_of_birth'],
  nationality: ['Nationality', 'nationality']
};

const getValue = (row, keys) => {
  for (const key of keys) {
    if (row[key] !== undefined && row[key] !== null) {
      return String(row[key]).trim();
    }
  }
  return '';
};

const getRawValue = (row, keys) => {
  for (const key of keys) {
    if (row[key] !== undefined && row[key] !== null && row[key] !== '') {
      return row[key];
    }
  }
  return '';
};

const excelSerialToDate = (serial) => {
  try {
    const parsed = xlsx.SSF.parse_date_code(serial);
    return new Date(parsed.y, parsed.m - 1, parsed.d);
  } catch (error) {
    return new Date((serial - 25569) * 86400 * 1000);
  }
};

const parseDate = (value) => {
  if (!value && value !== 0) return null;
  if (value instanceof Date) return value;
  if (typeof value === 'number') return excelSerialToDate(value);

  const str = String(value).trim();
  if (!str) return null;

  const match = str.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})$/);
  if (match) {
    const day = parseInt(match[1], 10);
    const month = parseInt(match[2], 10) - 1;
    const year = parseInt(match[3], 10);
    const normalizedYear = year < 100 ? 2000 + year : year;
    return new Date(normalizedYear, month, day);
  }

  const parsed = new Date(str);
  return isNaN(parsed.getTime()) ? null : parsed;
};

const formatDate = (value) => {
  if (!value) return '';

  if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const [year, month, day] = value.split('-');
    return `${day}-${month}-${year}`;
  }

  const date = new Date(value);
  if (isNaN(date.getTime())) return value;
  const day = String(date.getUTCDate()).padStart(2, '0');
  const month = String(date.getUTCMonth() + 1).padStart(2, '0');
  const year = date.getUTCFullYear();
  return `${day}-${month}-${year}`;
};

const validateRow = (row, index) => {
  const rowNumber = index + 2;
  const issues = [];

  const firstName = getValue(row, columnKeys.firstName);
  const lastName = getValue(row, columnKeys.lastName);
  const genderValue = getValue(row, columnKeys.gender);
  const dateOfBirthRaw = getRawValue(row, columnKeys.dateOfBirth);
  const nationalityRaw = getValue(row, columnKeys.nationality).toUpperCase();

  if (!NAME_REGEX.test(firstName)) {
    issues.push('First name');
  }

  if (!NAME_REGEX.test(lastName)) {
    issues.push('Last name');
  }

  const normalizedGender = genderValue
    ? VALID_GENDERS.find((g) => g.toLowerCase() === genderValue.toLowerCase())
    : null;
  if (!normalizedGender) {
    issues.push('Gender');
  }

  const parsedDate = parseDate(dateOfBirthRaw);
  if (!parsedDate || parsedDate > new Date()) {
    issues.push('Date of birth');
  }

  const nationality = nationalityRaw || '';
  if (!NATIONALITY_REGEX.test(nationality)) {
    issues.push('Nationality');
  }

  if (issues.length) {
    return { errors: [`Row ${rowNumber} Invalid ${issues.join(', ')}`] };
  }

  const pad = (n) => String(n).padStart(2, '0');
  const formattedDob = `${parsedDate.getFullYear()}-${pad(parsedDate.getMonth() + 1)}-${pad(parsedDate.getDate())}`;

  return {
    passenger: {
      first_name: firstName,
      last_name: lastName,
      gender: normalizedGender,
      date_of_birth: formattedDob,
      nationality
    },
    errors: []
  };
};

router.post('/upload', (req, res, next) => {
  upload.single('file')(req, res, (err) => {
    if (err) {
      if (err instanceof multer.MulterError) {
        if (err.code === 'LIMIT_FILE_SIZE') {
          return res.status(400).json({ error: 'File size must be less than 1 MB' });
        }
        return res.status(400).json({ error: err.message });
      }
      return res.status(400).json({ error: err.message });
    }
    next();
  });
}, async (req, res) => {
  const flightNumber = (req.body?.flightNumber || '').trim().toUpperCase();

  if (!flightNumber) {
    if (req.file && fs.existsSync(req.file.path)) {
      fs.unlinkSync(req.file.path);
    }
    return res.status(400).json({ error: 'Flight number is required' });
  }

  if (!FLIGHT_REGEX.test(flightNumber)) {
    if (req.file && fs.existsSync(req.file.path)) {
      fs.unlinkSync(req.file.path);
    }
    return res.status(400).json({ error: 'Invalid flight number format' });
  }

  if (!req.file) {
    return res.status(400).json({ error: 'No file uploaded' });
  }

  try {

    const workbook = xlsx.readFile(req.file.path);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const data = xlsx.utils.sheet_to_json(worksheet);

    if (data.length === 0) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({ error: 'Excel file is empty' });
    }

    const passengers = [];
    const validationErrors = [];

    data.forEach((row, index) => {
      const { passenger, errors } = validateRow(row, index);
      if (errors.length) {
        validationErrors.push(...errors);
        return;
      }
      passengers.push({
        ...passenger,
        flight_number: flightNumber
      });
    });

    if (validationErrors.length) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({
        error: validationErrors.join('\n'),
        errors: validationErrors
      });
    }

    const result = addPassengers(passengers, req.file.originalname, req.file.path);

    res.json({
      message: 'File uploaded and data imported successfully',
      recordsAdded: result.added.length,
      totalRecords: result.total,
      filename: req.file.originalname
    });
  } catch (error) {
    if (req.file && fs.existsSync(req.file.path)) {
      fs.unlinkSync(req.file.path);
    }
    console.error('Error processing file:', error);
    res.status(500).json({ error: 'Error processing file: ' + error.message });
  }
});

router.get('/', (req, res) => {
  try {
    const filename = req.query.file; 
    const passengers = getAllPassengers(filename);
    
    res.json({
      success: true,
      data: passengers,
      count: passengers.length,
      filename: filename || null
    });
  } catch (error) {
    console.error('Error fetching passengers:', error);
    res.status(500).json({ error: 'Error fetching passengers: ' + error.message });
  }
});

router.get('/:id', (req, res) => {
  try {
    const { id } = req.params;
    const passenger = getPassengerById(id);

    if (!passenger) {
      return res.status(404).json({ error: 'Passenger not found' });
    }

    res.json({
      success: true,
      data: passenger
    });
  } catch (error) {
    console.error('Error fetching passenger:', error);
    res.status(500).json({ error: 'Error fetching passenger: ' + error.message });
  }
});

router.put('/:id', (req, res) => {
  try {
    const { id } = req.params;
    const { first_name, last_name, gender, date_of_birth, nationality } = req.body;

    const errors = [];

    const trimmedFirst = String(first_name || '').trim();
    const trimmedLast = String(last_name || '').trim();
    const trimmedGender = String(gender || '').trim();
    const trimmedDob = String(date_of_birth || '').trim();
    const trimmedNationality = String(nationality || '').trim();

    if (!trimmedFirst || !trimmedLast || !trimmedGender || !trimmedDob || !trimmedNationality) {
      errors.push('All fields are required');
    }

    if (trimmedFirst && !NAME_REGEX.test(trimmedFirst)) {
      errors.push('Invalid First name');
    }

    if (trimmedLast && !NAME_REGEX.test(trimmedLast)) {
      errors.push('Invalid Last name');
    }

    const normalizedGender = VALID_GENDERS.includes(trimmedGender)
      ? trimmedGender
      : null;
    if (!normalizedGender) {
      errors.push('Invalid Gender');
    }

    const parsed = parseDate(trimmedDob);
    if (!parsed || parsed > new Date()) {
      errors.push('Invalid Date of birth');
    }

    if (!NATIONALITY_REGEX.test(trimmedNationality)) {
      errors.push('Invalid Nationality');
    }

    if (errors.length) {
      return res.status(400).json({ error: errors.join('\n') });
    }

    const pad = (n) => String(n).padStart(2, '0');
    const isoDate = `${parsed.getFullYear()}-${pad(parsed.getMonth() + 1)}-${pad(parsed.getDate())}`;

    const updates = {
      first_name: trimmedFirst,
      last_name: trimmedLast,
      gender: normalizedGender,
      date_of_birth: isoDate,
      nationality: trimmedNationality.toUpperCase().substring(0, 3)
    };

    const updatedPassenger = updatePassenger(id, updates);

    if (!updatedPassenger) {
      return res.status(404).json({ error: 'Passenger not found' });
    }

    res.json({
      success: true,
      message: 'Passenger updated successfully',
      data: updatedPassenger
    });
  } catch (error) {
    console.error('Error updating passenger:', error);
    res.status(500).json({ error: 'Error updating passenger: ' + error.message });
  }
});

router.delete('/:id', (req, res) => {
  try {
    const { id } = req.params;
    const deleted = deletePassenger(id);

    if (!deleted) {
      return res.status(404).json({ error: 'Passenger not found' });
    }

    res.json({
      success: true,
      message: 'Passenger deleted successfully'
    });
  } catch (error) {
    console.error('Error deleting passenger:', error);
    res.status(500).json({ error: 'Error deleting passenger: ' + error.message });
  }
});

router.get('/files/list', (req, res) => {
  try {
    ensureDirectories();
    const data = readPassengers();
    const files = fs.readdirSync(UPLOADS_DIR);
    
    const filesMetadata = data.metadata.files || {};
    
    const fileList = files
      .filter(file => {
        const ext = path.extname(file).toLowerCase();
        return ext === '.xlsx';
      })
      .map(file => {
        const filePath = path.join(UPLOADS_DIR, file);
        const stats = fs.statSync(filePath);
        
        const fileBaseName = path.parse(file).name;
        const parts = fileBaseName.split('_');
        let originalName = file;
        
        if (parts.length > 1) {
          const lastPart = parts[parts.length - 1];
          if (/^\d+$/.test(lastPart)) {
            originalName = parts.slice(0, -1).join('_') + path.extname(file);
          }
        }
        

        for (const [key, value] of Object.entries(filesMetadata)) {
          if (file.includes(key.split('.')[0])) {
            originalName = key;
            break;
          }
        }
        
        return {
          filename: file, 
          originalname: originalName,
          size: stats.size,
          uploadedAt: stats.birthtime.toISOString(),
          modifiedAt: stats.mtime.toISOString()
        };
      })
      .sort((a, b) => new Date(b.uploadedAt) - new Date(a.uploadedAt)); 

    res.json({
      success: true,
      data: fileList,
      count: fileList.length
    });
  } catch (error) {
    console.error('Error fetching file list:', error);
    res.status(500).json({ error: 'Error fetching file list: ' + error.message });
  }
});

router.delete('/files/:filename', (req, res) => {
  try {
    const rawFilename = req.params.filename;
    if (!rawFilename) {
      return res.status(400).json({ error: 'Filename is required' });
    }

    const filename = decodeURIComponent(rawFilename);
    const result = deleteFileRecord(filename);

    if (!result) {
      return res.status(404).json({ error: 'File not found' });
    }

    res.json({
      success: true,
      message: 'File deleted successfully',
      removedRecords: result.removedRecords,
      fileDeleted: result.fileDeleted
    });
  } catch (error) {
    console.error('Error deleting file:', error);
    res.status(500).json({ error: 'Error deleting file: ' + error.message });
  }
});

router.get('/files/download', (req, res) => {
  try {
    const filename = req.query.file;
    if (!filename) {
      return res.status(400).json({ error: 'Filename is required' });
    }

    ensureDirectories();
    const files = fs.readdirSync(UPLOADS_DIR);
    
    const baseFilename = filename.split('.')[0];
    const excelFile = files.find(file => {
      const ext = path.extname(file).toLowerCase();
      const fileBaseName = path.parse(file).name;
      return (ext === '.xlsx') && 
             (fileBaseName.includes(baseFilename) || fileBaseName.startsWith(baseFilename));
    });

    if (!excelFile) {
      return res.status(404).json({ error: 'File not found' });
    }

    const filePath = path.join(UPLOADS_DIR, excelFile);
    
    if (!fs.existsSync(filePath)) {
      return res.status(404).json({ error: 'File not found' });
    }

    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    
    res.sendFile(path.resolve(filePath));
  } catch (error) {
    console.error('Error downloading file:', error);
    res.status(500).json({ error: 'Error downloading file: ' + error.message });
  }
});

module.exports = router;
