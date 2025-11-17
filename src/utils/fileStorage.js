const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

const DATA_DIR = path.join(__dirname, '../../data');
const PASSENGERS_JSON = path.join(DATA_DIR, 'passengers.json');
const UPLOADS_DIR = path.join(__dirname, '../../uploads');

function ensureDirectories() {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  if (!fs.existsSync(UPLOADS_DIR)) {
    fs.mkdirSync(UPLOADS_DIR, { recursive: true });
  }
}

function initPassengersFile() {
  ensureDirectories();
  if (!fs.existsSync(PASSENGERS_JSON)) {
    const initialData = {
      metadata: {
        lastUpdated: new Date().toISOString(),
        version: 1
      },
      passengers: []
    };
    fs.writeFileSync(PASSENGERS_JSON, JSON.stringify(initialData, null, 2));
  }
}

function readPassengers() {
  initPassengersFile();
  try {
    const data = fs.readFileSync(PASSENGERS_JSON, 'utf8');
    return JSON.parse(data);
  } catch (error) {
    console.error('Error reading passengers.json:', error);
    return { metadata: { lastUpdated: new Date().toISOString(), version: 1 }, passengers: [] };
  }
}

function writePassengers(data) {
  ensureDirectories();
  try {
    data.metadata.lastUpdated = new Date().toISOString();
    fs.writeFileSync(PASSENGERS_JSON, JSON.stringify(data, null, 2));
    return true;
  } catch (error) {
    console.error('Error writing passengers.json:', error);
    throw error;
  }
}

function getAllPassengers(filename = null) {
  const data = readPassengers();
  if (filename) {
    return data.passengers.filter(p => p.source_file === filename);
  }
  return data.passengers;
}

function getPassengerById(id) {
  const passengers = getAllPassengers();
  return passengers.find(p => p.id === parseInt(id));
}

function passengerExists(passengers, newPassenger) {
  return passengers.some(p => 
    p.first_name.toLowerCase() === newPassenger.first_name.toLowerCase() &&
    p.last_name.toLowerCase() === newPassenger.last_name.toLowerCase() &&
    p.date_of_birth === newPassenger.date_of_birth
  );
}

function addPassengers(newPassengers, filename, filePath) {
  const data = readPassengers();
  const maxId = data.passengers.length > 0 
    ? Math.max(...data.passengers.map(p => p.id)) 
    : 0;
  
  let nextId = maxId + 1;
  
  data.passengers = data.passengers.filter(p => p.source_file !== filename);
  
  const passengersWithIds = newPassengers.map((passenger, index) => ({
    id: nextId++,
    ...passenger,
    source_file: filename,
    created_at: new Date().toISOString(),
    updated_at: new Date().toISOString()
  }));

  data.passengers.push(...passengersWithIds);

  if (!data.metadata.files) {
    data.metadata.files = {};
  }
  data.metadata.files[filename] = {
    uploadedAt: new Date().toISOString(),
    recordsCount: passengersWithIds.length,
    filePath: filePath
  };
  data.metadata.lastUploadedFile = filename;
  data.metadata.lastUploadedAt = new Date().toISOString();
  data.metadata.totalRecords = data.passengers.length;

  writePassengers(data);
  
  return {
    added: passengersWithIds,
    total: passengersWithIds.length
  };
}

function updatePassenger(id, updates) {
  const data = readPassengers();
  const index = data.passengers.findIndex(p => p.id === parseInt(id));
  
  if (index === -1) {
    return null;
  }

  const passenger = data.passengers[index];
  const sourceFile = passenger.source_file;

  data.passengers[index] = {
    ...passenger,
    ...updates,
    updated_at: new Date().toISOString()
  };

  writePassengers(data);
  
  if (sourceFile) {
    updateExcelFile(sourceFile);
  }
  
  return data.passengers[index];
}

function deletePassenger(id) {
  const data = readPassengers();
  const index = data.passengers.findIndex(p => p.id === parseInt(id));
  
  if (index === -1) {
    return false;
  }

  const passenger = data.passengers[index];
  const sourceFile = passenger.source_file;

  data.passengers.splice(index, 1);
  writePassengers(data);

  if (sourceFile) {
    updateExcelFile(sourceFile);
  }
  
  return true;
}

function deleteFileRecord(filename) {
  if (!filename) return null;

  const data = readPassengers();
  const removedRecords = data.passengers.filter(p => p.source_file === filename).length;
  data.passengers = data.passengers.filter(p => p.source_file !== filename);

  if (data.metadata.files && data.metadata.files[filename]) {
    delete data.metadata.files[filename];
  }
  data.metadata.totalRecords = data.passengers.length;

  writePassengers(data);

  const filePath = path.join(UPLOADS_DIR, filename);
  let fileDeleted = false;
  if (fs.existsSync(filePath)) {
    fs.unlinkSync(filePath);
    fileDeleted = true;
  }

  if (!removedRecords && !fileDeleted) {
    return null;
  }

  return {
    removedRecords,
    fileDeleted
  };
}

function getMetadata() {
  const data = readPassengers();
  return data.metadata;
}

function updateExcelFile(filename) {
  try {
    const data = readPassengers();
    
    const filePassengers = data.passengers.filter(p => p.source_file === filename);
    
    if (filePassengers.length === 0) {
      console.log(`No passengers found for file: ${filename}`);
      return;
    }
    const files = fs.readdirSync(UPLOADS_DIR);
    const baseFilename = filename.split('.')[0];
    
    const excelFile = files.find(file => {
      const ext = path.extname(file).toLowerCase();
      const fileBaseName = path.parse(file).name;
      return (ext === '.xlsx' || ext === '.xls') && 
             (fileBaseName.includes(baseFilename) || fileBaseName.startsWith(baseFilename));
    });

    if (!excelFile) {
      console.log(`Excel file not found for: ${filename}`);
      return;
    }

    const filePath = path.join(UPLOADS_DIR, excelFile);

    const excelData = filePassengers.map(p => {
      return {
        'First name': String(p.first_name || '').trim(),
        'Last name': String(p.last_name || '').trim(),
        'Gender': String(p.gender || 'Unknown').trim(),
        'Date of birth': p.date_of_birth ? formatDateForExcel(p.date_of_birth) : '',
        'Nationality': String(p.nationality || '').trim().toUpperCase().substring(0, 3)
      };
    });

    const wb = xlsx.utils.book_new();
    const ws = xlsx.utils.json_to_sheet(excelData);
    
    const colWidths = [
      { wch: 15 }, 
      { wch: 15 }, 
      { wch: 10 }, 
      { wch: 15 },
      { wch: 12 }  
    ];
    ws['!cols'] = colWidths;

    xlsx.utils.book_append_sheet(wb, ws, 'Passengers');
    
    xlsx.writeFile(wb, filePath);
    
    console.log(`Excel file updated: ${excelFile} with ${filePassengers.length} records`);
  } catch (error) {
    console.error('Error updating Excel file (will be ignored):', error);
  }
}

function createExcelFile(filename) {
  updateExcelFile(filename);
}

function formatDateForExcel(dateString) {
  if (!dateString) return '';
  const date = new Date(dateString);
  if (isNaN(date.getTime())) return dateString;
  
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();
  return `${day}-${month}-${year}`;
}

module.exports = {
  ensureDirectories,
  initPassengersFile,
  readPassengers,
  getAllPassengers,
  getPassengerById,
  addPassengers,
  updatePassenger,
  deletePassenger,
  deleteFileRecord,
  getMetadata,
  updateExcelFile,
  createExcelFile,
  UPLOADS_DIR,
  DATA_DIR
};

