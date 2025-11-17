const express = require('express');
const dotenv = require('dotenv');
const passengersRoutes = require('./routes/passengers');
const { ensureDirectories } = require('./utils/fileStorage');

dotenv.config();

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(express.urlencoded({ extended: true }));

app.use((req, res, next) => {
  res.header('Access-Control-Allow-Origin', '*');
  res.header('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS');
  res.header('Access-Control-Allow-Headers', 'Origin, X-Requested-With, Content-Type, Accept');
  if (req.method === 'OPTIONS') {
    return res.sendStatus(200);
  }
  next();
});

app.get('/', (req, res) => {
  res.json({ message: 'Welcome to Benk-End-Coding-Test-SIT API' });
});

app.use('/api/passengers', passengersRoutes);

app.listen(PORT, () => {
  console.log(`Server is running on http://localhost:${PORT}`);
  console.log(`Environment: ${process.env.NODE_ENV || 'development'}`);
  
  ensureDirectories();
  console.log('File storage initialized');
});

module.exports = app;

