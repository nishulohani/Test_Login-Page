const express = require('express');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const xlsx = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;
const DB_FILE = path.join(__dirname, 'database.xlsx');

// Middleware
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

/**
 * Ensures the Excel database exists and contains initial columns and seed users.
 */
function initExcelDatabase() {
  if (!fs.existsSync(DB_FILE)) {
    console.log('Database Excel file not found. Creating a new one at:', DB_FILE);
    
    // Seed users
    const initialUsers = [
      {
        id: 'USR001',
        username: 'admin',
        email: 'admin@example.com',
        password: 'admin123',
        fullName: 'System Administrator',
        role: 'Administrator',
        createdAt: new Date().toISOString()
      },
      {
        id: 'USR002',
        username: 'demo',
        email: 'demo@example.com',
        password: 'demo123',
        fullName: 'Demo User',
        role: 'User',
        createdAt: new Date().toISOString()
      }
    ];

    // Convert JSON to Excel worksheet
    const worksheet = xlsx.utils.json_to_sheet(initialUsers);
    
    // Create new workbook and append sheet
    const workbook = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(workbook, worksheet, 'Users');
    
    // Write workbook to file
    xlsx.writeFile(workbook, DB_FILE);
    console.log('Excel database initialized successfully with seed users.');
  } else {
    console.log('Using existing Excel database at:', DB_FILE);
  }
}

/**
 * Reads users from the Excel sheet and returns them as a JSON array.
 */
function readUsersFromExcel() {
  try {
    const workbook = xlsx.readFile(DB_FILE);
    const sheetName = workbook.SheetNames[0]; // Get the first sheet ("Users")
    const worksheet = workbook.Sheets[sheetName];
    // Convert worksheet rows to array of JSON objects
    return xlsx.utils.sheet_to_json(worksheet);
  } catch (error) {
    console.error('Error reading Excel database:', error);
    return [];
  }
}

/**
 * Overwrites the Excel sheet with the updated array of user objects.
 * @param {Array} users 
 */
function writeUsersToExcel(users) {
  try {
    const worksheet = xlsx.utils.json_to_sheet(users);
    const workbook = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(workbook, worksheet, 'Users');
    xlsx.writeFile(workbook, DB_FILE);
    return true;
  } catch (error) {
    console.error('Error writing Excel database:', error);
    return false;
  }
}

// Initialize the database on startup
initExcelDatabase();

// --- API ENDPOINTS ---

/**
 * Login Endpoint
 */
app.post('/api/login', (req, res) => {
  const { username, password } = req.body;

  if (!username || !password) {
    return res.status(400).json({ success: false, message: 'Username/Email and Password are required.' });
  }

  const users = readUsersFromExcel();
  const searchKey = username.toLowerCase().trim();

  // Find user by username or email
  const user = users.find(u => 
    (u.username && u.username.toLowerCase() === searchKey) || 
    (u.email && u.email.toLowerCase() === searchKey)
  );

  if (!user) {
    return res.status(401).json({ success: false, message: 'Invalid credentials. User not found.' });
  }

  // Direct password comparison (for demonstration/educational purposes)
  // Converting to string in case password is read as a number from Excel
  if (String(user.password) !== String(password)) {
    return res.status(401).json({ success: false, message: 'Invalid credentials. Incorrect password.' });
  }

  // Create a copy of user info without the password for security
  const { password: _, ...safeUser } = user;
  
  res.json({
    success: true,
    message: 'Login successful.',
    user: safeUser
  });
});

/**
 * Registration Endpoint
 */
app.post('/api/register', (req, res) => {
  const { username, email, password, fullName } = req.body;

  if (!username || !email || !password || !fullName) {
    return res.status(400).json({ success: false, message: 'All fields are required.' });
  }

  const users = readUsersFromExcel();

  // Check if username already exists
  const usernameExists = users.some(u => u.username && u.username.toLowerCase() === username.toLowerCase().trim());
  if (usernameExists) {
    return res.status(400).json({ success: false, message: 'Username is already taken.' });
  }

  // Check if email already exists
  const emailExists = users.some(u => u.email && u.email.toLowerCase() === email.toLowerCase().trim());
  if (emailExists) {
    return res.status(400).json({ success: false, message: 'Email address is already registered.' });
  }

  // Generate ID (e.g. USR003)
  let nextIdNum = 1;
  if (users.length > 0) {
    const ids = users.map(u => {
      const match = String(u.id).match(/\d+/);
      return match ? parseInt(match[0], 10) : 0;
    });
    nextIdNum = Math.max(...ids) + 1;
  }
  const nextId = `USR${String(nextIdNum).padStart(3, '0')}`;

  const newUser = {
    id: nextId,
    username: username.trim(),
    email: email.toLowerCase().trim(),
    password: password, // Store in plain text for easy demo validation
    fullName: fullName.trim(),
    role: 'User',
    createdAt: new Date().toISOString()
  };

  users.push(newUser);
  const success = writeUsersToExcel(users);

  if (success) {
    // Return user details without password
    const { password: _, ...safeUser } = newUser;
    res.status(201).json({
      success: true,
      message: 'Account registered successfully.',
      user: safeUser
    });
  } else {
    res.status(500).json({ success: false, message: 'Failed to write record to Excel sheet.' });
  }
});

/**
 * Profile Update Endpoint
 */
app.post('/api/update-profile', (req, res) => {
  const { id, fullName, email, password } = req.body;

  if (!id || !fullName || !email) {
    return res.status(400).json({ success: false, message: 'ID, Full Name, and Email are required.' });
  }

  const users = readUsersFromExcel();
  const userIndex = users.findIndex(u => String(u.id) === String(id));

  if (userIndex === -1) {
    return res.status(404).json({ success: false, message: 'User not found.' });
  }

  // Validate email uniqueness (must not be taken by another user)
  const emailTaken = users.some((u, idx) => idx !== userIndex && u.email && u.email.toLowerCase() === email.toLowerCase().trim());
  if (emailTaken) {
    return res.status(400).json({ success: false, message: 'Email address is already in use by another user.' });
  }

  // Update properties
  users[userIndex].fullName = fullName.trim();
  users[userIndex].email = email.toLowerCase().trim();
  if (password && password.trim() !== '') {
    users[userIndex].password = password;
  }

  const success = writeUsersToExcel(users);

  if (success) {
    const { password: _, ...safeUser } = users[userIndex];
    res.json({
      success: true,
      message: 'Profile updated successfully inside Excel database.',
      user: safeUser
    });
  } else {
    res.status(500).json({ success: false, message: 'Failed to update Excel database.' });
  }
});

/**
 * Retrieve User List (for Admin view & database monitoring preview)
 */
app.get('/api/users', (req, res) => {
  const users = readUsersFromExcel();
  
  // Sanitize passwords (masking them for privacy in preview panel)
  const sanitizedUsers = users.map(user => {
    const { password, ...safeUser } = user;
    return {
      ...safeUser,
      passwordLength: password ? String(password).length : 0
    };
  });

  res.json({
    success: true,
    users: sanitizedUsers
  });
});

/**
 * Direct file download endpoint for the Excel spreadsheet
 */
app.get('/api/download-excel', (req, res) => {
  if (fs.existsSync(DB_FILE)) {
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=database.xlsx');
    const fileStream = fs.createReadStream(DB_FILE);
    fileStream.pipe(res);
  } else {
    res.status(404).json({ success: false, message: 'Excel database file not found yet.' });
  }
});

// Start Server
app.listen(PORT, () => {
  console.log(`====================================================`);
  console.log(`🚀 Excel Connection server running on port ${PORT}`);
  console.log(`🌐 Local Web Portal: http://localhost:${PORT}`);
  console.log(`====================================================`);
});
