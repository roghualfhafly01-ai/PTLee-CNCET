const path = require('path');
require('dotenv').config({ path: path.join(__dirname, '.env') });
const express = require('express');
const mysql = require('mysql2');
const cors = require('cors');
const nodemailer = require('nodemailer');
const XLSX = require('xlsx');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 5000;

app.use(cors());

app.use(express.json());
app.use(express.static(path.join(__dirname, '..', 'frontend')));

// ─── DB Config (supports Ngrok TCP port via DB_PORT) ─────────────────────────
const dbConfig = {
    host: process.env.DB_HOST || 'localhost',
    port: parseInt(process.env.DB_PORT || '3306', 10),
    user: process.env.DB_USER || 'root',
    password: process.env.DB_PASS || '',
    database: process.env.DB_NAME || 'registration'
};

let pool;
let promisePool;
const accessionWorkbookPath = resolveAccessionWorkbookPath();
let accessionCache = {
    mtimeMs: 0,
    records: []
};

async function startServer() {
    try {
        console.log('--- Database Setup Start ---');
        console.log(`Connecting to MySQL at ${dbConfig.host}:${dbConfig.port} as ${dbConfig.user}...`);

        // 1. Database Connection & Setup
        console.log(`Connecting to database: ${dbConfig.database} at ${dbConfig.host}...`);

        const connectionParams = {
            host: dbConfig.host,
            port: dbConfig.port,
            user: dbConfig.user,
            password: dbConfig.password,
            database: dbConfig.database,
            ssl: { rejectUnauthorized: false }
        };

        // Try to create the database (might fail on some cloud hosts)
        try {
            const initConnection = mysql.createConnection({
                host: dbConfig.host,
                port: dbConfig.port,
                user: dbConfig.user,
                password: dbConfig.password,
                ssl: { rejectUnauthorized: false }
            });
            await initConnection.promise().query(`CREATE DATABASE IF NOT EXISTS \`${dbConfig.database}\``);
            console.log(`✅ Database "${dbConfig.database}" checked/created.`);
            await initConnection.promise().end();
        } catch (dbCreateErr) {
            console.warn('⚠️ Could not run CREATE DATABASE (normal for shared cloud DBs):', dbCreateErr.message);
        }

        // 2. Setup Connection Pool
        pool = mysql.createPool({
            ...connectionParams,
            waitForConnections: true,
            connectionLimit: 10,
            queueLimit: 0
        });
        promisePool = pool.promise();

        // Test the connection
        await promisePool.query('SELECT 1');
        console.log('✅ Database connection established.');

        // 3. Setup Table
        const createTableQuery = `
            CREATE TABLE IF NOT EXISTS library_users (
                id INT AUTO_INCREMENT PRIMARY KEY,
                category VARCHAR(50) NOT NULL,
                name VARCHAR(100) NOT NULL,
                register_number VARCHAR(50) NOT NULL,
                department VARCHAR(100) NOT NULL,
                year VARCHAR(20) NOT NULL,
                phone_number VARCHAR(20) NOT NULL,
                email VARCHAR(100) NOT NULL,
                password VARCHAR(100) NOT NULL,
                library_card_id VARCHAR(50) NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE KEY uq_library_users_register_number (register_number),
                UNIQUE KEY uq_library_users_email (email),
                UNIQUE KEY uq_library_users_library_card_id (library_card_id)
            )
        `;
        await promisePool.query(createTableQuery);
        console.log('✅ Table "library_users" is ready.');
        console.log('--- Database Setup Successful ---\n');

        // 4. Start listening
        app.listen(PORT, () => {
            console.log(`🚀 Server is running on port: ${PORT}`);
            console.log(`Press Ctrl+C to stop`);
        });

    } catch (err) {
        console.error('\n❌ CRITICAL ERROR DURING STARTUP:');
        console.error('--------------------------------');
        console.error('Error Code:', err.code);
        console.error('Message:', err.message);
        console.error('--------------------------------');

        if (err.code === 'ER_ACCESS_DENIED_ERROR') {
            console.error('FIX: Your MySQL password/user in .env is WRONG.');
        } else if (err.code === 'ECONNREFUSED') {
            console.error('FIX: MySQL is NOT RUNNING. Please start MySQL Service.');
        } else if (err.code === 'ER_BAD_DB_ERROR') {
            console.error('FIX: Database name is invalid.');
        }

        console.log('\nStarting server in "Limited Mode" (API will not work, but site will load).');
        app.listen(PORT, () => {
            console.log(`⚠️  Server running in LIMITED MODE on port: ${PORT}`);
        });
    }
}

// ─── Utility Functions ────────────────────────────────────────────────────────
function formatName(value) {
    if (!value) return "";
    let name = value.toUpperCase().replace(/\./g, ' ');
    let parts = name.split(/\s+/).filter(p => p.length > 0);
    let initials = [];
    let mainNames = [];
    parts.forEach(p => {
        if (p.length === 1) initials.push(p);
        else mainNames.push(p);
    });
    return [...mainNames, ...initials].join(' ');
}

function generateLibCardId(category, department, registerNumber) {
    const last4 = registerNumber.slice(-4);
    if (category === 'Student') return `${department}${last4}`;
    if (category === 'Staff') return `STAFF${last4}`;
    if (category === 'Librarian') return `LIBRARIAN${last4}`;
    return "";
}

function generatePassword(category, name, registerNumber) {
    const formattedName = formatName(name);
    const last4 = registerNumber.slice(-4);
    return `${formattedName}@${last4}`;
}

function normalizeAccessionNumber(value) {
    return String(value || '').trim().replace(/\s+/g, '').toUpperCase();
}

function resolveAccessionWorkbookPath() {
    const candidatePaths = [
        path.join(__dirname, 'accession reg..xlsx'),
        path.join(__dirname, '..', 'accession reg..xlsx'),
        path.join(__dirname, '..', '..', 'accession reg..xlsx'),
        path.join(process.cwd(), 'accession reg..xlsx'),
        path.join(process.cwd(), '..', 'accession reg..xlsx')
    ];

    const matchedPath = candidatePaths.find((candidatePath) => fs.existsSync(candidatePath));
    if (matchedPath) {
        return matchedPath;
    }

    return candidatePaths[0];
}

function loadAccessionRecords() {
    const workbookStats = fs.statSync(accessionWorkbookPath);

    if (accessionCache.mtimeMs === workbookStats.mtimeMs && accessionCache.records.length > 0) {
        return accessionCache.records;
    }

    const workbook = XLSX.readFile(accessionWorkbookPath);
    const firstSheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[firstSheetName];
    const matrixRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const headerRowIndex = matrixRows.findIndex((row) =>
        Array.isArray(row) && row.some((cell) => String(cell || '').trim() === 'Acc.No')
    );

    if (headerRowIndex === -1) {
        throw new Error('Acc.No header not found in accession register');
    }

    const headers = matrixRows[headerRowIndex].map((cell) => String(cell || '').trim());
    const rows = matrixRows
        .slice(headerRowIndex + 1)
        .filter((row) => Array.isArray(row) && row.some((cell) => String(cell || '').trim() !== ''))
        .map((row) => {
            const normalizedRow = {};
            headers.forEach((header, index) => {
                normalizedRow[header] = row[index] ?? '';
            });
            return normalizedRow;
        });

    accessionCache = {
        mtimeMs: workbookStats.mtimeMs,
        records: rows
            .filter((row) => row['Acc.No'])
            .map((row) => ({
                accNo: String(row['Acc.No']).trim(),
                normalizedAccNo: normalizeAccessionNumber(row['Acc.No']),
                title: String(row['Title'] || '').trim(),
                author: String(row['Author'] || '').trim(),
                publisher: String(row['Publishers'] || '').trim(),
                yearOfPublication: String(row['Year of Publication'] || '').trim(),
                edition: String(row['Edition'] || '').trim(),
                isbn: String(row['ISBN'] || '').trim(),
                vendors: String(row['Vendors'] || '').trim(),
                pages: String(row['Pages'] || '').trim(),
                price: String(row['Price'] || '').trim(),
                bookRackNo: String(row['Book Rock No'] || '').trim(),
                department: String(row['Department'] || '').trim(),
                remarks: String(row['Remarks'] || '').trim()
            }))
    };

    return accessionCache.records;
}

// ─── Email Configuration ──────────────────────────────────────────────────────
const transporter = nodemailer.createTransport({
    service: 'gmail',
    auth: {
        user: process.env.EMAIL_USER,
        pass: process.env.EMAIL_PASS
    }
});

async function sendWelcomeEmail(toEmail, details) {
    const mailOptions = {
        from: `PTLee CNCET Library <${process.env.EMAIL_USER}>`,
        to: toEmail,
        subject: 'Your Library Registration Details',
        html: `
            <div style="font-family: Arial, sans-serif; padding: 20px; color: #333;">
                <h2 style="color: #2e67d2;">Welcome to PTLee CNCET Library</h2>
                <p>Hello <b>${details.name}</b>,</p>
                <p>Your registration is successful. Please find your login details below:</p>
                <div style="background: #f4f4f4; padding: 15px; border-radius: 8px;">
                    <p><b>Library Card ID:</b> ${details.libraryCardId}</p>
                    <p><b>Password:</b> ${details.password}</p>
                </div>
                <p>You can use these credentials to log in to our library system.</p>
                <br>
                <p>Best Regards,<br>Library Administration</p>
            </div>
        `
    };
    return transporter.sendMail(mailOptions);
}

// ─── API Routes ───────────────────────────────────────────────────────────────
app.get('/api/health', (req, res) => {
    res.json({
        status: 'ok',
        database: promisePool ? 'connected' : 'disconnected',
        timestamp: new Date().toISOString()
    });
});

app.post('/api/register', async (req, res) => {
    if (!promisePool) {
        return res.status(503).json({
            success: false,
            message: 'Database not initialized. Please check server console for errors.'
        });
    }

    try {
        const { category, name, registerNumber, department, year, phoneNumber, emailPrefix } = req.body;

        if (!category || !name || !registerNumber || !department || !year || !phoneNumber || !emailPrefix) {
            return res.status(400).json({ success: false, message: 'All fields are required' });
        }

        const fullEmail = `${emailPrefix}@ptleecncet.com`;

        // 1. Check for existing users
        const [existingUsers] = await promisePool.query(
            'SELECT * FROM library_users WHERE register_number = ? OR email = ?',
            [registerNumber, fullEmail]
        );

        if (existingUsers.length > 0) {
            return res.status(400).json({
                success: false,
                message: 'Already registered! This Register Number or Email is taken.'
            });
        }

        // 2. Generate Credentials
        const libraryCardId = generateLibCardId(category, department, registerNumber);
        const password = generatePassword(category, name, registerNumber);

        // 3. Save to Database FIRST (Fast)
        const insertQuery = `
            INSERT INTO library_users (category, name, register_number, department, year, phone_number, email, password, library_card_id)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        `;

        await promisePool.query(insertQuery, [category, name, registerNumber, department, year, phoneNumber, fullEmail, password, libraryCardId]);
        console.log('✅ User saved to database.');

        // 4. Send Email in Background (Non-blocking)
        sendWelcomeEmail(fullEmail, { name, libraryCardId, password })
            .then(() => console.log('✅ Email sent successfully in background.'))
            .catch(emailErr => console.error('❌ Background Email failed:', emailErr));

        res.status(201).json({ 
            success: true, 
            message: 'Your Library Card ID and Password is received successfully', 
            data: { name, department } 
        });

    } catch (error) {
        console.error('Registration error:', error);
        res.status(500).json({
            success: false,
            message: `Server Error: ${error.message}`
        });
    }
});

app.post('/api/login', async (req, res) => {
    if (!promisePool) {
        return res.status(503).json({
            success: false,
            message: 'Database not initialized. Please check server console for errors.'
        });
    }

    try {
        const { library_card_id, password } = req.body;

        if (!library_card_id || !password) {
            return res.status(400).json({
                success: false,
                message: 'Library Card ID and Password are required'
            });
        }

        const tableName = await resolveLoginTableName();
        const [cardMatches] = await promisePool.query(
            `SELECT * FROM \`${tableName}\` WHERE library_card_id = ?`,
            [library_card_id]
        );
        const [passwordMatches] = await promisePool.query(
            `SELECT * FROM \`${tableName}\` WHERE password = ?`,
            [password]
        );

        if (cardMatches.length === 0 && passwordMatches.length === 0) {
            return res.status(404).json({
                success: false,
                messages: ['Email ID not found', 'You should register first']
            });
        }

        const [matchedUsers] = await promisePool.query(
            `SELECT * FROM \`${tableName}\` WHERE library_card_id = ? AND password = ?`,
            [library_card_id, password]
        );

        if (matchedUsers.length === 0) {
            return res.status(401).json({
                success: false,
                messages: ['Invalid Library Card ID and Password', 'Please enter valid credentials']
            });
        }

        const user = matchedUsers[0];
        return res.json({
            success: true,
            message: 'Login successful',
            data: {
                id: user.id,
                name: user.name,
                category: user.category,
                department: user.department,
                register_number: user.register_number,
                email: user.email,
                phone_number: user.phone_number,
                library_card_id: user.library_card_id
            }
        });
    } catch (error) {
        console.error('Login error:', error);
        res.status(500).json({
            success: false,
            message: `Server Error: ${error.message}`
        });
    }
});

app.get('/api/profile/:libraryCardId', async (req, res) => {
    if (!promisePool) {
        return res.status(503).json({
            success: false,
            message: 'Database not initialized. Please check server console for errors.'
        });
    }

    try {
        const { libraryCardId } = req.params;
        const tableName = await resolveLoginTableName();
        const [users] = await promisePool.query(
            `SELECT id, name, category, department, register_number, email, phone_number, library_card_id
             FROM \`${tableName}\`
             WHERE library_card_id = ?
             LIMIT 1`,
            [libraryCardId]
        );

        if (users.length === 0) {
            return res.status(404).json({
                success: false,
                message: 'Profile not found'
            });
        }

        return res.json({
            success: true,
            data: users[0]
        });
    } catch (error) {
        console.error('Profile fetch error:', error);
        res.status(500).json({
            success: false,
            message: `Server Error: ${error.message}`
        });
    }
});

app.get('/api/book-details/:accessionNo', async (req, res) => {
    try {
        const requestedAccessionNo = normalizeAccessionNumber(req.params.accessionNo);

        if (!requestedAccessionNo) {
            return res.status(400).json({
                success: false,
                message: 'Book ID is required'
            });
        }

        const accessionRecords = loadAccessionRecords();
        const matchedBook = accessionRecords.find(
            (record) => record.normalizedAccNo === requestedAccessionNo
        );

        if (!matchedBook) {
            return res.status(404).json({
                success: false,
                message: 'Book ID not found in accession register'
            });
        }

        return res.json({
            success: true,
            data: matchedBook
        });
    } catch (error) {
        console.error('Book details fetch error:', error);
        res.status(500).json({
            success: false,
            message: `Server Error: ${error.message}`
        });
    }
});

async function resolveLoginTableName() {
    const candidateTables = ['library_user', 'library_users'];

    for (const tableName of candidateTables) {
        const [rows] = await promisePool.query(
            `SELECT TABLE_NAME
             FROM information_schema.tables
             WHERE table_schema = ? AND table_name = ?
             LIMIT 1`,
            [dbConfig.database, tableName]
        );

        if (rows.length > 0) {
            return tableName;
        }
    }

    return 'library_users';
}

// ─── Serve Frontend (catch-all) ───────────────────────────────────────────────
app.get('*', (req, res) => {
    res.sendFile(path.join(__dirname, '..', 'frontend', 'index.html'));
});

startServer();
