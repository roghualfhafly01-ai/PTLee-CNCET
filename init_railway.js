const mysql = require('mysql2/promise');
require('dotenv').config({ path: '../backend/.env' });

async function initialize() {
    console.log('--- Initializing Railway Database ---');
    console.log(`Host: ${process.env.DB_HOST}`);
    console.log(`Port: ${process.env.DB_PORT}`);
    
    const connection = await mysql.createConnection({
        host: process.env.DB_HOST,
        port: process.env.DB_PORT,
        user: process.env.DB_USER,
        password: process.env.DB_PASS,
        database: process.env.DB_NAME
    });

    try {
        const createTableQuery = `
            CREATE TABLE IF NOT EXISTS library_users (
                id INT AUTO_INCREMENT PRIMARY KEY,
                category VARCHAR(50) NOT NULL,
                name VARCHAR(100) NOT NULL,
                register_number VARCHAR(50) NOT NULL,
                department VARCHAR(100) NOT NULL,
                year VARCHAR(20) NOT NULL,
                phone_number VARCHAR(20) NOT NULL,
                library_card_id VARCHAR(50) NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        `;
        
        await connection.query(createTableQuery);
        console.log('✅ Success: "library_users" table created/verified on Railway.');
    } catch (err) {
        console.error('❌ Error initializing database:', err.message);
    } finally {
        await connection.end();
        console.log('--- Done ---');
    }
}

initialize();
