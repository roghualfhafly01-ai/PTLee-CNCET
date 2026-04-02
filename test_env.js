console.log('Testing Node.js execution...');
const path = require('path');
const dotenv = require('dotenv');
const envPath = path.join(__dirname, '.env');
console.log('Env Path:', envPath);
dotenv.config({ path: envPath });
console.log('PORT from .env:', process.env.PORT);
console.log('Finished testing.');
