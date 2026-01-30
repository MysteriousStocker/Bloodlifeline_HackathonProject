const dns = require('dns');
dns.setDefaultResultOrder('ipv4first'); 

const express = require('express');
const cors = require('cors');
const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');
// 1. Import the Google AI Library
const { GoogleGenerativeAI } = require("@google/generative-ai");

const app = express();
const PORT = 3000;

// --- CONFIGURATION ---
const API_KEY = "AIzaSyC0_aI4upZcIEh2UZIGql3KDBVtTAAWP7E"; 
const genAI = new GoogleGenerativeAI(API_KEY);
const model = genAI.getGenerativeModel({ model: "gemini-2.5-flash" });

app.use(cors());
app.use(express.json({ limit: '10mb' })); 
app.use(express.static('.')); 

// Database File Paths
const RESOURCES_DIR = path.join(__dirname, 'resources');
const INVENTORY_FILE = path.join(RESOURCES_DIR, 'Inventory_Details.xlsx');
const BLOOD_ORDERS_FILE = path.join(RESOURCES_DIR, 'Blood_order_Details.xlsx'); 
const DONOR_FILE = path.join(RESOURCES_DIR, 'Login_Details.xlsx');
const DRIVERS_FILE = path.join(RESOURCES_DIR, 'Driver_Info.xlsx'); 

if (!fs.existsSync(RESOURCES_DIR)) fs.mkdirSync(RESOURCES_DIR);

const typeMapping = {
    'a_plus': 'A+', 'a_minus': 'A-',
    'b_plus': 'B+', 'b_minus': 'B-',
    'o_plus': 'O+', 'o_minus': 'O-',
    'ab_plus': 'AB+', 'ab_minus': 'AB-'
};

// --- DATABASE INITIALIZATION ---
function initFiles() {
    if (!fs.existsSync(INVENTORY_FILE)) {
        const wb = XLSX.utils.book_new();
        const headers = [['Update Date', 'Hospital Name', 'Tech_Titans_Code', 'City', 'Locality', 'Contact', 'A+', 'A-', 'B+', 'B-', 'O+', 'O-', 'AB+', 'AB-']];
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(headers), 'Inventory');
        XLSX.writeFile(wb, INVENTORY_FILE);
    }
    if (!fs.existsSync(BLOOD_ORDERS_FILE)) {
        const wb = XLSX.utils.book_new();
        const headers = [['Request Date', 'Source Hospital', 'Source City', 'Source Locality', 'Source Contact', 'Blood Type', 'Units', 'Delivery Method', 'Requester Name', 'Requester Contact', 'Requester Hospital', 'Doctor Name', 'Address', 'Cause', 'Status', 'Driver Name', 'Driver Phone']];
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(headers), 'Requests');
        XLSX.writeFile(wb, BLOOD_ORDERS_FILE);
    }
    if (!fs.existsSync(DONOR_FILE)) {
        const wb = XLSX.utils.book_new();
        const headers = [['Date', 'First Name', 'Last Name', 'Phone', 'Email', 'Type', 'Blood Group', 'Organ Type', 'Address']];
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(headers), 'Donors');
        XLSX.writeFile(wb, DONOR_FILE);
    }
    if (!fs.existsSync(DRIVERS_FILE)) {
        const wb = XLSX.utils.book_new();
        const headers = [['Registration Date', 'First Name', 'Last Name', 'Phone', 'Age', 'License Number', 'Address']];
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(headers), 'Drivers');
        XLSX.writeFile(wb, DRIVERS_FILE);
    }
}
initFiles();
function getSystemContext() {
    let contextString = "Here is the current live database of the Blood Bank:\n\n";

    try {
        // 1. Read Inventory
        if (fs.existsSync(INVENTORY_FILE)) {
            const wb = XLSX.readFile(INVENTORY_FILE);
            const data = XLSX.utils.sheet_to_json(wb.Sheets['Inventory']);
            contextString += "--- CURRENT BLOOD INVENTORY ---\n";
            contextString += JSON.stringify(data, null, 2); 
            contextString += "\n\n";
        }

        // 2. Read Active Requests (Optional: Limit this if it gets too big)
        if (fs.existsSync(BLOOD_ORDERS_FILE)) {
            const wb = XLSX.readFile(BLOOD_ORDERS_FILE);
            const data = XLSX.utils.sheet_to_json(wb.Sheets['Requests']);
            contextString += "--- RECENT BLOOD REQUESTS ---\n";
            contextString += JSON.stringify(data, null, 2);
            contextString += "\n\n";
        }

        // NOTE: We usually avoid sending Donor PII (Personally Identifiable Information) 
        // to AI for privacy, but if you need it for the hackathon, you can add it here similarly.

    } catch (error) {
        console.error("Error reading context files:", error);
        return "Error loading database context.";
    }

    return contextString;
}
// --- API ROUTES ---

// 3. New Chat Route (Handles the AI Logic on the Server)
app.post('/api/chat', async (req, res) => {
    try {
        const userText = req.body.message;
// 1. Get the Fresh Data
        const dbContext = getSystemContext();

        // 2. Construct the Prompt with Data
        const prompt = `
        You are a smart and helpful assistant for a Blood Bank website.
        
        ${dbContext}
        
        INSTRUCTIONS:
        1. Answer the user's question based strictly on the database above.
        2. If the user asks for blood availability, check the 'Inventory' section.
        3. If the user asks about a request status, check the 'Requests' section.
        4. If the information is not in the database, simply say "I don't see that information in our current records."
        5. Keep answers short and professional.

        User Question: "${userText}"
        `;
        const result = await model.generateContent(prompt);
        const response = await result.response;
        const text = response.text();
        
        res.json({ success: true, reply: text });
    } catch (error) {
        console.error("AI Error:", error);
        res.status(500).json({ success: false, reply: "I am having trouble connecting right now. Please try again later." });
    }
});

app.post('/api/register', (req, res) => {
    try {
        const f = req.body;
        const workbook = XLSX.readFile(DONOR_FILE);
        const data = XLSX.utils.sheet_to_json(workbook.Sheets['Donors']);
        data.push({
            Date: new Date().toLocaleString(),
            'First Name': f.firstName, 'Last Name': f.lastName, 'Phone': f.phone,
            'Email': f.email, 'Type': f.donorType, 
            'Blood Group': f.donorType === 'blood' ? f.bloodGroup : '',
            'Organ Type': f.donorType === 'organ' ? f.organType : '',
            'Address': f.address
        });
        workbook.Sheets['Donors'] = XLSX.utils.json_to_sheet(data);
        XLSX.writeFile(workbook, DONOR_FILE);
        res.json({ success: true });
    } catch (e) { res.status(500).json({ success: false }); }
});

app.get('/api/inventory-list', (req, res) => {
    try {
        const workbook = XLSX.readFile(INVENTORY_FILE);
        res.json({ success: true, inventory: XLSX.utils.sheet_to_json(workbook.Sheets['Inventory']) });
    } catch (e) { res.json({ success: false, inventory: [] }); }
});

app.get('/api/donors', (req, res) => {
    try {
        const workbook = XLSX.readFile(DONOR_FILE);
        res.json({ success: true, donors: XLSX.utils.sheet_to_json(workbook.Sheets['Donors']) });
    } catch (e) { res.json({ success: false, donors: [] }); }
});

app.post('/api/inventory', (req, res) => {
    try {
        const f = req.body;
        const workbook = XLSX.readFile(INVENTORY_FILE);
        let data = XLSX.utils.sheet_to_json(workbook.Sheets['Inventory']);
        const inputCode = f.techTitansCode.trim();
        const inputName = f.hospitalName.trim();

        let existingHospital = data.find(h => h['Hospital Name']?.toString().toLowerCase() === inputName.toLowerCase());
        let codeTaken = data.find(h => h['Tech_Titans_Code']?.toString() === inputCode && h['Hospital Name']?.toString().toLowerCase() !== inputName.toLowerCase());

        if (codeTaken) return res.json({ success: false, message: "Code taken." });

        if (existingHospital && existingHospital['Tech_Titans_Code']?.toString() !== inputCode) {
            return res.json({ success: false, message: "Incorrect Access Code." });
        }

        const rowData = {
            'Update Date': new Date().toLocaleString(), 'Hospital Name': inputName, 'Tech_Titans_Code': inputCode,
            'City': f.city, 'Locality': f.locality || 'N/A', 'Contact': f.contactNumber,
            'A+': parseInt(f.inventory.a_plus) || 0, 'A-': parseInt(f.inventory.a_minus) || 0,
            'B+': parseInt(f.inventory.b_plus) || 0, 'B-': parseInt(f.inventory.b_minus) || 0,
            'O+': parseInt(f.inventory.o_plus) || 0, 'O-': parseInt(f.inventory.o_minus) || 0,
            'AB+': parseInt(f.inventory.ab_plus) || 0, 'AB-': parseInt(f.inventory.ab_minus) || 0
        };

        let index = data.findIndex(h => h['Hospital Name']?.toString().toLowerCase() === inputName.toLowerCase());
        if (index !== -1) data[index] = rowData; else data.push(rowData);
        workbook.Sheets['Inventory'] = XLSX.utils.json_to_sheet(data);
        XLSX.writeFile(workbook, INVENTORY_FILE);
        res.json({ success: true });
    } catch (e) { res.status(500).json({ success: false, message: "Server error" }); }
});

app.post('/api/unregister-hospital', (req, res) => {
    try {
        const { hospitalName, techTitansCode } = req.body;
        const workbook = XLSX.readFile(INVENTORY_FILE);
        let data = XLSX.utils.sheet_to_json(workbook.Sheets['Inventory']);
        let index = data.findIndex(h => h['Hospital Name']?.toString().toLowerCase() === hospitalName.toLowerCase() && h['Tech_Titans_Code']?.toString() === techTitansCode.toString());
        if (index !== -1) {
            data.splice(index, 1);
            workbook.Sheets['Inventory'] = XLSX.utils.json_to_sheet(data);
            XLSX.writeFile(workbook, INVENTORY_FILE);
            res.json({ success: true });
        } else res.json({ success: false, message: "Invalid credentials." });
    } catch (e) { res.status(500).json({ success: false }); }
});

app.post('/api/request-blood', (req, res) => {
    try {
        const f = req.body;
        const excelKey = typeMapping[f.bloodType];
        const invWorkbook = XLSX.readFile(INVENTORY_FILE);
        let invData = XLSX.utils.sheet_to_json(invWorkbook.Sheets['Inventory']);
        let hIdx = invData.findIndex(h => h['Hospital Name'] === f.sourceHospital);
        
        if (hIdx !== -1) {
            let stock = parseInt(invData[hIdx][excelKey]) || 0;
            if (stock >= f.units) {
                invData[hIdx][excelKey] = stock - f.units;
                invWorkbook.Sheets['Inventory'] = XLSX.utils.json_to_sheet(invData);
                XLSX.writeFile(invWorkbook, INVENTORY_FILE);
            } else return res.json({ success: false, message: "Stock shortage" });
        }

        const reqWorkbook = XLSX.readFile(BLOOD_ORDERS_FILE);
        const reqData = XLSX.utils.sheet_to_json(reqWorkbook.Sheets['Requests']);
        reqData.push({
            'Request Date': new Date().toLocaleString(), 'Source Hospital': f.sourceHospital, 'Source City': f.sourceCity, 'Source Locality': f.sourceLocality, 'Source Contact': f.sourceContact, 'Blood Type': excelKey, 'Units': f.units, 'Delivery Method': f.deliveryMethod, 'Requester Name': f.requesterName, 'Requester Contact': f.requesterContact, 'Requester Hospital': f.requesterHospital, 'Doctor Name': f.doctorName, 'Address': f.requesterAddress, 'Cause': f.cause, 'Status': 'Confirmed', 'Driver Name': 'N/A', 'Driver Phone': 'N/A'
        });
        reqWorkbook.Sheets['Requests'] = XLSX.utils.json_to_sheet(reqData);
        XLSX.writeFile(reqWorkbook, BLOOD_ORDERS_FILE);
        res.json({ success: true });
    } catch (e) { res.status(500).json({ success: false }); }
});

app.get('/api/blood-requests', (req, res) => {
    try {
        const workbook = XLSX.readFile(BLOOD_ORDERS_FILE);
        res.json({ success: true, requests: XLSX.utils.sheet_to_json(workbook.Sheets['Requests']) });
    } catch (e) { res.json({ success: false, requests: [] }); }
});

app.post('/api/complete-order', (req, res) => {
    try {
        const orderIndex = req.body.index;
        const workbook = XLSX.readFile(BLOOD_ORDERS_FILE);
        let data = XLSX.utils.sheet_to_json(workbook.Sheets['Requests']);
        if (orderIndex >= 0 && orderIndex < data.length) {
            data.splice(orderIndex, 1);
            workbook.Sheets['Requests'] = XLSX.utils.json_to_sheet(data);
            XLSX.writeFile(workbook, BLOOD_ORDERS_FILE);
            res.json({ success: true });
        } else res.json({ success: false });
    } catch (e) { res.status(500).json({ success: false }); }
});

app.post('/api/register-driver', (req, res) => {
    try {
        const f = req.body;
        const workbook = XLSX.readFile(DRIVERS_FILE);
        const data = XLSX.utils.sheet_to_json(workbook.Sheets['Drivers']);
        data.push({
            'Registration Date': new Date().toLocaleString(), 'First Name': f.firstName, 'Last Name': f.lastName, 'Phone': f.phone, 'Age': f.age, 'License Number': f.licenseNumber, 'Address': f.address
        });
        workbook.Sheets['Drivers'] = XLSX.utils.json_to_sheet(data);
        XLSX.writeFile(workbook, DRIVERS_FILE);
        res.json({ success: true });
    } catch (e) { res.status(500).json({ success: false }); }
});

app.listen(3000, () => console.log(`Server: http://localhost:3000`));