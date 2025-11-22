require('dotenv').config();
const express = require('express');
const cors = require('cors');
const cron = require('node-cron');
const nodemailer = require('nodemailer');
const axios = require('axios');

// --- O365 Dependencies ---
const { ClientSecretCredential } = require('@azure/identity');
const { Client } = require('@microsoft/microsoft-graph-client');
require('isomorphic-fetch');

const app = express();
const PORT = process.env.PORT || 3000;

// --- CONFIGURATION ---
// รับค่า SMTP จาก Environment Variable
const EMAIL_HOST = process.env.EMAIL_HOST; // เช่น ttc-prod.smtps.jp
const EMAIL_PORT = process.env.EMAIL_PORT; // เช่น 587
const EMAIL_SECURE = process.env.EMAIL_SECURE === 'true'; // true หรือ false
const EMAIL_USER = process.env.EMAIL_USER;
const EMAIL_PASS = process.env.EMAIL_PASS;
const EXPECTED_SECRET = process.env.WEBHOOK_SECRET;

// O365 Specific Config (เผื่อไว้ ถ้าไม่ใช้ก็ไม่ต้องตั้งค่า)
const O365_TENANT_ID = process.env.O365_TENANT_ID;
const O365_CLIENT_ID = process.env.O365_CLIENT_ID;
const O365_CLIENT_SECRET = process.env.O365_CLIENT_SECRET;
const O365_SENDER_EMAIL = process.env.O365_SENDER_EMAIL || EMAIL_USER;

app.use(cors());
app.use(express.json());

let activeSchedules = {};

// --- EMAIL SENDING LOGIC (Dual Mode) ---
async function sendNotificationEmail(to, cc, subject, body) {
    if (!to) return;

    try {
        // Mode 1: Microsoft 365 (Graph API) - ถ้ามีค่า O365 ครบ จะใช้อันนี้ก่อน
        if (O365_TENANT_ID && O365_CLIENT_ID && O365_CLIENT_SECRET) {
            console.log('📧 Sending via O365 Graph API...');
            
            const credential = new ClientSecretCredential(
                O365_TENANT_ID,
                O365_CLIENT_ID,
                O365_CLIENT_SECRET
            );

            const client = Client.initWithMiddleware({
                authProvider: {
                    getAccessToken: async () => {
                        const token = await credential.getToken('https://graph.microsoft.com/.default');
                        return token.token;
                    }
                }
            });

            const message = {
                subject: subject,
                body: {
                    contentType: 'Text',
                    content: body
                },
                toRecipients: [
                    { emailAddress: { address: to } }
                ]
            };

            if (cc) {
                const ccList = cc.split(',').map(c => ({ emailAddress: { address: c.trim() } }));
                message.ccRecipients = ccList;
            }

            await client.api(`/users/${O365_SENDER_EMAIL}/sendMail`)
                .post({ message: message, saveToSentItems: false });

            console.log(`✅ O365 Email sent to: ${to}`);
        } 
        // Mode 2: Custom SMTP (ตามที่คุณต้องการ)
        else {
            console.log(`📧 Sending via SMTP (${EMAIL_HOST})...`);
            
            const transporter = nodemailer.createTransport({
                host: EMAIL_HOST,
                port: Number(EMAIL_PORT),
                secure: EMAIL_SECURE, // true for 465, false for other ports
                auth: {
                    user: EMAIL_USER,
                    pass: EMAIL_PASS
                },
                tls: {
                    rejectUnauthorized: false // ช่วยแก้ปัญหาเรื่อง Certificate ในบาง Server องค์กร
                }
            });

            const mailOptions = {
                from: `"Kintone Notify" <${EMAIL_USER}>`,
                to: to,
                cc: cc,
                subject: subject,
                text: body
            };
            await transporter.sendMail(mailOptions);
            console.log(`✅ SMTP Email sent to: ${to}`);
        }
    } catch (error) {
        console.error('❌ Email send failed:', error.message);
        if (error.response) {
            console.error('   Detail:', JSON.stringify(error.response));
        }
        throw error;
    }
}

function isValidRequest(req) {
    const clientSecret = req.headers['x-kintone-secret'];
    if (!EXPECTED_SECRET || EXPECTED_SECRET === clientSecret) {
        return true;
    }
    return false;
}

// --- ROUTES ---

app.get('/', (req, res) => {
    res.send('Kintone Notification Backend is Running! 🚀');
});

app.post('/notify', async (req, res) => {
    if (!isValidRequest(req)) {
        console.warn('⚠️ Unauthorized access attempt');
        return res.status(401).json({ error: 'Unauthorized: Invalid Secret' });
    }

    const data = req.body;

    if (data.test) {
        console.log('⚡ Test Connection received');
        return res.json({ status: 'success', message: 'Connection successful!' });
    }

    console.log('📨 Webhook Received:', data.subject);

    try {
        await sendNotificationEmail(data.email, data.cc, data.subject, data.message);
        res.json({ status: 'success', message: 'Notification processed' });
    } catch (err) {
        console.error('Error processing webhook:', err);
        res.status(500).json({ status: 'error', message: err.message });
    }
});

app.post('/register_schedule', (req, res) => {
    if (!isValidRequest(req)) return res.status(401).json({ error: 'Unauthorized' });

    const { appId, rules, apiToken, emailFieldCode, domain } = req.body;
    
    console.log(`🔄 Registering Schedule for App ID: ${appId}`);

    if (activeSchedules[appId]) {
        activeSchedules[appId].forEach(task => task.stop());
    }
    activeSchedules[appId] = [];

    rules.forEach((rule, index) => {
        if (!rule.triggerSchedule) return;

        const timeStr = rule.scheduleTimes || '08:00';
        const times = timeStr.split(',').map(t => t.trim());
        const freq = rule.scheduleFreq || 'daily';

        times.forEach(time => {
            const [hh, mm] = time.split(':');
            let cronExp = `${mm} ${hh} * * *`; 
            
            if (freq === 'weekdays') cronExp = `${mm} ${hh} * * 1-5`;
            if (freq === 'weekly_mon') cronExp = `${mm} ${hh} * * 1`;
            if (freq === 'monthly_1st') cronExp = `${mm} ${hh} 1 * *`;

            console.log(`   📅 Scheduled Rule #${index+1}: ${cronExp} (${freq})`);

            const task = cron.schedule(cronExp, async () => {
                console.log(`⏰ Executing Scheduled Task for App ${appId}, Rule #${index+1}`);
                await executeBatchCheck(appId, domain, apiToken, emailFieldCode, rule);
            });

            activeSchedules[appId].push(task);
        });
    });

    res.json({ status: 'success', message: `Registered ${activeSchedules[appId].length} schedules` });
});

async function executeBatchCheck(appId, domain, apiToken, emailFieldCode, rule) {
    try {
        const kintoneUrl = `https://${domain}/k/v1/records.json?app=${appId}`;
        const resp = await axios.get(kintoneUrl, {
            headers: { 'X-Cybozu-API-Token': apiToken }
        });
        
        const records = resp.data.records;
        console.log(`   🔎 Checking ${records.length} records...`);

        for (const record of records) {
            if (checkConditionBackend(record, rule)) {
                const emailTo = record[emailFieldCode]?.value;
                if (emailTo) {
                    const subject = replaceTemplateBackend(rule.subject, record);
                    const body = replaceTemplateBackend(rule.body, record);
                    console.log(`      Match found! Sending to ${emailTo}`);
                    await sendNotificationEmail(emailTo, rule.cc, subject, body);
                }
            }
        }
    } catch (err) {
        console.error('   ❌ Batch Execution Error:', err.response?.data || err.message);
    }
}

function checkConditionBackend(record, rule) {
    const fieldVal = record[rule.conditionField]?.value;
    let compareVal = rule.conditionValue;

    if (compareVal && compareVal.toLowerCase() === '{today}') {
        const d = new Date();
        compareVal = d.toISOString().split('T')[0];
    }
    else if (compareVal && compareVal.startsWith('{') && compareVal.endsWith('}')) {
        const targetField = compareVal.slice(1, -1);
        compareVal = record[targetField]?.value;
    }

    const cleanField = String(fieldVal).replace(/,/g, '');
    const cleanComp = String(compareVal).replace(/,/g, '');
    const numField = parseFloat(cleanField);
    const numComp = parseFloat(cleanComp);
    const isNumeric = !isNaN(numField) && !isNaN(numComp) && cleanField !== '' && cleanComp !== '';

    switch (rule.operator) {
        case '==': return fieldVal == compareVal;
        case '!=': return fieldVal != compareVal;
        case '>': return isNumeric ? (numField > numComp) : (fieldVal > compareVal);
        case '<': return isNumeric ? (numField < numComp) : (fieldVal < compareVal);
        case '>=': return isNumeric ? (numField >= numComp) : (fieldVal >= compareVal);
        case '<=': return isNumeric ? (numField <= numComp) : (fieldVal <= compareVal);
        case 'contains': return fieldVal && String(fieldVal).indexOf(compareVal) !== -1;
        case 'empty': return !fieldVal || fieldVal === '';
        case 'not_empty': return fieldVal && fieldVal !== '';
        default: return false;
    }
}

function replaceTemplateBackend(template, record) {
    if (!template) return '';
    return template.replace(/\{([^}]+)\}/g, (match, code) => {
        if (code === '$id') return record.$id.value;
        if (code === 'today') return new Date().toISOString().split('T')[0];
        return record[code]?.value || '';
    });
}

app.listen(PORT, () => {
    console.log(`Server running on port ${PORT}`);
});