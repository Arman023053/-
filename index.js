const ZKLib = require('zklib-js');
const { google } = require('googleapis');
const fs = require('fs');
const nodemailer = require('nodemailer');
const twilio = require('twilio');
const config = require('./config.json');

// Helper function to get the number of days in a month
function getDaysInMonth(year, month) { // month is 0-indexed
    return new Date(year, month + 1, 0).getDate();
}

// Helper function to get the short day name (e.g., 'Sun')
function getDayName(year, month, day) { // month is 0-indexed
    const dayIndex = new Date(year, month, day).getDay();
    return ['রবি', 'সোম', 'মঙ্গল', 'বুধ', 'বৃহঃ', 'শুক্র', 'শনি'][dayIndex];
}

// Helper function to convert a 0-based column index to a letter (A, B, C...)
function columnIndexToLetter(index) {
    let letter = '';
    while (index >= 0) {
        letter = String.fromCharCode(index % 26 + 65) + letter;
        index = Math.floor(index / 26) - 1;
    }
    return letter;
}

// Helper function to get previous month's dues
async function getPreviousDues(sheets, year, monthIndex, existingSheetTitles, bengaliMonths) {
    let prevMonthIndex = monthIndex - 1;
    let prevYear = year;
    if (prevMonthIndex < 0) {
        prevMonthIndex = 11;
        prevYear = year - 1;
    }

    const prevSheetName = `${bengaliMonths[prevMonthIndex]}-${prevYear}`;
    const duesMap = new Map();

    if (!existingSheetTitles.has(prevSheetName)) {
        console.log(`Previous month sheet "${prevSheetName}" not found. Assuming all previous dues are 0.`);
        return duesMap;
    }

    console.log(`Fetching previous dues from sheet: "${prevSheetName}"`);
    try {
        const response = await sheets.spreadsheets.values.get({
            spreadsheetId: config.sheetId,
            range: `'${prevSheetName}'`,
        });

        const rows = response.data.values;
        if (!rows || rows.length === 0) return duesMap;

        const headerRowIndex = rows.findIndex(row => row.includes('Student ID') && row.includes('Total Taka'));
        if (headerRowIndex === -1) return duesMap;

        const headerRow = rows[headerRowIndex];
        const idColIndex = headerRow.indexOf('Student ID');
        const dueColIndex = headerRow.indexOf('Total Taka');

        for (let i = headerRowIndex + 2; i < rows.length; i++) {
            const row = rows[i];
            if (row && row[idColIndex]) {
                duesMap.set(row[idColIndex], parseFloat(row[dueColIndex]) || 0);
            }
        }
        console.log(`Successfully fetched previous dues for ${duesMap.size} users.`);
    } catch (err) {
        console.error(`Error fetching data from previous sheet "${prevSheetName}":`, err.message);
    }
    
    return duesMap;
}

// Helper function to get user-specific meal charges from 'Student List' sheet
async function getMealCharges(sheets) {
    const mealChargesMap = new Map();
    const sheetName = 'Student List'; // This sheet should exist with user-specific charges
    console.log(`Fetching meal charges from sheet: "${sheetName}"`);
    try {
        const response = await sheets.spreadsheets.values.get({
            spreadsheetId: config.sheetId,
            range: `'${sheetName}'`,
        });

        const rows = response.data.values;
        if (!rows || rows.length === 0) {
            console.log(`Sheet "${sheetName}" is empty. Using default meal charge from config.json.`);
            return mealChargesMap;
        }

        const headerRow = rows.find(row => row.includes('Student ID') && row.includes('Meal Charge'));
        if (!headerRow) {
            console.log(`"Student ID" or "Meal Charge" column not found in "${sheetName}". Using default meal charge.`);
            return mealChargesMap;
        }

        const idColIndex = headerRow.indexOf('Student ID');
        const chargeColIndex = headerRow.indexOf('Meal Charge');

        for (const row of rows) {
            // Check if the row is not the header row
            if (row && row[idColIndex] && row[idColIndex].toString() !== 'Student ID') {
                const charge = parseFloat(row[chargeColIndex]);
                if (!isNaN(charge)) {
                    // Ensure studentId is treated as a string for consistent map keys
                    mealChargesMap.set(row[idColIndex].toString(), charge);
                }
            }
        }
        console.log(`Successfully fetched custom meal charges for ${mealChargesMap.size} users.`);
    } catch (err) {
        console.error(`Could not find or read "${sheetName}" sheet. Please create it with 'Student ID' and 'Meal Charge' columns to enable individual charges. Error: ${err.message}`);
    }
    return mealChargesMap;
}

// Helper function to get student contact information from 'Student List' sheet
async function getStudentContactInfo(sheets) {
    const contactMap = new Map();
    const sheetName = 'Student List';
    console.log(`Fetching student contact info from sheet: "${sheetName}"`);
    try {
        const response = await sheets.spreadsheets.values.get({
            spreadsheetId: config.sheetId,
            range: `'${sheetName}'`,
        });

        const rows = response.data.values;
        if (!rows || rows.length === 0) {
            console.log(`Sheet "${sheetName}" is empty. No contact info to fetch.`);
            return contactMap;
        }

        const headerRow = rows.find(row => row.includes('Student ID') && row.includes('Email') && row.includes('Phone'));
        if (!headerRow) {
            console.log(`"Student ID", "Email", or "Phone" column not found in "${sheetName}". Cannot fetch contact info.`);
            return contactMap;
        }

        const idColIndex = headerRow.indexOf('Student ID');
        const emailColIndex = headerRow.indexOf('Email');
        const phoneColIndex = headerRow.indexOf('Phone');

        for (const row of rows) {
            if (row && row[idColIndex] && row[idColIndex].toString() !== 'Student ID') {
                const studentId = row[idColIndex].toString();
                const email = row[emailColIndex] || '';
                const phone = row[phoneColIndex] || '';
                contactMap.set(studentId, { email, phone });
            }
        }
        console.log(`Successfully fetched contact info for ${contactMap.size} students.`);
    } catch (err) {
        console.error(`Could not find or read "${sheetName}" sheet for contact info. Error: ${err.message}`);
    }
    return contactMap;
}

// Function to send email reminder
async function sendEmailReminder(toEmail, studentName, totalDue) {
    if (!config.emailService || !config.emailUser || !config.emailPass) {
        console.warn("Email reminder not configured. Please add emailService, emailUser, and emailPass to config.json.");
        return;
    }
    if (!toEmail) {
        console.warn(`No email address provided for ${studentName}. Skipping email reminder.`);
        return;
    }

    const transporter = nodemailer.createTransport({
        service: config.emailService,
        auth: {
            user: config.emailUser,
            pass: config.emailPass,
        },
    });

    const mailOptions = {
        from: config.emailUser,
        to: toEmail,
        subject: 'মাসিক বিল পরিশোধের তাগাদা',
        html: `<p>প্রিয় ${studentName},</p><p>আপনার মাসিক বিল ${totalDue} টাকা বকেয়া আছে। অনুগ্রহ করে দ্রুত পরিশোধ করুন।</p><p>ধন্যবাদ।</p>`,
    };

    try {
        await transporter.sendMail(mailOptions);
        console.log(`Email reminder sent to ${studentName} (${toEmail})`);
    } catch (error) {
        console.error(`Error sending email reminder to ${studentName} (${toEmail}):`, error.message);
    }
}

// Function to send SMS reminder
async function sendSmsReminder(toPhoneNumber, studentName, totalDue) {
    if (!config.twilioAccountSid || !config.twilioAuthToken || !config.twilioPhoneNumber) {
        console.warn("Twilio SMS reminder not configured. Please add twilioAccountSid, twilioAuthToken, and twilioPhoneNumber to config.json.");
        return;
    }
    if (!toPhoneNumber) {
        console.warn(`No phone number provided for ${studentName}. Skipping SMS reminder.`);
        return;
    }

    const client = new twilio(config.twilioAccountSid, config.twilioAuthToken);

    try {
        await client.messages.create({
            body: `প্রিয় ${studentName}, আপনার মাসিক বিল ${totalDue} টাকা বকেয়া আছে। অনুগ্রহ করে দ্রুত পরিশোধ করুন।`, // Max 160 characters for single SMS
            to: toPhoneNumber,
            from: config.twilioPhoneNumber,
        });
        console.log(`SMS reminder sent to ${studentName} (${toPhoneNumber})`);
    } catch (error) {
        console.error(`Error sending SMS reminder to ${studentName} (${toPhoneNumber}):`, error.message);
    }
}


(async () => {
  let zk; // Define zk outside try block to access in finally
  try {
    // The constructor for zklib-js takes timeout as a number, not an object.
    // The 4th parameter is inport, which can be 0.
    zk = new ZKLib(config.deviceIP, config.devicePort, 5000, 0);
    await zk.createSocket();
    console.log('Successfully connected to device. Fetching data...');

    // Fetch users and attendance data
    const users = await zk.getUsers();
    const attendances = await zk.getAttendances();

    console.log('--- Full Logs Response From Device ---');
    console.log(JSON.stringify(attendances, null, 2));
    console.log('------------------------------------');
    console.log('--- Full Users Response From Device ---');
    console.log(JSON.stringify(users, null, 2));
    console.log('-------------------------------------');

    console.log(`Found ${attendances.data.length} attendance logs.`);
    console.log(`Found ${users.data.length} users.`);

    if (attendances.data.length === 0) {
      console.log("No attendance data to sync.");
      return;
    }

    // Create a map for easy user name lookup
    const userMap = new Map(users.data.map(user => [user.userId, user.name]));

    const auth = new google.auth.GoogleAuth({
      keyFile: 'credentials.json',
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const client = await auth.getClient();
    const sheets = google.sheets({ version: 'v4', auth: client });

    // Get individual meal charges
    const mealChargesMap = await getMealCharges(sheets);

    // Get student contact information
    const studentContactMap = await getStudentContactInfo(sheets);

    const bengaliMonths = ["জানুয়ারী", "ফেব্রুয়ারী", "মার্চ", "এপ্রিল", "মে", "জুন", "জুলাই", "আগস্ট", "সেপ্টেম্বর", "অক্টোবর", "নভেম্বর", "ডিসেম্বর"];
    const englishMonths = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

    // Group logs by month and year
    const groupedLogs = attendances.data.reduce((acc, log) => {
      if (!log || !log.recordTime) return acc;
      const date = new Date(log.recordTime);
      const year = date.getFullYear();
      const monthIndex = date.getMonth(); // 0-indexed
      const sheetName = `${bengaliMonths[monthIndex]}-${year}`;

      if (!acc[sheetName]) {
        acc[sheetName] = {
            year: year,
            monthIndex: monthIndex,
            presence: {}
        };
      }

      const userId = log.deviceUserId;
      if (!acc[sheetName].presence[userId]) {
        acc[sheetName].presence[userId] = new Set();
      }

      const dayOfMonth = date.getDate();
      acc[sheetName].presence[userId].add(dayOfMonth);

      return acc;
    }, {});

    if (Object.keys(groupedLogs).length === 0) {
        console.log("No valid attendance data with timestamps found.");
        return;
    }

    const spreadsheetInfo = await sheets.spreadsheets.get({
        spreadsheetId: config.sheetId,
    });
    const existingSheetTitles = new Set(spreadsheetInfo.data.sheets.map(s => s.properties.title));

    let totalSyncedRecords = 0;
    
    const today = new Date();
    const currentYear = today.getFullYear();
    const currentMonthIndex = today.getMonth();
    const currentDayOfMonth = today.getDate();

    for (const sheetName in groupedLogs) {
      const monthData = groupedLogs[sheetName];
      const { year, monthIndex, presence } = monthData;
      const daysInMonth = getDaysInMonth(year, monthIndex);

      const previousDuesMap = await getPreviousDues(sheets, year, monthIndex, existingSheetTitles, bengaliMonths);
      
      console.log(`Processing sheet: ${sheetName}`);

      try {
        if (!existingSheetTitles.has(sheetName)) {
          console.log(`Sheet "${sheetName}" does not exist. Creating it...`);
          await sheets.spreadsheets.batchUpdate({
            spreadsheetId: config.sheetId,
            requestBody: {
              requests: [{ addSheet: { properties: { title: sheetName } } }]
            }
          });
          console.log(`Sheet "${sheetName}" created successfully.`);
          existingSheetTitles.add(sheetName);
        }

        const dataForSheet = [];

        // 1. Header section
        dataForSheet.push(['নিউ', 'নানা', 'হোটেল']);
        dataForSheet.push([]); // Empty row
        dataForSheet.push(['হাজিরা', 'সিট', englishMonths[monthIndex], year]);
        dataForSheet.push([]); // Empty row
        const startDate = `1-${englishMonths[monthIndex].substring(0,3)}-${year}`;
        const endDate = `${daysInMonth}-${englishMonths[monthIndex].substring(0,3)}-${year}`;
        dataForSheet.push(['Start Date', startDate, ]);
        dataForSheet.push(['End Date', endDate, 'Total Days', daysInMonth]); // Empty row

        // 2. Grid Headers
        const dayNumberHeader = ['Serial', 'Student ID', 'Student Name'];
        const dayNameHeader = ['', '', ''];
        for (let i = 1; i <= daysInMonth; i++) {
            dayNumberHeader.push(i);
            dayNameHeader.push(getDayName(year, monthIndex, i));
        }
        dayNameHeader.push('Total Present', 'Total Absent', 'Previous Due', 'Total Due', 'Deposit', 'Total Taka', 'Payment Status', 'Transaction ID', 'Send Reminder');
        dayNumberHeader.push('', '', '', '', '', '', '', '', ''); // Empty cells for day names
        
        // Calculate and add Today's Present count if it's the current month
        let todaysPresentCount = 'N/A';
        if (year === currentYear && monthIndex === currentMonthIndex) {
            let presentCount = 0;
            for (const userId in presence) {
                if (presence[userId].has(currentDayOfMonth)) {
                    presentCount++;
                }
            }
            todaysPresentCount = presentCount;
        }
        
        const summaryRow = [];
        const totalAbsentColIndex = dayNameHeader.indexOf('Total Absent');
        summaryRow[totalAbsentColIndex - 1] = "Today's Present:";
        summaryRow[totalAbsentColIndex] = todaysPresentCount;
        dataForSheet.push(summaryRow);


        dataForSheet.push(dayNameHeader);
        dataForSheet.push(dayNumberHeader);

        // 3. User Attendance Rows
        let serial = 1;
        const firstUserRowIndex = dataForSheet.length + 1; // Google Sheets is 1-indexed

        for (const user of users.data) {
            const userName = userMap.get(user.userId) || `User ${user.userId}`;
            const userRow = [serial++, user.userId, userName];
            const userPresenceSet = presence[user.userId] || new Set();

            let totalPresent = 0;
            for (let day = 1; day <= daysInMonth; day++) {
                if (userPresenceSet.has(day)) {
                    userRow.push('p');
                    totalPresent++;
                } else {
                    userRow.push('a');
                }
            }

            const totalAbsent = daysInMonth - totalPresent;
            const previousDue = previousDuesMap.get(user.userId.toString()) || 0;
            
            // Use individual meal charge, fallback to global config, then to 0
            const chargePerDay = mealChargesMap.get(user.userId.toString()) || config.chargePerDay || 0;
            const currentCharge = totalPresent * chargePerDay;
            const totalDue = previousDue + currentCharge;

            const totalDueColLetter = columnIndexToLetter(dayNameHeader.indexOf('Total Due'));
            const depositColLetter = columnIndexToLetter(dayNameHeader.indexOf('Deposit'));
            const currentRowNumber = firstUserRowIndex + (serial - 2);
            const totalTakaFormula = `=${totalDueColLetter}${currentRowNumber}-${depositColLetter}${currentRowNumber}`;

            userRow.push(totalPresent, totalAbsent, previousDue, totalDue, '', totalTakaFormula, '', '', '');
            dataForSheet.push(userRow);

            // Reminder sending logic
            if (totalDue > 0) {
                const contactInfo = studentContactMap.get(user.userId.toString());
                if (contactInfo) {
                    if (contactInfo.email) {
                        await sendEmailReminder(contactInfo.email, userName, totalDue);
                    }
                    if (contactInfo.phone) {
                        await sendSmsReminder(contactInfo.phone, userName, totalDue);
                    }
                } else {
                    console.log(`No contact info found for ${userName} (ID: ${user.userId}). Skipping reminders.`);
                }
            }
        }

        // 4. Clear and write to the sheet
        console.log(`Clearing existing data from "${sheetName}"...`);
        await sheets.spreadsheets.values.clear({
            spreadsheetId: config.sheetId,
            range: `'${sheetName}'`,
        });

        console.log(`Writing new data to "${sheetName}"...`);
        const res = await sheets.spreadsheets.values.update({
            spreadsheetId: config.sheetId,
            range: `'${sheetName}'!A1`,
            valueInputOption: 'USER_ENTERED', // Use USER_ENTERED to interpret formulas
            requestBody: { values: dataForSheet }
        });

        if (res && res.data && res.data.updatedCells) {
            console.log(`✅ Wrote ${res.data.updatedCells} cells to sheet "${sheetName}"`);
            totalSyncedRecords += Object.values(presence).reduce((sum, daySet) => sum + daySet.size, 0);
        } else {
            console.log(`⚠️ Data sent to sheet "${sheetName}", but no update confirmation was received.`);
        }
      } catch (err) {
          console.error(`
❌ An error occurred while processing sheet "${sheetName}":`);
          console.error(err.message);
      }
    }

    if (totalSyncedRecords > 0) {
        console.log(`
Total attendance records processed: ${totalSyncedRecords}`);
        // *** রানিং ডেটা পাওয়ার জন্য এই অংশটি চালু করুন ***
        // সফলভাবে সিঙ্ক করার পর ডিভাইস থেকে লগ মুছে ফেললে, পরেরবার শুধু নতুন ডেটাই আসবে।
        // চালু করতে নিচের দুটি লাইনের সামনের '//' চিহ্ন মুছে দিন।
        //console.log('Clearing attendance logs from the device...');
        //await zk.clearAttendanceLog();
        //console.log('Logs cleared successfully.');
    }

  } catch (e) {
    if (e.message && e.message.includes('ETIMEDOUT')) {
      console.error(`
Error: Connection to the device at ${config.deviceIP}:${config.devicePort} timed out.`);
      console.error("Please check the following and try again:");
      console.error("  1. The attendance device is powered ON and connected to the network.");
      console.error(`  2. The device's IP address is correctly set to '${config.deviceIP}' in config.json.`);
      console.error("  3. Your computer and the device are on the same local network.");
      console.error(`  4. No firewall is blocking the connection on port ${config.devicePort}.`);
    } else if (e.message && e.message.includes('ECONNREFUSED')) {
        console.error(`
Error: Connection refused by the device at ${config.deviceIP}:${config.devicePort}.`);
        console.error("Please ensure the device is on and the IP address is correct.");
    } else {
      console.error('An unexpected error occurred:');
      console.error(e);
    }
  } finally {
    if (zk) {
      await zk.disconnect();
    }
  }
})();