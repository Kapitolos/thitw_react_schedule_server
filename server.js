const express = require('express');
const fs = require('fs');
const path = require('path');
const bodyParser = require('body-parser');
const AWS = require('aws-sdk');
const stream = require('stream');
const app = express();
const cors = require('cors');
const router = express.Router();
const Excel = require('exceljs');

app.use(cors());
app.use(bodyParser.json());
app.use(router);

const daysOfWeek = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];

const DATA_DIR = __dirname;

function loadEnvFile() {
  const envPath = path.join(__dirname, '.env');
  if (!fs.existsSync(envPath)) {
    return;
  }
  fs.readFileSync(envPath, 'utf8').split(/\r?\n/).forEach(line => {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) {
      return;
    }
    const eq = trimmed.indexOf('=');
    if (eq === -1) {
      return;
    }
    const key = trimmed.slice(0, eq).trim();
    let value = trimmed.slice(eq + 1).trim();
    if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
      value = value.slice(1, -1);
    }
    if (!process.env[key]) {
      process.env[key] = value;
    }
  });
}

loadEnvFile();

function dataPath(filename) {
  return path.join(DATA_DIR, filename);
}

const S3_BUCKET = process.env.AWS_BUCKET_NAME || 'thitwstaffinfo';
const AWS_REGION = process.env.AWS_REGION || 'ca-central-1';
const useS3 = Boolean(process.env.AWS_ACCESS_KEY_ID && process.env.AWS_SECRET_ACCESS_KEY);

const s3 = useS3 ? new AWS.S3({
  accessKeyId: process.env.AWS_ACCESS_KEY_ID,
  secretAccessKey: process.env.AWS_SECRET_ACCESS_KEY,
  region: AWS_REGION
}) : null;

if (useS3) {
  console.log('Using S3 bucket', S3_BUCKET, 'in', AWS_REGION);
} else {
  console.log('Using local JSON files in', DATA_DIR);
}

function readLocalJson(filename, callback) {
  fs.readFile(dataPath(filename), 'utf8', (err, data) => {
    if (err) return callback(err);
    try {
      callback(null, JSON.parse(data));
    } catch (e) {
      callback(e);
    }
  });
}

function writeLocalJson(filename, json, callback) {
  fs.writeFile(dataPath(filename), JSON.stringify(json, null, 2), 'utf8', callback);
}

function getJson(filename, callback) {
  if (!useS3) {
    return readLocalJson(filename, callback);
  }
  s3.getObject({ Bucket: S3_BUCKET, Key: filename }, (err, data) => {
    if (err) return callback(err);
    try {
      callback(null, JSON.parse(data.Body.toString()));
    } catch (e) {
      callback(e);
    }
  });
}

function saveJson(filename, json, callback) {
  if (!useS3) {
    return writeLocalJson(filename, json, callback);
  }
  const body = Buffer.from(JSON.stringify(json, null, 2));
  s3.putObject({ Bucket: S3_BUCKET, Key: filename, Body: body }, callback);
}

app.get('/staff-availability', (req, res) => {
  getJson('staff_availability.json', (err, data) => {
    if (err) {
      console.error('Error reading staff_availability.json:', err);
      return res.status(500).send('Error reading file');
    }
    res.json(data);
  });
});

app.post('/update-booked-dates', (req, res) => {
    console.log("Received request to update booked dates");
    const updatedData = req.body;
    console.log("Data received:", updatedData);  // Log the received data

    const key = 'staff_availability.json';

    saveJson(key, updatedData, (err) => {
        if (err) {
            console.error('Error writing to staff_availability.json:', err);
            res.status(500).send('Error writing to file');
            return;
        }
        console.log('Successfully updated staff_availability.json');
        res.json({ success: true, message: "Booked dates updated successfully" });
    });
});

router.post('/update-staff-availability', (req, res) => {
  const { staffName, updatedData } = req.body;

  if (!staffName || !updatedData) {
    return res.status(400).json({ success: false, message: "Missing required data" });
  }

  getJson('staff_availability.json', (err, currentData) => {
    if (err) {
      console.error('Error reading staff_availability.json:', err);
      return res.status(500).send('Error reading file');
    }

    // Update the staff member's data
    currentData[staffName] = updatedData;

    // Write the updated data back to S3
    saveJson('staff_availability.json', currentData, (err) => {
      if (err) {
        console.error('Error writing to staff_availability.json:', err);
        return res.status(500).send('Error writing to file');
      }
      res.json({ success: true, message: "Staff availability updated successfully!" });
    });
  });
});

// Update restricted slots
router.post('/restricted-slots', (req, res) => {
    const newRestrictedSlots = req.body;
    const key = 'restricted_slots.json';

    saveJson(key, newRestrictedSlots, (err) => {
        if (err) {
            console.error('Error updating restricted slots:', err);
            res.status(500).send('Error updating restricted slots');
            return;
        }
        res.json({ success: true, message: "Restricted slots updated successfully" });
    });
});

// Fetch restricted slots
app.get('/restricted-slots', (req, res) => {
    getJson('restricted_slots.json', (err, slotsData) => {
        if (err) {
            console.error('Error fetching restricted slots:', err);
            return res.status(500).send('Error fetching restricted slots');
        }
        res.json(slotsData);
    });
});


function normalizeStaffRole(role) {
  return role === "support" ? "support" : "server";
}

function getStaffRoles(staff) {
  if (!staff) return [];
  if (staff.role === "both") return ["server", "support"];
  if (staff.role === "support") return ["support"];
  return ["server"];
}

function staffHasRole(staff, role) {
  return getStaffRoles(staff).includes(normalizeStaffRole(role));
}

function mergeStaffRole(existing, incoming) {
  const next = { ...existing };
  const incomingRole = normalizeStaffRole(incoming.role);
  if (incomingRole === "support") {
    if (!next.Runner) next.Runner = incoming.Runner;
  } else {
    if (!next.Bothams) next.Bothams = incoming.Bothams;
    if (!next.Hole) next.Hole = incoming.Hole;
  }
  const roles = new Set(getStaffRoles(existing));
  roles.add(incomingRole);
  next.role = roles.size > 1 ? "both" : [...roles][0];
  if (!next.booked_off_dates) {
    next.booked_off_dates = incoming.booked_off_dates || [];
  }
  return next;
}

app.post('/add-staff', (req, res) => {
    console.log("Received request to add new staff member");
    const newStaffData = req.body;
    console.log("Data received:", newStaffData);  // Log the received data

    getJson('staff_availability.json', (err, staffAvailability) => {
        if (err) {
            console.error('Error reading staff_availability.json:', err);
            res.status(500).send('Error reading from file');
            return;
        }

        const newStaffName = Object.keys(newStaffData)[0];
        const incoming = newStaffData[newStaffName];
        if (staffAvailability[newStaffName]) {
            if (staffHasRole(staffAvailability[newStaffName], incoming.role)) {
                res.status(400).send('Staff member already exists in that list');
                return;
            }
            staffAvailability[newStaffName] = mergeStaffRole(staffAvailability[newStaffName], incoming);
        } else {
            staffAvailability[newStaffName] = incoming;
        }
        saveJson('staff_availability.json', staffAvailability, (err) => {
            if (err) {
                console.error('Error writing to staff_availability.json:', err);
                res.status(500).send('Error writing to file');
                return;
            }
            console.log('Successfully added new staff member to staff_availability.json');
            res.send({ success: true, message: 'New staff member added' });
        });
    });
});

app.post('/remove-staff', (req, res) => {
    const { staffName } = req.body;

    getJson('staff_availability.json', (err, staffAvailability) => {
        if (err) {
            console.error('Error reading staff_availability.json:', err);
            res.status(500).send('Error reading from file');
            return;
        }

        if (staffAvailability[staffName]) {
            delete staffAvailability[staffName];
            saveJson('staff_availability.json', staffAvailability, (err) => {
                if (err) {
                    console.error('Error writing to staff_availability.json:', err);
                    res.status(500).send('Error writing to file');
                    return;
                }
                console.log(`Successfully removed staff member: ${staffName}`);
                res.send({ success: true, message: `Staff member ${staffName} removed` });
            });
        } else {
            res.status(404).send({ success: false, message: `Staff member ${staffName} not found` });
        }
    });
});

app.post('/update-max-shifts', (req, res) => {
    const { staffName, maxShifts, role } = req.body;

    getJson('staff_availability.json', (err, currentData) => {
        if (err) {
            console.error('Error reading staff_availability.json:', err);
            res.status(500).send('Error reading file');
            return;
        }

        if (currentData[staffName]) {
            if (role === "support") {
                currentData[staffName].support_max_shifts = maxShifts;
                if (currentData[staffName].role === "support") {
                    currentData[staffName].max_shifts = maxShifts;
                }
            } else {
                currentData[staffName].max_shifts = maxShifts;
            }
            saveJson('staff_availability.json', currentData, (err) => {
                if (err) {
                    console.error('Error writing to staff_availability.json:', err);
                    res.status(500).send('Error writing to file');
                    return;
                }
                res.send({ success: true, message: "Max shifts updated successfully" });
            });
        } else {
            res.status(404).send({ success: false, message: "Staff member not found" });
        }
    });
});




// Endpoint to save the schedule as an Excel file
app.post('/save-schedule', async (req, res) => {
    console.log("SERVER STARTED SAVE ATTEMPT");
    console.log(req.body); // Log the entire body
    const { dates, scheduleData } = req.body;
    
    // Create a new workbook and add a sheet
    const workbook = new Excel.Workbook();
    const sheet = workbook.addWorksheet('Schedule');

// Define the header row and apply styles
const headers = ['Shifts', ...dates];
const headerRow = sheet.addRow(headers);
const columnCount = headers.length;

const sectionColors = {
    header: 'FFF4F9FD',
    lunch: 'FFDCEEF8',
    lrunner: 'FFB5D6EE',
    bothams: 'FF8EB6D9',
    hole: 'FF6799C4',
    runner: 'FF407CAF'
};

function getSectionColor(sectionName) {
    const name = String(sectionName).toLowerCase();
    if (name.startsWith('l runner')) return sectionColors.lrunner;
    if (name.startsWith('lunch')) return sectionColors.lunch;
    if (name.includes('bothams')) return sectionColors.bothams;
    if (name.includes('hole')) return sectionColors.hole;
    if (name.includes('runner')) return sectionColors.runner;
    return sectionColors.lunch;
}

function paintCell(cell, argb, font) {
    cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb },
        bgColor: { argb }
    };
    cell.border = {
        top: { style: 'thin', color: { argb: 'FF000000' } },
        left: { style: 'thin', color: { argb: 'FF000000' } },
        bottom: { style: 'thin', color: { argb: 'FF000000' } },
        right: { style: 'thin', color: { argb: 'FF000000' } }
    };
    cell.font = font;
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
}

const timesNewRomanFont = {
    name: 'Times New Roman',
    size: 12
};

for (let colNumber = 1; colNumber <= columnCount; colNumber++) {
    paintCell(headerRow.getCell(colNumber), sectionColors.header, {
        ...timesNewRomanFont,
        bold: true,
        size: 13
    });
}

Object.entries(scheduleData || {}).forEach(([sectionName, days]) => {
    const rowValues = [sectionName];
    daysOfWeek.forEach(day => {
        rowValues.push((days && days[day]) || '');
    });

    const row = sheet.addRow(rowValues);
    const argb = getSectionColor(sectionName);

    for (let colNumber = 1; colNumber <= columnCount; colNumber++) {
        paintCell(row.getCell(colNumber), argb, {
            ...timesNewRomanFont,
            bold: colNumber === 1,
            size: colNumber === 1 ? 13 : 12
        });
    }
});







// Set the calculated width to each column after adding all rows
sheet.columns.forEach((column, index) => {
    // Add a buffer for padding, adjust the buffer size as needed
    const buffer = 5;

    // Filter out undefined or null values before calculating the length
    const columnValues = column.values.filter(val => val !== null && val !== undefined);

    const maxLength = columnValues.reduce((max, val) => {
        // If the value is a date, set a fixed length for formatted dates
        if (val instanceof Date) {
            return Math.max(max, 10); // Adjust this as per your date format
        }
        // Convert the value to string and calculate its length
        return Math.max(max, String(val).length);
    }, 0);

    // Apply buffer and set minimum width, if necessary
    column.width = maxLength + buffer > 10 ? maxLength + buffer : 10;
});

    const filePath = dataPath('schedule.xlsx');
    if (!useS3) {
        workbook.xlsx.writeFile(filePath)
            .then(() => {
                console.log('Schedule saved locally:', filePath);
                res.json({ success: true, message: 'Schedule saved successfully!', filePath });
            })
            .catch(err => {
                console.error('Error writing Excel file:', err);
                res.status(500).send('Error generating file');
            });
        return;
    }

    const passThrough = new stream.PassThrough();
    workbook.xlsx.write(passThrough)
        .then(() => {
            passThrough.end();
        })
        .catch(err => {
            console.error('Error writing Excel stream:', err);
            res.status(500).send('Error generating file');
        });

    passThrough.on('error', (streamError) => {
        console.error('Stream encountered an error:', streamError);
        if (!res.headersSent) {
            res.status(500).send('Error in stream processing');
        }
    });

    s3.upload({
        Bucket: S3_BUCKET,
        Key: 'schedule.xlsx',
        Body: passThrough,
        ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    }, (err, data) => {
        if (err) {
            console.error('Error uploading to S3:', err);
            res.status(500).send('Error uploading file');
            return;
        }
        console.log('File uploaded successfully:', data.Location);
        res.json({ success: true, message: 'Schedule saved successfully!', filePath: data.Location });
    });
});

app.get('/download-schedule', async (req, res) => {
    const date = req.query.date;
    if (!date) {
        return res.status(400).send('Date parameter is required');
    }

    const filename = `Schedule_${date}.xlsx`;
    if (!useS3) {
        const filePath = dataPath('schedule.xlsx');
        if (!fs.existsSync(filePath)) {
            return res.status(404).send('No saved schedule found');
        }
        res.download(filePath, filename, (err) => {
            if (err) {
                console.error('Error sending schedule file:', err);
                if (!res.headersSent) {
                    res.status(500).send('Error streaming file');
                }
            }
        });
        return;
    }

    const params = {
        Bucket: S3_BUCKET,
        Key: 'schedule.xlsx',
    };
    const fileStream = s3.getObject(params).createReadStream();
    fileStream.on('error', function(error) {
        console.error('Error streaming file from S3:', error);
        if (!res.headersSent) {
            res.status(500).send('Error streaming file');
        }
    });
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    fileStream.pipe(res);
});



app.get('/test-connection', (req, res) => {
  console.log("Test connection endpoint hit");
  res.json({ message: 'Connection successful!' });
});


const convertScheduleToCSV = (schedule) => {
    let csvArr = [];
    const daysOfWeek = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
    const slots = ["Lunch1", "Lunch2", "Bothams1", "Bothams2", "Bothams3", "Hole1", "Hole2" ];

    csvArr.push(['', ...daysOfWeek]);

    slots.forEach(slot => {
        let row = [];
        row.push(slot);

        daysOfWeek.forEach(day => {
            row.push(schedule[slot][day] || '');
        });

        csvArr.push(row);
    });

    return csvArr.map(e => e.join(",")).join("\n");
};


const PORT = process.env.PORT || 3001;

app.listen(PORT, () => {
  console.log(`Server started on http://localhost:${PORT}`);
});