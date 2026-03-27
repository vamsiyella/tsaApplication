/**
 * WFHS TSA Officer Application — Backend Server
 * ----------------------------------------------------
 * Stack: Node.js + Express
 * Features:
 *   - Accepts multipart form submissions (text + file uploads)
 *   - Saves every submission as a row in submissions.xlsx
 *   - Stores uploaded files in /uploads/<submission-id>/
 *   - Sends confirmation email to applicant
 *   - Sends notification email to officers
 *   - REST endpoint to view all submissions (password-protected)
 *
 * SETUP:
 *   1. npm install
 *   2. Copy .env.example → .env and fill in values
 *   3. node server.js
 *
 * DEPLOY TO RAILWAY / RENDER / FLY.IO:
 *   - Push this folder to GitHub
 *   - Connect repo to Railway (railway.app) — free tier works
 *   - Set environment variables in Railway dashboard
 *   - Done. Railway gives you a public URL like https://tsa-app.railway.app
 */

require('dotenv').config();
const express    = require('express');
const multer     = require('multer');
const cors       = require('cors');
const nodemailer = require('nodemailer');
const XLSX       = require('xlsx');
const path       = require('path');
const fs         = require('fs');
// uuid is an ESM-only package in v7+; use dynamic import inside an async IIFE
// so that require() (CommonJS) does not attempt to load it synchronously.
let uuidv4;

(async () => {
  ({ v4: uuidv4 } = await import('uuid'));

const app  = express();
const PORT = process.env.PORT || 3001;

// ── Directories ──────────────────────────────────────────
const UPLOADS_DIR     = path.join(__dirname, 'uploads');
const SUBMISSIONS_FILE = path.join(__dirname, 'submissions.xlsx');

if (!fs.existsSync(UPLOADS_DIR)) fs.mkdirSync(UPLOADS_DIR, { recursive: true });

// ── Middleware ────────────────────────────────────────────
app.use(cors({ origin: process.env.FRONTEND_URL || '*' }));
app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// ── Multer: dynamic per-submission folder ─────────────────
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    // submissionId is attached in middleware before multer runs
    const dir = path.join(UPLOADS_DIR, req.submissionId);
    fs.mkdirSync(dir, { recursive: true });
    cb(null, dir);
  },
  filename: (req, file, cb) => {
    // Sanitize original name, prepend field name for clarity
    const safe = file.originalname.replace(/[^a-zA-Z0-9._-]/g, '_');
    cb(null, `${file.fieldname}__${safe}`);
  }
});

const upload = multer({
  storage,
  limits: { fileSize: 20 * 1024 * 1024 }, // 20 MB per file
  fileFilter: (req, file, cb) => {
    const allowed = [
      'application/pdf',
      'application/msword',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'application/vnd.ms-excel',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'text/csv',
      'image/png',
      'image/jpeg',
      'application/zip',
      'application/x-zip-compressed',
    ];
    if (allowed.includes(file.mimetype)) {
      cb(null, true);
    } else {
      cb(new Error(`File type not allowed: ${file.mimetype}`));
    }
  }
});

// File fields we accept — matches the HTML form
const fileFields = [
  { name: 'resume',          maxCount: 1 },
  { name: 'transcript',      maxCount: 1 },
  { name: 'spreadsheet',     maxCount: 1 },
  { name: 'designGraphic',   maxCount: 5 },
];

// ── Inject submissionId before multer so storage can use it ──
function injectSubmissionId(req, res, next) {
  req.submissionId = uuidv4();
  next();
}

// ── Email transporter ─────────────────────────────────────
// Uses Gmail with an App Password (see .env.example)
// Swap for SendGrid / Resend / Mailgun in production for higher volume
const transporter = nodemailer.createTransport({
  service: 'gmail',
  auth: {
    user: process.env.EMAIL_USER,
    pass: process.env.EMAIL_PASS, // Gmail App Password, NOT your real password
  }
});

async function sendEmails(data, files, submissionId) {
  const officerEmail = process.env.OFFICER_EMAIL;
  const applicantEmail = data.email;

  // ── Officer notification ──
  const fileList = Object.entries(files)
    .map(([field, arr]) => arr.map(f => `  • ${field}: ${f.originalname}`).join('\n'))
    .join('\n');

  await transporter.sendMail({
    from: `"WFHS TSA Applications" <${process.env.EMAIL_USER}>`,
    to: officerEmail,
    subject: `[TSA App] New submission — ${data.fullName} (${data.position})`,
    text: `
New officer application received.

Submission ID : ${submissionId}
Name          : ${data.fullName}
Student ID    : ${data.studentId}
Grade         : ${data.grade}
Email         : ${applicantEmail}
Position      : ${data.position}
Years in TSA  : ${data.yearsInTsa}
Submitted     : ${new Date().toLocaleString('en-US', { timeZone: 'America/New_York' })}

Files uploaded:
${fileList || '  (none)'}

View all submissions: ${process.env.FRONTEND_URL || 'http://localhost:' + PORT}/admin/submissions
(Password required)
    `.trim(),
  });

  // ── Applicant confirmation ──
  if (applicantEmail) {
    await transporter.sendMail({
      from: `"WFHS TSA" <${process.env.EMAIL_USER}>`,
      to: applicantEmail,
      subject: `Your WFHS TSA Officer Application — ${data.position}`,
      text: `
Hi ${data.fullName},

We received your application for ${data.position} — you're all set.

Your submission ID is: ${submissionId}
Keep this for your records.

Results will be announced at the officer elections meeting. If you have questions in the meantime, reply to this email.

Good luck,
WFHS TSA Officer Team
      `.trim(),
    });
  }
}

// ── Excel: append a row ───────────────────────────────────
function appendToExcel(data, files, submissionId) {
  let workbook;
  let worksheet;

  const headers = [
    'Submission ID', 'Timestamp', 'Full Name', 'Student ID', 'Grade',
    'Email', 'Position', 'Years in TSA',
    // Universal
    'Q1 TSA Experience',
    'Q2 Competition Placements',
    // President
    'Q-P1 Chapter Trouble Plan',
    'Q-P2 Officer Conflict',
    'Q-P3 Chapter Vision',
    // VP
    'Q-VP1 Role Definition',
    'Q-VP2 Social Event Scenario',
    'Q-VP3 Disagree With President',
    // Secretary
    'Q-S1 Role & Systems',
    'Q-S2 Data Issues Noticed',
    'Q-S3 Communication System',
    // Reporter
    'Q-R1 Role Definition',
    'Q-R2 Design Rationale & Caption',
    'Q-R3 Content Calendar',
    // Treasurer
    'Q-T1 Systems & Transparency',
    'Q-T2 Fundraiser Plan',
    'Q-T3 Dues Collection Problem',
    // SAA
    'Q-SAA1 Role Definition',
    'Q-SAA2 Meeting Falling Apart',
    'Q-SAA3 Membership Plan',
    'Q-SAA4 Disruptive Member',
    // Files
    'Resume File', 'Transcript File', 'Spreadsheet File', 'Design File(s)',
  ];

  if (fs.existsSync(SUBMISSIONS_FILE)) {
    workbook  = XLSX.readFile(SUBMISSIONS_FILE);
    worksheet = workbook.Sheets['Submissions'];
  } else {
    workbook  = XLSX.utils.book_new();
    worksheet = XLSX.utils.aoa_to_sheet([headers]);
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Submissions');
  }

  const row = [
    submissionId,
    new Date().toLocaleString('en-US', { timeZone: 'America/New_York' }),
    data.fullName      || '',
    data.studentId     || '',
    data.grade         || '',
    data.email         || '',
    data.position      || '',
    data.yearsInTsa    || '',
    // Universal
    data.q1_experience       || '',
    data.q2_placements       || '',
    // President
    data.qp1_trouble         || '',
    data.qp2_conflict        || '',
    data.qp3_vision          || '',
    // VP
    data.qvp1_role           || '',
    data.qvp2_social         || '',
    data.qvp3_disagree       || '',
    // Secretary
    data.qs1_role            || '',
    data.qs2_dataIssues      || '',
    data.qs3_comms           || '',
    // Reporter
    data.qr1_role            || '',
    data.qr2_designRationale || '',
    data.qr3_calendar        || '',
    // Treasurer
    data.qt1_systems         || '',
    data.qt2_fundraiser      || '',
    data.qt3_dues            || '',
    // SAA
    data.qsaa1_role          || '',
    data.qsaa2_meeting       || '',
    data.qsaa3_membership    || '',
    data.qsaa4_disruptive    || '',
    // Files
    files.resume        ? files.resume[0].originalname        : '',
    files.transcript    ? files.transcript[0].originalname    : '',
    files.spreadsheet   ? files.spreadsheet[0].originalname   : '',
    files.designGraphic ? files.designGraphic.map(f => f.originalname).join(', ') : '',
  ];

  XLSX.utils.sheet_add_aoa(worksheet, [row], { origin: -1 });
  XLSX.writeFile(workbook, SUBMISSIONS_FILE);
}

// ═══════════════════════════════════════════════════════════
//  ROUTES
// ═══════════════════════════════════════════════════════════

// ── Health check ─────────────────────────────────────────
app.get('/', (req, res) => {
  res.json({ status: 'ok', service: 'WFHS TSA Application Backend' });
});

// ── Submit application ────────────────────────────────────
app.post(
  '/api/submit',
  injectSubmissionId,
  upload.fields(fileFields),
  async (req, res) => {
    try {
      const data  = req.body;
      const files = req.files || {};

      // Basic validation
      const required = ['fullName', 'studentId', 'grade', 'email', 'position'];
      const missing  = required.filter(k => !data[k] || !data[k].toString().trim());
      if (missing.length) {
        return res.status(400).json({
          error: 'Missing required fields',
          fields: missing,
        });
      }

      // Validate email format
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.email)) {
        return res.status(400).json({ error: 'Invalid email address' });
      }

      // Save to Excel
      appendToExcel(data, files, req.submissionId);

      // Send emails (non-blocking — don't fail submission if email fails)
      sendEmails(data, files, req.submissionId).catch(err =>
        console.error('Email error:', err.message)
      );

      res.json({
        success: true,
        submissionId: req.submissionId,
        message: `Application received for ${data.fullName}. Check your email for confirmation.`,
      });

    } catch (err) {
      console.error('Submission error:', err);
      res.status(500).json({ error: 'Server error. Please try again or contact an officer.' });
    }
  }
);

// ── Admin: view all submissions (password protected) ──────
app.get('/admin/submissions', (req, res) => {
  const adminPass = process.env.ADMIN_PASSWORD;
  const provided  = req.query.password || req.headers['x-admin-password'];

  if (!adminPass || provided !== adminPass) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  if (!fs.existsSync(SUBMISSIONS_FILE)) {
    return res.json({ submissions: [], count: 0 });
  }

  const workbook  = XLSX.readFile(SUBMISSIONS_FILE);
  const worksheet = workbook.Sheets['Submissions'];
  const rows      = XLSX.utils.sheet_to_json(worksheet);

  res.json({ submissions: rows, count: rows.length });
});

// ── Admin: download submissions Excel ────────────────────
app.get('/admin/download', (req, res) => {
  const adminPass = process.env.ADMIN_PASSWORD;
  const provided  = req.query.password || req.headers['x-admin-password'];

  if (!adminPass || provided !== adminPass) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  if (!fs.existsSync(SUBMISSIONS_FILE)) {
    return res.status(404).json({ error: 'No submissions yet' });
  }

  res.download(SUBMISSIONS_FILE, 'tsa-applications.xlsx');
});

// ── Admin: download a specific applicant's files ──────────
app.get('/admin/files/:submissionId', (req, res) => {
  const adminPass = process.env.ADMIN_PASSWORD;
  const provided  = req.query.password || req.headers['x-admin-password'];

  if (!adminPass || provided !== adminPass) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const dir = path.join(UPLOADS_DIR, req.params.submissionId);
  if (!fs.existsSync(dir)) {
    return res.status(404).json({ error: 'Submission not found' });
  }

  const files = fs.readdirSync(dir).map(f => ({
    name: f,
    url: `/admin/file/${req.params.submissionId}/${f}?password=${provided}`,
  }));

  res.json({ files });
});

app.get('/admin/file/:submissionId/:filename', (req, res) => {
  const adminPass = process.env.ADMIN_PASSWORD;
  const provided  = req.query.password || req.headers['x-admin-password'];

  if (!adminPass || provided !== adminPass) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const filePath = path.join(UPLOADS_DIR, req.params.submissionId, req.params.filename);
  if (!fs.existsSync(filePath)) {
    return res.status(404).json({ error: 'File not found' });
  }

  res.sendFile(filePath);
});

// ── Error handler ─────────────────────────────────────────
app.use((err, req, res, next) => {
  if (err instanceof multer.MulterError) {
    return res.status(400).json({ error: `Upload error: ${err.message}` });
  }
  if (err) {
    return res.status(400).json({ error: err.message });
  }
  next();
});

// ── Start ─────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`\n✅ WFHS TSA Backend running on port ${PORT}`);
  console.log(`   POST /api/submit          — receive applications`);
  console.log(`   GET  /admin/submissions   — view all (password required)`);
  console.log(`   GET  /admin/download      — download Excel (password required)`);
  console.log(`   GET  /admin/files/:id     — list uploaded files for a submission\n`);
});

})(); // end async IIFE
