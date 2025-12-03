import dotenv from "dotenv";
import nodemailer from "nodemailer";
import xlsx from "xlsx";
import path, { dirname } from "path";
import { fileURLToPath } from "url";

// ✅ Fix __dirname for ES Modules
const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

// ✅ Load Environment Variables
dotenv.config();

// ✅ HARD LIMIT: SEND ONLY 5 EMAILS
const DAILY_LIMIT = 15;

// ✅ Delay between emails (3 minutes = safest)
const DELAY_MS = 180000;

// ✅ Start from first row
const START_INDEX = 5;

// ✅ Load Excel File
const workbook = xlsx.readFile("Company Wise HR Contacts _ HR Contacts.xlsx");
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const recruiters = xlsx.utils.sheet_to_json(sheet);

// ✅ Nodemailer Setup (Gmail)
const transporter = nodemailer.createTransport({
  service: "gmail",
  auth: {
    user: process.env.EMAIL_USER,
    pass: process.env.EMAIL_PASS
  }
});

// ✅ Delay Helper
function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// ✅ Send One Mail
async function sendMail(rec) {
  const { Name, Email, Title, Company } = rec;

  if (!Email) {
    console.log(`❌ Skipped (No Email): ${Name}`);
    return;
  }

  const mailOptions = {
    from: `"Joel B Koshy" <${process.env.EMAIL_USER}>`,
    to: Email,
    subject: `Application for Full Stack Developer Role`,
    html: `
      <p>Dear ${Name || "Hiring Manager"},</p>

      <p>I hope you are doing well. I am actively seeking a <b>job change</b> and would like to express my interest in 
      opportunities at <b>${Company}</b>.</p>

      <p>I am a <b>Full Stack Engineer with 2+ years of experience</b> in:
      <br/>✅ React.js, Node.js, TypeScript
      <br/>✅ AWS, Docker, Kubernetes
      <br/>✅ Microservices & CI/CD</p>

      <p>Currently, I am working as a <b>Software Engineer</b> and would love to contribute to your team.</p>

      <p>Please find my <b>resume attached</b> for your kind review.</p>

      <p>Looking forward to hearing from you.</p>

      <br/>
      <p>Warm Regards,<br/>
      <b>Joel B Koshy</b><br/>
      Full Stack Engineer<br/>
      📧 joelbkoshy@gmail.com | 📞 +91 83308 29907</p>
    `,
    attachments: [
      {
        filename: "JOEL_B_KOSHY_SDE.pdf",
        path: path.join(__dirname, "JOEL B KOSHY SDE.pdf")
      }
    ]
  };

  try {
    await transporter.sendMail(mailOptions);
    console.log(`✅ Mail Sent -> ${Email}`);
  } catch (error) {
    console.log(`❌ Mail Failed -> ${Email}`, error.message);
  }
}

// ✅ Start Campaign (ONLY 5 MAILS)
async function startCampaign() {
  console.log(`📨 Total Emails in Excel: ${recruiters.length}`);
  console.log(`📦 Sending ONLY ${DAILY_LIMIT} emails now\n`);

  let sentCount = 0;

  for (let i = START_INDEX; i < recruiters.length; i++) {
    if (sentCount >= DAILY_LIMIT) {
      console.log(`\n⏹ Stopped after sending ${DAILY_LIMIT} emails safely.`);
      break;
    }

    const rec = recruiters[i];
    console.log(`\n[#${i + 1}] Sending to: ${rec.Email}`);

    await sendMail(rec);
    sentCount++;

    await sleep(DELAY_MS); // ✅ Safe delay
  }

  console.log(`\n✅ Run Complete. Total Sent: ${sentCount}`);
}

// ✅ Run
startCampaign();
