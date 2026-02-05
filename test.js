const nodemailer = require('nodemailer');

const transporter = nodemailer.createTransport({
  host: 'smtp.office365.com',
  port: 587,
  secure: false,
  auth: {
    user: 'system.integration@indexim.co.id',
    pass: 'indexim.123',
  },
  tls: {
    rejectUnauthorized: false
  }
});

transporter.verify((error, success) => {
  if (error) {
    console.error('Gagal:', error);
  } else {
    console.log('Berhasil konek ke SMTP:', success);
  }
});
