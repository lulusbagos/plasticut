// server.js

// 1. Impor modul yang diperlukan
const express = require('express');
const path = require('path');
const { Pool } = require('pg');
const multer = require('multer');
const fs = require('fs');
const nodemailer = require('nodemailer');
const PDFDocument = require('pdfkit');
const crypto = require('crypto');
require('dotenv').config();

// 2. Inisialisasi
const app = express();
const PORT = process.env.PORT || 3033;
const BASE_URL = process.env.BASE_URL || `http://localhost:${PORT}`;

// 3. Konfigurasi Database
const pool = new Pool({
    user: process.env.DB_USER,
    host: process.env.DB_HOST,
    database: process.env.DB_NAME,
    password: process.env.DB_PASSWORD,
    port: parseInt(process.env.DB_PORT, 10) || 5432,
});

// 4. Konfigurasi Nodemailer (SMTP)
const transporter = nodemailer.createTransport({
  host: process.env.SMTP_HOST || 'smtp.office365.com',
  port: parseInt(process.env.SMTP_PORT, 10) || 587,
  secure: false,
  auth: { 
    user: process.env.OUTLOOK_EMAIL,
    pass: process.env.OUTLOOK_PASSWORD
  },
  tls: {
    ciphers: 'SSLv3',
  },
});

console.log('📨 Konfigurasi SMTP dimuat. Verifikasi akan dilakukan saat email pertama dikirim.');


// 5. Konfigurasi Upload & Penyimpanan File
const uploadDir = 'uploads';
const laporanDir = 'laporan';
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir, { recursive: true });
if (!fs.existsSync(laporanDir)) fs.mkdirSync(laporanDir, { recursive: true });
if (!fs.existsSync(path.join(uploadDir, 'dokumentasi'))) fs.mkdirSync(path.join(uploadDir, 'dokumentasi'));
if (!fs.existsSync(path.join(uploadDir, 'data_pendukung'))) fs.mkdirSync(path.join(uploadDir, 'data_pendukung'));

const storage = multer.diskStorage({
    destination: (req, file, cb) => {
        const dest = file.fieldname === 'dokumentasi' ? path.join(uploadDir, 'dokumentasi') : path.join(uploadDir, 'data_pendukung');
        cb(null, dest);
    },
    filename: (req, file, cb) => {
        const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
        cb(null, uniqueSuffix + '-' + file.originalname);
    }
});
const upload = multer({ storage: storage });

// 6. Middleware
app.use(express.json()); 
app.use(express.urlencoded({ extended: true })); 
app.use(express.static('public')); 
app.use('/uploads', express.static(path.join(__dirname, 'uploads')));
app.use('/laporan', express.static(path.join(__dirname, 'laporan')));

// 7. Routes Halaman
app.get('/', (req, res) => res.sendFile(path.join(__dirname, 'index.html')));
app.get('/form', (req, res) => res.sendFile(path.join(__dirname, 'form.html')));
app.get('/dashboard', (req, res) => res.sendFile(path.join(__dirname, 'dashboard.html')));

// 8. Fungsi Helper (Didefinisikan sebelum Routes yang menggunakannya)
async function saveDataToDB(client, data, files, approvalToken, signatureData) {
    const {
        organisasi, departemen, lokasi, periode,
        pengurangan_data, persentase_pengurangan,
        kesimpulan, rekomendasi,
        dibuat_oleh, email_pengirim
    } = data;
    
    const dokumentasiPath = files['dokumentasi'] ? files['dokumentasi'][0].path.replace(/\\/g, '/') : null;
    const dataPendukungPath = files['data_pendukung'] ? files['data_pendukung'][0].path.replace(/\\/g, '/') : null;
    
    const query = `
        INSERT INTO laporan (
            organisasi, departemen, lokasi, periode, pengurangan_data, persentase_pengurangan,
            kesimpulan, rekomendasi,
            dokumentasi_path, data_pendukung_path, tanda_tangan, dibuat_oleh, email_pengirim, approval_token
        ) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13, $14) RETURNING id;
    `;
    const values = [
        organisasi, departemen, lokasi || null, periode || null, pengurangan_data, persentase_pengurangan,
        kesimpulan, rekomendasi,
        dokumentasiPath, dataPendukungPath, signatureData, dibuat_oleh, email_pengirim, approvalToken
    ];
    return client.query(query, values);
}

function createApprovalEmailHTML(data, reportId, token, level) {
    const approveUrl = `${BASE_URL}/api/approve?id=${reportId}&token=${token}&decision=approved`;
    const rejectUrl = `${BASE_URL}/api/approve?id=${reportId}&token=${token}&decision=rejected`;
    return `<div style="max-width: 600px; margin: auto; font-family: 'Segoe UI', sans-serif; background-color: #f9fafb; padding: 24px; border-radius: 10px; box-shadow: 0 0 10px rgba(0,0,0,0.05);"><h2 style="color: #047857; border-bottom: 2px solid #d1fae5; padding-bottom: 8px;">Permintaan Persetujuan Laporan (${level})</h2><p style="color: #374151;">Laporan baru telah dikirim oleh <strong>${data.dibuat_oleh}</strong> dari <strong>${data.organisasi} (${data.departemen || 'N/A'})</strong> dan membutuhkan persetujuan Anda.</p><h3 style="margin-top: 24px; color: #111827;">📋 Detail Laporan</h3><table style="width: 100%; border-collapse: collapse; margin: 12px 0; font-size: 14px; color: #374151;"><tr><td style="padding: 6px 0;"><strong>Organisasi:</strong></td><td>${data.organisasi}</td></tr><tr><td style="padding: 6px 0;"><strong>Departemen:</strong></td><td>${data.departemen || 'N/A'}</td></tr><tr><td style="padding: 6px 0;"><strong>Lokasi:</strong></td><td>${data.lokasi || 'N/A'}</td></tr><tr><td style="padding: 6px 0;"><strong>Periode:</strong></td><td>${data.periode || 'N/A'}</td></tr><tr><td style="padding: 6px 0;"><strong>Pengurangan:</strong></td><td>${data.persentase_pengurangan || '0 %'}</td></tr></table><p style="margin-top: 20px; color: #374151;">Pilih salah satu tindakan berikut:</p><div style="margin: 20px 0; text-align: center;"><a href="${approveUrl}" style="background-color: #10b981; color: white; padding: 12px 20px; text-decoration: none; border-radius: 6px; font-weight: bold; margin-right: 10px;">✅ Setujui</a><a href="${rejectUrl}" style="background-color: #ef4444; color: white; padding: 12px 20px; text-decoration: none; border-radius: 6px; font-weight: bold;">❌ Tolak</a></div><p style="font-size: 12px; color: #6b7280; text-align: center;">Laporan ini akan tetap dalam status <em>tertunda</em> jika tidak ada tindakan.</p></div>`;
}

async function sendApprovalEmail(recipient, data, files, reportId, token, level) {
    const pdfPath = await createReportPDF(data, files, reportId);
    const mailOptions = {
        from: `"Plasticut Notifikasi" <${process.env.OUTLOOK_EMAIL}>`,
        to: recipient,
        subject: `[PERLU PERSETUJUAN ${level}] Laporan dari ${data.organisasi}`,
        html: createApprovalEmailHTML(data, reportId, token, level),
        attachments: [{ filename: `laporan-${reportId}.pdf`, path: pdfPath }]
    };
    await transporter.sendMail(mailOptions);
    console.log(`Email persetujuan ${level} dikirim ke: ${recipient}`);
}

async function sendUserConfirmationEmail(data) {
    const mailOptions = {
        from: `"Plasticut Notifikasi" <${process.env.OUTLOOK_EMAIL}>`,
        to: data.email_pengirim,
        subject: `Laporan Anda dari ${data.organisasi} telah diterima`,
        html: `<h3>Terima Kasih, ${data.dibuat_oleh}!</h3><p>Laporan Anda telah berhasil kami terima dan saat ini sedang menunggu persetujuan dari HSE. Anda akan menerima notifikasi lebih lanjut setelah laporan diproses.</p><p>Salam Lestari,<br><b>Tim Plasticut</b></p>`,
    };
    await transporter.sendMail(mailOptions);
}

async function sendUserStatusUpdateEmail(report, statusMessage) {
    let subject = '';
    let body = '';

    if (statusMessage === 'disetujui oleh HSE') {
        subject = `[UPDATE] Laporan Anda telah disetujui oleh HSE`;
        body = `<h3>Laporan Anda Selangkah Lebih Maju!</h3><p>Kabar baik, laporan Anda (#${report.id}) telah berhasil disetujui oleh tim HSE dan sekarang sedang diteruskan ke PJO untuk peninjauan akhir.</p>`;
    } else if (statusMessage === 'disetujui sepenuhnya') {
        subject = `[SELAMAT] Laporan Anda telah disetujui sepenuhnya!`;
        body = `<h3>Aksi Anda Telah Divalidasi!</h3><p>Selamat, laporan Anda (#${report.id}) telah disetujui sepenuhnya. Kontribusi Anda sekarang akan tercatat di dasbor kami.</p><p>Terima kasih telah menjadi pahlawan lingkungan!</p>`;
    } else if (statusMessage === 'ditolak') {
        subject = `[UPDATE] Laporan Anda ditolak`;
        body = `<h3>Informasi Mengenai Laporan Anda</h3><p>Setelah peninjauan, dengan berat hati kami sampaikan bahwa laporan Anda (#${report.id}) tidak dapat disetujui saat ini. Silakan hubungi administrator untuk informasi lebih lanjut.</p>`;
    }

    const mailOptions = {
        from: `"Plasticut Notifikasi" <${process.env.OUTLOOK_EMAIL}>`,
        to: report.email_pengirim,
        subject: subject,
        html: `${body}<p>Salam Lestari,<br><b>Tim Plasticut</b></p>`,
    };
    await transporter.sendMail(mailOptions);
    console.log(`Email status '${statusMessage}' dikirim ke: ${report.email_pengirim}`);
}


async function sendFinalNotificationEmail(data) {
    const pdfPath = data.laporan_pdf_path;
    const mailOptions = {
        from: `"Plasticut Notifikasi" <${process.env.OUTLOOK_EMAIL}>`,
        to: 'enviro.site@indexim.co.id',
        cc: [],
        subject: `[FINAL] Laporan #${data.id} dari ${data.organisasi} Telah Disetujui`,
        html: `<h3>Laporan Disetujui Sepenuhnya</h3><p>Laporan #${data.id} dari <strong>${data.organisasi}</strong> oleh <strong>${data.dibuat_oleh}</strong> telah melewati semua tahap persetujuan dan sekarang berstatus 'approved'.</p><p>Laporan terlampir dalam format PDF.</p>`,
        attachments: [{ filename: `laporan-${data.id}.pdf`, path: pdfPath }]
    };
    await transporter.sendMail(mailOptions);
    console.log(`Email notifikasi final dikirim ke enviro.site`);
}

function createReportPDF(data, files, reportId) {
    const pdfPath = path.join(laporanDir, `laporan-${reportId}.pdf`);
    return new Promise((resolve, reject) => {
        const doc = new PDFDocument({ margin: 40, size: 'A4', font: 'Helvetica' });
        const stream = fs.createWriteStream(pdfPath);
        doc.pipe(stream);

        const colors = { primary: '#047857', secondary: '#555555', text: '#000000', lightText: '#888888' };
        const drawSectionTitle = (title) => {
            doc.moveDown(1.5).fontSize(14).font('Helvetica-Bold').fillColor(colors.primary).text(title.toUpperCase());
            doc.moveTo(40, doc.y).lineTo(555, doc.y).stroke('#dddddd').moveDown(0.5);
        };
        const drawField = (label, value) => {
            doc.fontSize(10).font('Helvetica-Bold').fillColor(colors.secondary).text(label, { continued: true });
            doc.font('Helvetica').fillColor(colors.text).text(`: ${value || 'N/A'}`);
        };

        const leftLogo = path.join(__dirname, 'public', 'assets', 'logo.png');
        const rightLogo = path.join(__dirname, 'public', 'assets', 'logo indexim putih.png');
        const headerY = 30;
        if (fs.existsSync(leftLogo)) doc.image(leftLogo, 40, headerY, { width: 60 });
        if (fs.existsSync(rightLogo)) doc.image(rightLogo, 495, headerY, { width: 60 });

        doc.fontSize(16).font('Helvetica-Bold').fillColor(colors.primary).text('LAPORAN AKSI LINGKUNGAN', { align: 'center' });
        doc.moveDown(0.2);
        doc.fontSize(10).font('Helvetica').fillColor(colors.secondary).text(`ID Laporan: #${reportId}`, { align: 'center' });

        drawSectionTitle('A. Informasi Umum');
        drawField('Nama Organisasi', data.organisasi);
        drawField('Departemen/Subcon', data.departemen);
        drawField('Lokasi', data.lokasi);
        drawField('Periode Pelaporan', data.periode);
        
        const penguranganData = typeof data.pengurangan_data === 'string' ? JSON.parse(data.pengurangan_data || '[]') : data.pengurangan_data || [];
        
        drawSectionTitle('B. Detail Kegiatan Pengurangan');
        penguranganData.forEach((item, index) => {
            doc.moveDown(0.5);
            doc.fontSize(10).font('Helvetica-Bold').fillColor(colors.secondary).text(`Kegiatan #${index + 1}: ${item.kegiatan}`);
            doc.font('Helvetica').fillColor(colors.text).text(`   - Data Awal: ${item.jumlah_awal} kg, Setelah Dikurangi: ${item.jumlah_setelah} kg`);
            doc.text(`   - Cara Pengurangan: ${item.cara || 'N/A'}`);
        });

        drawSectionTitle('C. Penggunaan Alternatif');
        drawField('Jenis Alternatif', data.alternatif_jenis);
        drawField('Penggunaan Sebelumnya', data.alternatif_jumlah_sebelum);
        drawField('Penggunaan Setelahnya', data.alternatif_jumlah_sesudah);

        drawSectionTitle('D. Pengumpulan & Pengolahan');
        drawField('Jumlah Dikumpulkan', `${data.kumpul_jumlah_kg || 0} kg`);
        drawField('Cara Pengolahan', data.kumpul_cara_pengolahan);

        drawSectionTitle('E. Hasil & Dampak');
        drawField('Persentase Pengurangan', data.persentase_pengurangan);

        drawSectionTitle('F. Kesimpulan & Rekomendasi');
        doc.fontSize(10).font('Helvetica-Bold').fillColor(colors.secondary).text('Kesimpulan:');
        doc.font('Helvetica').fillColor(colors.text).text(data.kesimpulan || 'N/A', { indent: 10 });
        doc.moveDown(0.5);
        doc.font('Helvetica-Bold').fillColor(colors.secondary).text('Rekomendasi:');
        doc.font('Helvetica').fillColor(colors.text).text(data.rekomendasi || 'N/A', { indent: 10 });

        drawSectionTitle('G. Lampiran');
        const docPath = files['dokumentasi']?.[0]?.path || data.dokumentasi_path;
        const supportPath = files['data_pendukung']?.[0]?.path || data.data_pendukung_path;
        doc.fontSize(10).font('Helvetica-Bold').fillColor(colors.secondary).text('1. Dokumentasi Aksi:').moveDown(0.3);
        if (docPath && fs.existsSync(docPath)) {
            doc.image(docPath, { width: 350, align: 'center' }).moveDown(0.5);
        } else {
            doc.fontSize(10).fillColor(colors.lightText).text('Tidak ada dokumentasi aksi dilampirkan.', { indent: 10 }).moveDown(0.5);
        }
        doc.fontSize(10).font('Helvetica-Bold').fillColor(colors.secondary).text('2. Data Pendukung:').moveDown(0.3);
        if (supportPath && fs.existsSync(supportPath)) {
            doc.image(supportPath, { width: 350, align: 'center' }).moveDown(0.5);
        } else {
            doc.fontSize(10).fillColor(colors.lightText).text('Tidak ada data pendukung dilampirkan.', { indent: 10 }).moveDown(0.5);
        }

        drawSectionTitle('H. Pernyataan');
        drawField('Dibuat oleh', data.dibuat_oleh);
        drawField('Email Pengirim', data.email_pengirim);
        doc.moveDown();
        doc.font('Helvetica-Bold').fillColor(colors.secondary).text('Tanda Tangan:');
        if (data.tanda_tangan) {
            if (data.tanda_tangan.startsWith('data:image/png;base64,')) {
                const signatureImage = Buffer.from(data.tanda_tangan.split(',')[1], 'base64');
                doc.image(signatureImage, { width: 150 });
            } else if (fs.existsSync(data.tanda_tangan)) {
                doc.image(data.tanda_tangan, { width: 150 });
            }
        }

        const generationDate = new Date().toLocaleString('id-ID', { dateStyle: 'full', timeStyle: 'long' });
        doc.fontSize(8).fillColor(colors.lightText).text(`Laporan ini dibuat secara otomatis pada: ${generationDate}`, 50, doc.page.height - 50, { align: 'center' });

        doc.end();
        stream.on('finish', () => resolve(pdfPath));
        stream.on('error', reject);
    });
}


// 9. API Endpoints
app.get('/api/companies', async (req, res) => {
    try {
        const { rows } = await pool.query('SELECT nama_perusahaan FROM tbl_m_perusahaan ORDER BY nama_perusahaan ASC');
        res.json(rows);
    } catch (error) { res.status(500).json({ message: 'Gagal mengambil daftar perusahaan.' }); }
});

// API BARU UNTUK DEPARTEMEN
app.get('/api/departments/:companyName', async (req, res) => {
    const { companyName } = req.params;
    try {
        const query = 'SELECT departemen FROM tbl_m_departemen WHERE nama_perusahaan = $1 ORDER BY departemen ASC';
        const { rows } = await pool.query(query, [companyName]);
        res.json(rows);
    } catch (error) {
        console.error(`API Error /api/departments/${companyName}:`, error);
        res.status(500).json({ message: 'Gagal mengambil daftar departemen.' });
    }
});

app.get('/api/reports/stats', async (req, res) => {
    try {
        const query = `
            WITH pengurangan_totals AS (
                SELECT id, (SELECT COALESCE(SUM((item->>'jumlah_awal')::numeric - (item->>'jumlah_setelah')::numeric), 0) FROM jsonb_array_elements(pengurangan_data) AS item) AS total_pengurangan FROM laporan WHERE status = 'approved'
            )
            SELECT
                (SELECT COUNT(*) FROM laporan WHERE status = 'approved') AS total_laporan,
                (SELECT COALESCE(SUM(total_pengurangan), 0) FROM pengurangan_totals) AS total_pengurangan_kg,
                (SELECT COUNT(DISTINCT organisasi) FROM laporan WHERE status = 'approved') AS total_perusahaan;
        `;
        const { rows } = await pool.query(query);
        res.json(rows[0]);
    } catch (error) {
        res.status(500).json({ message: 'Gagal mengambil statistik.' });
    }
});

app.get('/api/reports/summary', async (req, res) => {
    try {
        const { rows } = await pool.query("SELECT organisasi, COUNT(*) as total_laporan FROM laporan WHERE status = 'approved' GROUP BY organisasi ORDER BY total_laporan DESC");
        res.json(rows);
    } catch (error) { res.status(500).json({ message: 'Gagal mengambil data ringkasan.' }); }
});

app.get('/api/reports/highlights', async (req, res) => {
    try {
        const query = `
            SELECT dokumentasi_path as image_path, organisasi, (pengurangan_data->0->>'kegiatan') as kegiatan_utama
            FROM laporan 
            WHERE status = 'approved' AND dokumentasi_path IS NOT NULL AND dokumentasi_path != ''
            ORDER BY approved_by_pjo_at DESC 
            LIMIT 12;
        `;
        const { rows } = await pool.query(query);
        const sanitizedRows = rows.map(row => ({
            ...row,
            image_path: row.image_path.replace(/\\/g, '/')
        }));
        res.json(sanitizedRows);
    } catch (error) {
        console.error('API Error /api/reports/highlights:', error);
        res.status(500).json({ message: 'Gagal mengambil gambar highlights.' });
    }
});


// 10. Route Submit Formulir
app.post('/submit', upload.fields([
    { name: 'dokumentasi', maxCount: 1 },
    { name: 'data_pendukung', maxCount: 1 },
    { name: 'tanda_tangan_file', maxCount: 1 }
]), async (req, res) => {
    const client = await pool.connect();
    try {
        await client.query('BEGIN');
        const formData = req.body;
        const files = req.files;

        let signatureData = null;
        if (files['tanda_tangan_file']) {
            signatureData = files['tanda_tangan_file'][0].path.replace(/\\/g, '/');
        } else if (formData.tanda_tangan_base64) {
            signatureData = formData.tanda_tangan_base64;
        }

        const approvalToken = crypto.randomBytes(32).toString('hex');
        const result = await saveDataToDB(client, formData, files, approvalToken, signatureData);
        const reportId = result.rows[0].id;

        const atasanResult = await client.query('SELECT email_hse FROM tbl_m_perusahaan WHERE nama_perusahaan = $1', [formData.organisasi]);
        const emailHSE = atasanResult.rows[0]?.email_hse;

        if (emailHSE) {
            await sendApprovalEmail(emailHSE, formData, files, reportId, approvalToken, 'HSE');
        }
        await sendUserConfirmationEmail(formData);
        
        await client.query('COMMIT');
        res.status(201).json({ message: 'Laporan berhasil dikirim dan sedang menunggu persetujuan!', reportId });
    } catch (error) {
        await client.query('ROLLBACK');
        console.error('Error saat submit:', error);
        res.status(500).json({ message: 'Terjadi kesalahan pada server.' });
    } finally {
        client.release();
    }
});

// 11. ROUTE PERSETUJUAN
app.get('/api/approve', async (req, res) => {
    const { id, token, decision } = req.query;
    if (!id || !token || !['approved', 'rejected'].includes(decision)) {
        return res.status(400).send('<h1>Permintaan tidak valid.</h1>');
    }

    const client = await pool.connect();
    try {
        await client.query('BEGIN');
        const result = await client.query("SELECT * FROM laporan WHERE id = $1 AND approval_token = $2", [id, token]);
        
        if (result.rows.length === 0) {
            return res.status(404).send('<h1>Laporan tidak ditemukan, sudah diproses, atau link tidak valid.</h1>');
        }

        const report = result.rows[0];
        const currentStatus = report.status;

        if (decision === 'rejected') {
            await client.query("UPDATE laporan SET status = 'rejected', approval_token = NULL WHERE id = $1", [id]);
            await sendUserStatusUpdateEmail(report, 'ditolak');
            await client.query('COMMIT');
            return res.send(`<h1>Terima kasih! Laporan #${id} telah berhasil ditolak.</h1>`);
        }

        if (currentStatus === 'pending_hse_approval') {
            const pjoApprovalToken = crypto.randomBytes(32).toString('hex');
            await client.query("UPDATE laporan SET status = 'pending_pjo_approval', approved_by_hse_at = NOW(), approval_token = $1 WHERE id = $2", [pjoApprovalToken, id]);
            
            const companyEmails = await client.query('SELECT email_pjo FROM tbl_m_perusahaan WHERE nama_perusahaan = $1', [report.organisasi]);
            const emailPJO = companyEmails.rows[0]?.email_pjo;

            if (emailPJO) {
                await sendApprovalEmail(emailPJO, report, {}, id, pjoApprovalToken, 'PJO');
            }
            await sendUserStatusUpdateEmail(report, 'disetujui oleh HSE');
            
            await client.query('COMMIT');
            res.send(`<h1>Terima kasih! Laporan #${id} telah disetujui oleh HSE dan diteruskan ke PJO.</h1>`);
        } else if (currentStatus === 'pending_pjo_approval') {
            const pdfPath = await createReportPDF(report, {}, report.id);
            await client.query("UPDATE laporan SET status = 'approved', approved_by_pjo_at = NOW(), approval_token = NULL, laporan_pdf_path = $1 WHERE id = $2", [pdfPath, id]);
            
            await sendUserStatusUpdateEmail(report, 'disetujui sepenuhnya');
            await sendFinalNotificationEmail({ ...report, laporan_pdf_path: pdfPath });

            await client.query('COMMIT');
            res.send(`<h1>Terima kasih! Laporan #${id} telah disetujui sepenuhnya.</h1>`);
        }

    } catch (error) {
        await client.query('ROLLBACK');
        console.error('Error saat proses approval:', error);
        res.status(500).send('<h1>Terjadi kesalahan pada server.</h1>');
    } finally {
        client.release();
    }
});

// 12. Menjalankan Server
app.listen(PORT, () => {
    console.log(`🚀 Server berjalan di http://localhost:${PORT}`);
});
