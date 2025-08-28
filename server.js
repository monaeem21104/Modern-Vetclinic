// server.js - Backend كامل للعيادة البيطرية

require('dotenv').config();
const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const multer = require('multer');
const path = require('path');
const nodemailer = require('nodemailer');
const ExcelJS = require('exceljs');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 5000;

// Middleware
app.use(cors());
app.use(express.json());
app.use('/uploads', express.static(path.join(__dirname, 'uploads')));

// MongoDB Connection
mongoose.connect(process.env.MONGODB_URI || 'mongodb://localhost:27017/vet_clinic', {
    useNewUrlParser: true,
    useUnifiedTopology: true
})
.then(() => console.log('Connected to MongoDB'))
.catch(err => console.error('MongoDB connection error:', err));

// نماذج البيانات (Schemas)
const UserSchema = new mongoose.Schema({
    name: { type: String, required: true },
    email: { type: String, required: true, unique: true },
    password: { type: String, required: true },
    role: { type: String, enum: ['admin', 'vet', 'client'], default: 'client' },
    phone: { type: String },
    pets: [{ type: mongoose.Schema.Types.ObjectId, ref: 'Pet' }]
}, { timestamps: true });

const PetSchema = new mongoose.Schema({
    name: { type: String, required: true },
    type: { type: String, enum: ['dog', 'cat', 'bird', 'horse', 'cow', 'fish'], required: true },
    breed: { type: String },
    age: { type: Number },
    owner: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    medicalHistory: [{
        date: { type: Date, default: Date.now },
        diagnosis: String,
        treatment: String,
        vet: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
    }]
}, { timestamps: true });

const AppointmentSchema = new mongoose.Schema({
    pet: { type: mongoose.Schema.Types.ObjectId, ref: 'Pet', required: true },
    owner: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    vet: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    date: { type: Date, required: true },
    time: { type: String, required: true },
    service: { type: String, required: true },
    status: { type: String, enum: ['pending', 'confirmed', 'completed', 'cancelled'], default: 'pending' },
    notes: { type: String }
}, { timestamps: true });

const ServiceSchema = new mongoose.Schema({
    name: { type: String, required: true },
    description: { type: String, required: true },
    price: { type: Number, required: true },
    duration: { type: Number, required: true }, // in minutes
    category: { type: String, enum: ['general', 'surgery', 'dental', 'emergency', 'consultation'] }
});

const ArticleSchema = new mongoose.Schema({
    title: { type: String, required: true },
    content: { type: String, required: true },
    author: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    category: { type: String, enum: ['pets', 'horses', 'cows', 'buffaloes', 'dairy', 'fish'], required: true },
    image: { type: String },
    views: { type: Number, default: 0 }
}, { timestamps: true });

// إنشاء النماذج (Models)
const User = mongoose.model('User', UserSchema);
const Pet = mongoose.model('Pet', PetSchema);
const Appointment = mongoose.model('Appointment', AppointmentSchema);
const Service = mongoose.model('Service', ServiceSchema);
const Article = mongoose.model('Article', ArticleSchema);

// تكوين Multer لرفع الملفات
const storage = multer.diskStorage({
    destination: (req, file, cb) => {
        cb(null, 'uploads/');
    },
    filename: (req, file, cb) => {
        cb(null, Date.now() + path.extname(file.originalname));
    }
});

const upload = multer({ storage });

// Middleware للتحقق من التوكن
const authenticate = async (req, res, next) => {
    try {
        const token = req.header('Authorization').replace('Bearer ', '');
        const decoded = jwt.verify(token, process.env.JWT_SECRET || 'vetclinicsecret');
        const user = await User.findOne({ _id: decoded._id });
        
        if (!user) {
            throw new Error();
        }
        
        req.user = user;
        req.token = token;
        next();
    } catch (err) {
        res.status(401).send({ error: 'Please authenticate.' });
    }
};

// تكوين Nodemailer
const transporter = nodemailer.createTransport({
    service: 'gmail',
    auth: {
        user: process.env.EMAIL_USER,
        pass: process.env.EMAIL_PASS
    }
});

// دالة لحفظ البيانات في ملف Excel
async function saveToExcel(data) {
    try {
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet('حجوزات العيادة البيطرية');
        
        // إضافة العناوين
        worksheet.columns = [
            { header: 'رقم الحجز', key: 'id', width: 15 },
            { header: 'اسم العميل', key: 'customerName', width: 20 },
            { header: 'البريد الإلكتروني', key: 'email', width: 25 },
            { header: 'رقم الهاتف', key: 'phone', width: 20 },
            { header: 'نوع الحيوان', key: 'petType', width: 15 },
            { header: 'اسم الحيوان', key: 'petName', width: 20 },
            { header: 'الخدمة المطلوبة', key: 'service', width: 25 },
            { header: 'التاريخ', key: 'date', width: 15 },
            { header: 'الوقت', key: 'time', width: 15 },
            { header: 'الحالة', key: 'status', width: 15 },
            { header: 'ملاحظات', key: 'notes', width: 30 },
            { header: 'تاريخ الحجز', key: 'createdAt', width: 20 }
        ];
        
        // إضافة البيانات
        worksheet.addRow({
            id: data.id || Date.now(),
            customerName: data.customerName,
            email: data.email,
            phone: data.phone,
            petType: data.petType,
            petName: data.petName,
            service: data.service,
            date: data.date,
            time: data.time,
            status: 'معلق',
            notes: data.notes || '',
            createdAt: new Date().toLocaleDateString('ar-EG')
        });
        
        // حفظ الملف
        const fileName = `vet_clinic_bookings_${new Date().toISOString().split('T')[0]}.xlsx`;
        const filePath = path.join(__dirname, 'bookings', fileName);
        
        // إنشاء مجلد الحجوزات إذا لم يكن موجوداً
        if (!fs.existsSync(path.join(__dirname, 'bookings'))) {
            fs.mkdirSync(path.join(__dirname, 'bookings'));
        }
        
        await workbook.xlsx.writeFile(filePath);
        console.log(`تم حفظ الحجز في ملف: ${fileName}`);
        return fileName;
    } catch (error) {
        console.error('خطأ في حفظ البيانات في Excel:', error);
        throw error;
    }
}

// Routes

// 1. Authentication Routes
app.post('/api/register', async (req, res) => {
    try {
        const { name, email, password, phone } = req.body;
        const hashedPassword = await bcrypt.hash(password, 8);
        const user = new User({ name, email, password: hashedPassword, phone });
        await user.save();
        
        const token = jwt.sign({ _id: user._id }, process.env.JWT_SECRET || 'vetclinicsecret');
        res.status(201).send({ user, token });
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

app.post('/api/login', async (req, res) => {
    try {
        const { email, password } = req.body;
        const user = await User.findOne({ email });
        
        if (!user) {
            throw new Error('Invalid login credentials');
        }
        
        const isMatch = await bcrypt.compare(password, user.password);
        if (!isMatch) {
            throw new Error('Invalid login credentials');
        }
        
        const token = jwt.sign({ _id: user._id }, process.env.JWT_SECRET || 'vetclinicsecret');
        res.send({ user, token });
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

// 2. User Routes
app.get('/api/users/me', authenticate, async (req, res) => {
    res.send(req.user);
});

app.patch('/api/users/me', authenticate, async (req, res) => {
    const updates = Object.keys(req.body);
    const allowedUpdates = ['name', 'email', 'phone', 'password'];
    const isValidOperation = updates.every(update => allowedUpdates.includes(update));
    
    if (!isValidOperation) {
        return res.status(400).send({ error: 'Invalid updates!' });
    }
    
    try {
        updates.forEach(update => req.user[update] = req.body[update]);
        if (req.body.password) {
            req.user.password = await bcrypt.hash(req.body.password, 8);
        }
        await req.user.save();
        res.send(req.user);
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

// 3. Pet Routes
app.post('/api/pets', authenticate, async (req, res) => {
    try {
        const pet = new Pet({ ...req.body, owner: req.user._id });
        await pet.save();
        
        // Add pet to user's pets array
        req.user.pets.push(pet._id);
        await req.user.save();
        
        res.status(201).send(pet);
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

app.get('/api/pets', authenticate, async (req, res) => {
    try {
        const pets = await Pet.find({ owner: req.user._id });
        res.send(pets);
    } catch (err) {
        res.status(500).send({ error: err.message });
    }
});

app.get('/api/pets/:id', authenticate, async (req, res) => {
    try {
        const pet = await Pet.findOne({ _id: req.params.id, owner: req.user._id });
        if (!pet) {
            return res.status(404).send();
        }
        res.send(pet);
    } catch (err) {
        res.status(500).send({ error: err.message });
    }
});

// 4. Appointment Routes
app.post('/api/appointments', authenticate, async (req, res) => {
    try {
        const appointment = new Appointment({ ...req.body, owner: req.user._id });
        await appointment.save();
        
        // Send confirmation email
        const user = await User.findById(req.user._id);
        const mailOptions = {
            from: process.env.EMAIL_USER,
            to: user.email,
            subject: 'تم حجز موعد في العيادة البيطرية',
            html: `
                <h1>شكراً لحجزك معنا</h1>
                <p>تم حجز موعد لحيوانك الأليف في ${appointment.date.toLocaleDateString()} الساعة ${appointment.time}</p>
                <p>الخدمة: ${appointment.service}</p>
                <p>سيتم تأكيد الحجز خلال 24 ساعة</p>
            `
        };
        
        transporter.sendMail(mailOptions, (error, info) => {
            if (error) {
                console.log('Error sending email:', error);
            } else {
                console.log('Email sent:', info.response);
            }
        });
        
        res.status(201).send(appointment);
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

app.get('/api/appointments', authenticate, async (req, res) => {
    try {
        let appointments;
        if (req.user.role === 'vet') {
            appointments = await Appointment.find({ vet: req.user._id })
                .populate('pet')
                .populate('owner');
        } else {
            appointments = await Appointment.find({ owner: req.user._id })
                .populate('pet')
                .populate('vet');
        }
        res.send(appointments);
    } catch (err) {
        res.status(500).send({ error: err.message });
    }
});

app.patch('/api/appointments/:id', authenticate, async (req, res) => {
    try {
        const appointment = await Appointment.findById(req.params.id);
        if (!appointment) {
            return res.status(404).send();
        }
        
        // Only vet can update appointment status
        if (req.user.role === 'vet' && req.body.status) {
            appointment.status = req.body.status;
            await appointment.save();
            
            // Send status update email
            const user = await User.findById(appointment.owner);
            const mailOptions = {
                from: process.env.EMAIL_USER,
                to: user.email,
                subject: 'تحديث حالة الموعد',
                html: `
                    <h1>تحديث حالة الموعد</h1>
                    <p>حالة الموعد الخاص بك الآن: ${req.body.status}</p>
                    <p>تاريخ الموعد: ${appointment.date.toLocaleDateString()} الساعة ${appointment.time}</p>
                `
            };
            
            transporter.sendMail(mailOptions);
        }
        
        res.send(appointment);
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

// 5. Services Routes
app.get('/api/services', async (req, res) => {
    try {
        const services = await Service.find();
        res.send(services);
    } catch (err) {
        res.status(500).send({ error: err.message });
    }
});

// 6. Articles Routes
app.get('/api/articles', async (req, res) => {
    try {
        const { category } = req.query;
        let query = {};
        if (category) {
            query.category = category;
        }
        
        const articles = await Article.find(query)
            .populate('author', 'name')
            .sort({ createdAt: -1 });
        res.send(articles);
    } catch (err) {
        res.status(500).send({ error: err.message });
    }
});

app.get('/api/articles/:id', async (req, res) => {
    try {
        const article = await Article.findByIdAndUpdate(
            req.params.id,
            { $inc: { views: 1 } },
            { new: true }
        ).populate('author', 'name');
        
        if (!article) {
            return res.status(404).send();
        }
        
        res.send(article);
    } catch (err) {
        res.status(500).send({ error: err.message });
    }
});

app.post('/api/articles', authenticate, upload.single('image'), async (req, res) => {
    try {
        if (req.user.role !== 'vet' && req.user.role !== 'admin') {
            throw new Error('Only vets and admins can create articles');
        }
        
        const articleData = {
            ...req.body,
            author: req.user._id
        };
        
        if (req.file) {
            articleData.image = req.file.path;
        }
        
        const article = new Article(articleData);
        await article.save();
        res.status(201).send(article);
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

// 7. Contact Form Route
app.post('/api/contact', async (req, res) => {
    try {
        const { name, email, phone, message } = req.body;
        
        const mailOptions = {
            from: process.env.EMAIL_USER,
            to: process.env.ADMIN_EMAIL || 'mohammedabdelnaeim18@gmail.com',
            subject: 'رسالة جديدة من نموذج الاتصال',
            html: `
                <h1>رسالة جديدة من ${name}</h1>
                <p><strong>البريد الإلكتروني:</strong> ${email}</p>
                <p><strong>الهاتف:</strong> ${phone || 'غير متوفر'}</p>
                <p><strong>الرسالة:</strong></p>
                <p>${message}</p>
            `
        };
        
        transporter.sendMail(mailOptions, (error, info) => {
            if (error) {
                console.log('Error sending email:', error);
                return res.status(500).send({ error: 'Failed to send message' });
            }
            res.send({ message: 'Message sent successfully' });
        });
    } catch (err) {
        res.status(400).send({ error: err.message });
    }
});

// 8. Booking Route - نظام الحجز الجديد
app.post('/api/booking', async (req, res) => {
    try {
        const { customerName, email, phone, petType, petName, service, date, time, notes } = req.body;
        
        // حفظ البيانات في ملف Excel
        const excelData = {
            customerName,
            email,
            phone,
            petType,
            petName,
            service,
            date,
            time,
            notes
        };
        
        const fileName = await saveToExcel(excelData);
        
        // إرسال رسالة تأكيد بالبريد الإلكتروني
        const mailOptions = {
            from: process.env.EMAIL_USER || 'noreply@vetclinic.com',
            to: email,
            subject: 'تم حجز موعدك بنجاح في العيادة البيطرية',
            html: `
                <div style="font-family: 'Tajawal', Arial, sans-serif; direction: rtl; text-align: right;">
                    <h1 style="color: #059669; text-align: center;">🎉 تم الحجز بنجاح! 🎉</h1>
                    <div style="background: #f0fdf4; padding: 20px; border-radius: 10px; margin: 20px 0;">
                        <h2 style="color: #065f46;">تفاصيل الحجز:</h2>
                        <p><strong>اسم العميل:</strong> ${customerName}</p>
                        <p><strong>نوع الحيوان:</strong> ${petType}</p>
                        <p><strong>اسم الحيوان:</strong> ${petName}</p>
                        <p><strong>الخدمة المطلوبة:</strong> ${service}</p>
                        <p><strong>التاريخ:</strong> ${date}</p>
                        <p><strong>الوقت:</strong> ${time}</p>
                        ${notes ? `<p><strong>ملاحظات:</strong> ${notes}</p>` : ''}
                    </div>
                    <div style="background: #fef3c7; padding: 15px; border-radius: 8px; margin: 20px 0;">
                        <p style="color: #92400e; margin: 0;">⚠️ <strong>ملاحظة مهمة:</strong></p>
                        <p style="color: #92400e; margin: 5px 0;">سيتم تأكيد الحجز خلال 24 ساعة من قبل فريقنا الطبي</p>
                        <p style="color: #92400e; margin: 5px 0;">يرجى الحضور قبل الموعد بـ 15 دقيقة</p>
                    </div>
                    <div style="text-align: center; margin-top: 30px;">
                        <p style="color: #059669;">شكراً لثقتك في عيادتنا البيطرية 🐾</p>
                        <p style="color: #6b7280;">للاستفسارات: +20 123 456 7890</p>
                    </div>
                </div>
            `
        };
        
        // محاولة إرسال البريد الإلكتروني
        try {
            await transporter.sendMail(mailOptions);
            console.log('تم إرسال رسالة تأكيد الحجز');
        } catch (emailError) {
            console.log('خطأ في إرسال البريد الإلكتروني:', emailError);
            // لا نوقف العملية إذا فشل إرسال البريد
        }
        
        // إرسال رسالة تأكيد للمدير
        const adminMailOptions = {
            from: process.env.EMAIL_USER || 'noreply@vetclinic.com',
            to: process.env.ADMIN_EMAIL || 'mohammedabdelnaeim18@gmail.com',
            subject: 'حجز جديد في العيادة البيطرية',
            html: `
                <div style="font-family: 'Tajawal', Arial, sans-serif; direction: rtl; text-align: right;">
                    <h1 style="color: #dc2626;">حجز جديد! 📋</h1>
                    <div style="background: #fef2f2; padding: 20px; border-radius: 10px; margin: 20px 0;">
                        <h2 style="color: #991b1b;">تفاصيل الحجز:</h2>
                        <p><strong>اسم العميل:</strong> ${customerName}</p>
                        <p><strong>البريد الإلكتروني:</strong> ${email}</p>
                        <p><strong>رقم الهاتف:</strong> ${phone || 'غير متوفر'}</p>
                        <p><strong>نوع الحيوان:</strong> ${petType}</p>
                        <p><strong>اسم الحيوان:</strong> ${petName}</p>
                        <p><strong>الخدمة المطلوبة:</strong> ${service}</p>
                        <p><strong>التاريخ:</strong> ${date}</p>
                        <p><strong>الوقت:</strong> ${time}</p>
                        ${notes ? `<p><strong>ملاحظات:</strong> ${notes}</p>` : ''}
                    </div>
                    <p style="color: #6b7280;">تم حفظ البيانات في ملف Excel: ${fileName}</p>
                </div>
            `
        };
        
        try {
            await transporter.sendMail(adminMailOptions);
            console.log('تم إرسال إشعار للمدير');
        } catch (adminEmailError) {
            console.log('خطأ في إرسال إشعار المدير:', adminEmailError);
        }
        
        res.status(200).send({ 
            success: true, 
            message: 'تم الحجز بنجاح! سيتم إرسال رسالة تأكيد على بريدك الإلكتروني',
            fileName: fileName
        });
        
    } catch (err) {
        console.error('خطأ في معالجة الحجز:', err);
        res.status(500).send({ 
            success: false, 
            error: 'حدث خطأ أثناء معالجة الحجز. يرجى المحاولة مرة أخرى.' 
        });
    }
});

// Start server
app.listen(PORT, () => {
    console.log(`Server is running on port ${PORT}`);
    console.log(`تم تشغيل نظام الحجز مع تخزين البيانات في ملفات Excel`);
});