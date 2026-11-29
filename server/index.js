require('dotenv').config();
const express = require('express');
const cors = require('cors');
const helmet = require('helmet');
const rateLimit = require('express-rate-limit');
const mongoose = require('mongoose');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const Stripe = require('stripe');
const nodemailer = require('nodemailer');
// Decimal128 migration helpers (C2/C3). Pre-C3, the toJSON transform is a
// no-op on Number values and the pre('validate') coerce hook short-circuits
// when the schema field type is still Number. See server/lib/money.js for
// behaviour details. C3a uses Decimal directly for in-handler math; results
// cast back to Number(dec.toFixed(dp)) at the wire/storage boundary so the
// schema sees Numbers (still its declared type pre-C3b).
const { decimalToJSONTransform, coerceMoneyFields, serializeMoney, Decimal } = require('./lib/money');
// SendGrid transactional email. Preferred over SMTP when SENDGRID_API_KEY is
// set because Microsoft 365 Security Defaults block SMTP basic auth
// (535 5.7.139). Wrapped in try/catch so the app still boots if the dep
// isn't installed (matches the pattern used for optional SharePoint deps).
let sgMail;
try {
    sgMail = require('@sendgrid/mail');
    if (process.env.SENDGRID_API_KEY) sgMail.setApiKey(process.env.SENDGRID_API_KEY);
} catch (e) {
    console.log('SendGrid SDK not installed. SMTP fallback only.');
}
const crypto = require('crypto');
const path = require('path');
const fs = require('fs');

const mainchemRouter = require('./routes/admin/mainchem');
const sprayProgramsAdminRouter = require('./routes/admin/spray-programs');
const ratingsRouter = require('./routes/ratings');
const adminRatingsRouter = require('./routes/admin/ratings');
const supplierInvoicesRouter = require('./routes/admin/supplier-invoices');
const inventoryLifecycleRouter = require('./routes/admin/inventory-lifecycle');
const warehouseTrackingRouter = require('./routes/admin/warehouse-tracking');
const loansRouter = require('./routes/admin/loans');
const rejectPendingChemicalOrders = require('./middleware/rejectPendingChemicalOrders');

// File upload handling
let multer;
try {
    multer = require('multer');
} catch (e) {
    console.log('Multer not installed. File uploads disabled.');
}

// SharePoint/Excel sync dependencies (optional - only load if configured)
let Client, ClientSecretCredential, cron, XLSX;
try {
    const graphClient = require('@microsoft/microsoft-graph-client');
    const azureIdentity = require('@azure/identity');
    Client = graphClient.Client;
    ClientSecretCredential = azureIdentity.ClientSecretCredential;
    cron = require('node-cron');
    XLSX = require('xlsx');
} catch (e) {
    console.log('SharePoint sync dependencies not installed. Run npm install to enable.')
}

const app = express();

// Initialize Stripe (will be configured per-request for Connect)
const stripe = process.env.STRIPE_SECRET_KEY ? new Stripe(process.env.STRIPE_SECRET_KEY) : null;
const PORT = process.env.PORT || 3001;

// S6: JWT_SECRET must be explicitly set - no silent fallback to a known string
const JWT_SECRET = process.env.JWT_SECRET;
if (!JWT_SECRET) {
    console.error('FATAL: JWT_SECRET environment variable is required. Refusing to start.');
    process.exit(1);
}

// Email transport health check. In production we strongly prefer SendGrid
// over SMTP because Microsoft 365 Security Defaults block SMTP basic auth.
// Warns but does not fatal-exit - SMTP fallback may be intentional during
// cutover and Gmail app-password is also acceptable.
if (process.env.NODE_ENV === 'production') {
    if (!process.env.SENDGRID_API_KEY) {
        console.warn('================================================================');
        console.warn('WARN: SENDGRID_API_KEY not set in production. Email send will');
        console.warn('      fall back to SMTP/Gmail. Microsoft 365 Security Defaults');
        console.warn('      will reject SMTP basic auth (535 5.7.139). Set the key.');
        console.warn('================================================================');
    }
    if (process.env.EMAIL_TEST_MODE === 'true') {
        console.warn('================================================================');
        console.warn('WARN: EMAIL_TEST_MODE=true in production. All mail will go to');
        console.warn(`      ${process.env.EMAIL_TEST_RECIPIENT || '(EMAIL_TEST_RECIPIENT unset - sends will fail)'}`);
        console.warn('      Unset EMAIL_TEST_MODE before real customer sends.');
        console.warn('================================================================');
    }
}

// S3: helmet sets common security headers (HSTS, X-Content-Type-Options,
// X-Frame-Options, Referrer-Policy, etc). CSP disabled because this server
// returns JSON not HTML - CSP is enforced by the static frontend host.
app.use(helmet({ contentSecurityPolicy: false }));

// S5: CORS whitelist. Browser requests from any other origin are rejected.
// No-origin requests (Stripe webhooks, curl, server-to-server) are allowed.
const allowedOrigins = [
    'https://acreprofit.com',
    'https://www.acreprofit.com',
    'https://acreprofit-com.onrender.com'
];
if (process.env.NODE_ENV !== 'production') {
    allowedOrigins.push(
        'http://localhost:3000',
        'http://localhost:3001',
        'http://localhost:8080',
        'http://127.0.0.1:3000',
        'http://127.0.0.1:8080'
    );
}
app.use(cors({
    origin: (origin, cb) => {
        if (!origin) return cb(null, true);                 // non-browser / same-origin
        if (allowedOrigins.includes(origin)) return cb(null, true);
        console.warn(`CORS blocked origin: ${origin}`);
        cb(new Error('Not allowed by CORS'));
    },
    credentials: true
}));

// SendGrid event webhook needs the raw body for ECDSA signature verification
// over `timestamp + body`. Mount the raw parser path-scoped BEFORE the global
// JSON parser below so req.body arrives as a Buffer on the webhook route.
app.use('/api/webhooks/sendgrid', express.raw({ type: 'application/json', limit: '2mb' }));

// Stripe webhook: same pattern. stripe.webhooks.constructEvent() needs the
// exact raw bytes to verify the HMAC-SHA256 signature header. Path-scoped so
// the rest of the app keeps JSON parsing.
app.use('/api/webhooks/stripe', express.raw({ type: 'application/json', limit: '2mb' }));

app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ limit: '10mb', extended: true }));

// S4: rate limiters for authentication endpoints. Brute-force protection -
// applied per-IP. Webhook, order, and read routes are not limited.
const loginLimiter = rateLimit({
    windowMs: 15 * 60 * 1000,
    max: 10,                                                // 10 attempts / 15 min / IP
    message: { error: 'Too many login attempts. Please try again in 15 minutes.' },
    standardHeaders: true,
    legacyHeaders: false
});
const signupLimiter = rateLimit({
    windowMs: 60 * 60 * 1000,
    max: 5,                                                 // 5 signups / hour / IP
    message: { error: 'Too many signup attempts. Please try again in an hour.' },
    standardHeaders: true,
    legacyHeaders: false
});
const passwordResetLimiter = rateLimit({
    windowMs: 60 * 60 * 1000,
    max: 5,                                                 // 5 reset requests / hour / IP
    message: { error: 'Too many password reset attempts. Please try again in an hour.' },
    standardHeaders: true,
    legacyHeaders: false
});
const salePreorderLimiter = rateLimit({
    windowMs: 10 * 60 * 1000,
    max: 5,                                                 // 5 preorders / 10 min / IP — stops bot flood
    message: { error: 'Too many preorder submissions. Please try again shortly.' },
    standardHeaders: true,
    legacyHeaders: false
});
const repApplicationLimiter = rateLimit({
    windowMs: 60 * 60 * 1000,
    max: 3,                                                 // 3 rep-apps / hour / IP — stops spam & brute-field probing
    message: { error: 'Too many application submissions. Please try again in an hour.' },
    standardHeaders: true,
    legacyHeaders: false
});

// Generate a URL-safe random temporary password ≥12 chars. Replaces the
// previous 'Farm2026!' literal that migrated-from-admin accounts shared —
// anyone who knew that string could log in as a freshly approved user before
// they rotated. Returns {plain, salted} — callers write plain to the admin
// response/log so the admin can read it to the rep, and salted goes to the
// User doc (bcrypted on save via the user schema's pre-save hook).
function generateTempPassword() {
    const b = crypto.randomBytes(24).toString('base64');
    // Strip URL-unsafe chars + pad length so we always clear 14 chars.
    let clean = b.replace(/[+/=]/g, '');
    while (clean.length < 14) clean += crypto.randomBytes(8).toString('hex').slice(0, 2);
    return clean.slice(0, 14);
}

// MongoDB Connection
const connectDB = async () => {
    try {
        if (process.env.MONGODB_URI) {
            await mongoose.connect(process.env.MONGODB_URI);
            console.log('MongoDB connected successfully');
            // Initialize admin users
            await initializeAdmins();
            // Seed supplier User docs (JABCO/SIMS/CORBET/CPD) + normalize
            // Chemical.sourceSupplier + backfill Chemical.supplierId
            const { initializeSuppliers } = require('./seedSuppliers');
            await initializeSuppliers(User, Chemical);
            // Seed atomic sequence counters from existing records (I8)
            await initializeCounters();
            // Seed initial inventory
            await seedJabcoInventory();
            // Seed March 2026 purchase orders
            await seedMarch2026PurchaseOrders();
            // Backfill inventory from any received POs missing inventory records
            await backfillInventoryFromPOs();
            // Seed Hydrovant inventory (360 gal, paid by Kyle)
            await seedHydrovantInventory();
            // NOTE: seedPOLedgerEntries() disabled - ledger entries now managed by
            // the clean loan migration below (see "CLEAN LEDGER" section)
            // await seedPOLedgerEntries();
            // Sync product catalog with inventory records
            await syncCatalogToInventory();
        } else {
            console.log('No MongoDB URI provided, running without database');
        }
    } catch (error) {
        console.error('MongoDB connection error:', error.message);
        process.exit(1);
    }
};

// ============ MODELS ============

// User Model
const userSchema = new mongoose.Schema({
    name: { type: String, required: true },
    email: { type: String, required: true, unique: true, lowercase: true },
    password: { type: String, required: true },
    phone: String,
    address: {
        street: String,
        city: String,
        state: String,
        zip: String
    },
    role: {
        type: String,
        enum: ['customer', 'admin', 'superadmin', 'supplier', 'distributor', 'partner'],
        default: 'customer'
    },
    isActive: { type: Boolean, default: true },
    // Supplier-specific fields
    companyName: String, // For suppliers - company/business name
    bidEligible: { type: Boolean, default: true }, // Include in Price Mining bid sheets. false = direct-purchase only (e.g. Corbet/Hydrovant)
    notes: String, // Internal notes about this user (operational hints, preferences, etc.)
    supplierCode: String, // Unique code for supplier (e.g., "CPD", "AGRISTAR")
    representative: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }, // For customers - their rep
    representativeId: String, // kyle, ty, or chad - for quick lookup
    // Stripe Connect for representatives
    stripeAccountId: String, // Connected Stripe account ID
    stripeAccountStatus: { type: String, enum: ['pending', 'active', 'inactive'], default: 'pending' },
    // Stripe Customer for customers (to save payment methods)
    stripeCustomerId: String, // Stripe Customer ID for saving payment methods
    savePaymentMethod: { type: Boolean, default: false }, // User preference to save or not
    // Check payment info for representatives
    checkPayableTo: String,
    checkMailingAddress: {
        street: String,
        city: String,
        state: String,
        zip: String
    },
    farm: {
        name: String,
        acres: Number,
        state: String,
        county: String,
        address: String,
        zip: String
    },
    crops: [String],

    // ============ APPLICATOR COMPLIANCE FIELDS ============

    // Business Classification
    businessType: {
        type: String,
        enum: ['farm', 'commercial_applicator', 'dealer', 'other'],
        default: 'farm'
    },

    // Private Applicator License (for farmers buying RUPs)
    privateApplicatorLicense: {
        hasLicense: { type: Boolean, default: false },
        licenseNumber: String,
        state: String,                    // Issuing state (2-letter)
        expirationDate: Date,
        certificationCategories: [String], // e.g., ['01-Agricultural Plant', '10-Demonstration']
        licenseDocumentUrl: String,       // Uploaded license image/PDF
        verifiedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        verifiedAt: Date,
        verificationStatus: {
            type: String,
            enum: ['pending', 'verified', 'expired', 'rejected'],
            default: 'pending'
        }
    },

    // Commercial Applicator License (for commercial applicators)
    commercialApplicatorLicense: {
        hasLicense: { type: Boolean, default: false },
        licenseNumber: String,
        state: String,
        businessName: String,
        expirationDate: Date,
        certificationCategories: [String],
        licenseDocumentUrl: String,
        verifiedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        verifiedAt: Date,
        verificationStatus: {
            type: String,
            enum: ['pending', 'verified', 'expired', 'rejected'],
            default: 'pending'
        }
    },

    // Paraquat Training Certification (EPA-mandated)
    paraquatCertification: {
        completed: { type: Boolean, default: false },
        completionDate: Date,
        expirationDate: Date,            // Valid for 3 years
        certificateNumber: String,
        certificateUrl: String,          // Uploaded certificate
        verifiedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        verifiedAt: Date
    },

    // Dicamba Training Certification (annual requirement)
    dicambaCertification: {
        completed: { type: Boolean, default: false },
        completionDate: Date,
        trainingYear: Number,            // e.g., 2026 - must be current year
        trainingProvider: String,        // Who provided the training
        certificateUrl: String,
        verifiedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        verifiedAt: Date
    },

    // Compliance Agreement
    complianceAgreement: {
        agreedToTerms: { type: Boolean, default: false },
        agreementDate: Date,
        agreementVersion: String,        // Track which version they agreed to
        ipAddress: String               // Record IP for legal purposes
    },

    // RUP Purchase Eligibility (calculated field)
    canPurchaseRUP: { type: Boolean, default: false },
    rupEligibilityNotes: String,

    // S1: Force password rotation on first login after admin seeding.
    // Defaults to false so normal signups are unaffected. Set true by the
    // admin seeder (for fresh admins with random temp passwords) and by the
    // startup migration (for existing Farm2026! admins).
    mustChangePassword: { type: Boolean, default: false },

    createdAt: { type: Date, default: Date.now }
});

userSchema.pre('save', async function(next) {
    if (!this.isModified('password')) return next();
    this.password = await bcrypt.hash(this.password, 10);
    next();
});

userSchema.methods.comparePassword = async function(candidatePassword) {
    return bcrypt.compare(candidatePassword, this.password);
};

const User = mongoose.model('User', userSchema);

// Order Model
const orderSchema = new mongoose.Schema({
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    representativeId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    // Lifecycle link to the invoice this order became (see chemicalOrderSchema).
    invoiceId: { type: mongoose.Schema.Types.ObjectId, ref: 'Invoice' },
    invoicedAt: { type: Date },
    crop: { type: String, required: true },
    program: { type: String },
    acres: { type: Number, required: true },
    gpa: { type: Number, default: 10 }, // Gallons per acre
    totalWaterVolume: { type: Number }, // acres * gpa
    year: { type: Number, default: () => new Date().getFullYear() },
    notes: { type: String },

    // Order lines from calculator (enhanced structure)
    orderLines: [{
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: String,
        category: String,
        rate: Number,
        rateUnit: String,
        totalNeeded: Number,
        packageSize: Number,
        packSize: String,
        packageUnit: String,
        packagesNeeded: Number,
        onHandQuantity: Number,
        pricePerPackage: Number,
        lineTotal: Number,
        status: { type: String, enum: ['confirmed', 'needs_quote', 'error'], default: 'confirmed' },
        supplier: String,
        isAutoAdded: { type: Boolean, default: false }
    }],

    // Hydrovant auto-calculation
    hydrovant: {
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: String,
        gallonsNeeded: Number,
        packageSize: Number,
        packagesNeeded: Number,
        pricePerPackage: Number,
        lineTotal: Number,
        status: String
    },

    // Legacy chemicals array (backward compatibility)
    chemicals: [{
        name: String,
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        rate: Number,
        rateUnit: String,
        totalAmount: Number,
        totalUnit: String,
        packageSize: Number,
        packageUnit: String,
        packagesNeeded: Number,
        pricePerPackage: Number,
        totalPrice: Number,
        status: String,
        isAutoAdded: Boolean
    }],
    seeds: [{
        name: String,
        crop: String,
        rate: Number,
        rateUnit: String, // 'seeds/acre' or 'lbs/acre'
        totalAmount: Number,
        bagsNeeded: Number,
        seedsPerBag: Number,
        pricePerBag: Number,
        totalPrice: Number
    }],
    pivotBio: [{
        product: String,
        acres: Number,
        rate: Number,
        totalAmount: Number,
        pricePerUnit: Number,
        totalPrice: Number
    }],
    additionalProducts: {
        hydrovant: { type: Number, default: 0 },
        multiseal: { type: Number, default: 0 },
        pump: { type: Number, default: 0 }
    },
    totalCost: Number,
    costPerAcre: Number,
    // Commission tracking (3-tier pricing)
    repCommission: { type: Number, default: 0 }, // Amount going to rep (sellPrice - adminPrice)
    adminRevenue: { type: Number, default: 0 }, // Acre Profit revenue (adminPrice - costPrice)
    totalCost_cost: { type: Number }, // Total at cost tier
    totalCost_admin: { type: Number }, // Total at admin tier
    // Payment information
    paymentMethod: {
        type: String,
        enum: ['stripe_ach', 'check', 'pending'],
        default: 'pending'
    },
    paymentStatus: {
        type: String,
        enum: ['pending', 'processing', 'paid', 'failed', 'refunded'],
        default: 'pending'
    },
    stripePaymentIntentId: String,
    stripeCheckoutUrl: String, // Persisted so idempotent repeat-submits return the same Stripe URL
    checkNumber: String,
    checkReceivedDate: Date,
    paidAt: Date,

    // Order status
    status: {
        type: String,
        enum: ['draft', 'submitted', 'confirmed', 'ordered', 'shipped', 'delivered', 'archived', 'cancelled', 'quote_pending', 'quote_sent', 'payment_pending', 'payment_secured'],
        default: 'draft'
    },
    orderStatus: {
        type: String,
        enum: ['pending_quote', 'ready_for_checkout', 'confirmed', 'paid'],
        default: 'pending_quote'
    },

    // Calculator-specific fields
    valorWarning: { type: Boolean, default: false },
    totalConfirmedPrice: { type: Number, default: 0 },

    // Timestamps
    submittedAt: Date,
    quotedAt: Date, // When admin responded to quote request
    quotedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    quoteResponse: String, // Admin's quote notes

    // Idempotency key (scoped per-user via compound index below).
    // Prevents duplicate orders from double-submits, network retries, or
    // back-button resubmits. Client generates one UUID per cart; server
    // returns the existing order on repeat submit instead of creating a new one.
    idempotencyKey: { type: String, sparse: true },

    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

// Scoped uniqueness: same idempotencyKey can exist across different users
// (avoids cross-user UUID collision being a submit-blocker), but a given
// user cannot have two orders with the same key.
orderSchema.index({ userId: 1, idempotencyKey: 1 }, { unique: true, sparse: true });

const ORDER_MONEY_PATHS = {
    'orderLines.pricePerPackage': 4,
    'orderLines.lineTotal': 2,
    'hydrovant.pricePerPackage': 4,
    'hydrovant.lineTotal': 2,
    'chemicals.pricePerPackage': 4,
    'chemicals.totalPrice': 2,
    'seeds.pricePerBag': 4,
    'seeds.totalPrice': 2,
    'pivotBio.pricePerUnit': 4,
    'pivotBio.totalPrice': 2,
    'additionalProducts.hydrovant': 2,
    'additionalProducts.multiseal': 2,
    'additionalProducts.pump': 2,
    'totalCost': 2,
    'costPerAcre': 4,
    'repCommission': 2,
    'adminRevenue': 2,
    'totalCost_cost': 2,
    'totalCost_admin': 2,
    'totalConfirmedPrice': 2,
};
orderSchema.set('toJSON', { transform: decimalToJSONTransform });
orderSchema.pre('validate', function (next) { coerceMoneyFields(this, ORDER_MONEY_PATHS); next(); });

const Order = mongoose.model('Order', orderSchema);

// Rep Application Model
const repApplicationSchema = new mongoose.Schema({
    firstName: { type: String, required: true },
    lastName: { type: String, required: true },
    email: { type: String, required: true },
    phone: { type: String, required: true },
    city: { type: String, required: true },
    state: { type: String, required: true },
    farming: { type: String, required: true },
    acres: Number,
    experience: { type: String, required: true },
    network: String,
    why: { type: String, required: true },
    status: {
        type: String,
        enum: ['pending', 'approved', 'rejected'],
        default: 'pending'
    },
    createdAt: { type: Date, default: Date.now }
});

const RepApplication = mongoose.model('RepApplication', repApplicationSchema);

// Rep Commission Tracking Model
const repCommissionSchema = new mongoose.Schema({
    repId: { type: String, required: true }, // 'kyle', 'ty', 'chad' or ObjectId for user-reps
    repName: String,
    // Running totals
    totalCommissionEarned: { type: Number, default: 0 },
    totalCommissionPaid: { type: Number, default: 0 },
    commissionBalance: { type: Number, default: 0 }, // Earned - Paid
    // Commission history
    history: [{
        orderId: mongoose.Schema.Types.ObjectId,
        customerId: mongoose.Schema.Types.ObjectId,
        customerName: String,
        orderTotal: Number, // Retail total
        commissionAmount: Number,
        status: { type: String, enum: ['pending', 'paid'], default: 'pending' },
        date: { type: Date, default: Date.now },
        paidDate: Date
    }],
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

const REP_COMMISSION_MONEY_PATHS = {
    'totalCommissionEarned': 2,
    'totalCommissionPaid': 2,
    'commissionBalance': 2,
    'history.orderTotal': 2,
    'history.commissionAmount': 2,
};
repCommissionSchema.set('toJSON', { transform: decimalToJSONTransform });
repCommissionSchema.pre('validate', function (next) { coerceMoneyFields(this, REP_COMMISSION_MONEY_PATHS); next(); });

const RepCommission = mongoose.model('RepCommission', repCommissionSchema);

// Chemical catalog model — extracted to server/models/Chemical.js. The merged
// schema unions the legacy pricing/compliance fields with the AI-first MAINCHEM
// fields (status, tradeName, activeIngredients class/lbPerGal, etc.). Required
// constraints on costPrice/sellPrice relaxed — pricing gate is now the
// rejectPendingChemicalOrders middleware keyed on status !== 'approved'.
const Chemical = require('./models/Chemical');

// ============================================================================
// Sale-aware commission math
// ============================================================================
// Normal retail:
//   rep commission per line = marginDollars × qty           (sellPrice - adminPrice)
//   admin revenue per line  = adminMarginDollars × qty      (adminPrice - costPrice)
//
// Flash sale (Kyle's policy, 2026-11-11): when an item sells BELOW retail,
// the discount is split 50/50 between the rep and the house. The rep gives
// up half the discount, the house gives up the other half. Neither side can
// go below zero — if the normal margin was already thin, the full margin
// is kept at zero rather than inverted.
//
// Example: retail $16, adminPrice $14.50, marginDollars $1.50, adminMarginDollars $1.25
//   Sold at $15.20 (5% off):  discount = $0.80, half = $0.40
//     rep line = ($1.50 - $0.40) × qty = $1.10 × qty
//     admin line = ($1.25 - $0.40) × qty = $0.85 × qty
//
// Called from every Order commission site. actualUnitPrice can come from
// normalizedChemicals[].pricePerUnit (create path) or order.chemicals[].
// pricePerPackage (update path) — either is fine; if missing/zero we treat
// the line as full retail (no split).
function computeSaleAwareLineCommission(pricing, qty, actualUnitPrice) {
    const marginD = Number(pricing.marginDollars) || 0;
    const adminMarginD = Number(pricing.adminMarginDollars) || 0;
    const retail = Number(pricing.sellPrice) || 0;
    const unit = Number(actualUnitPrice) || 0;
    const q = Number(qty) || 0;
    // No retail set, or unit price missing/at-or-above retail → normal math
    if (!retail || !unit || unit >= retail) {
        return {
            repCommissionLine: marginD * q,
            adminRevenueLine: adminMarginD * q,
            saleSplitApplied: false
        };
    }
    // Sold below retail — split the discount 50/50, clamped at zero.
    const discount = retail - unit;
    const halfDiscount = discount / 2;
    const repLine = Math.max(0, marginD - halfDiscount) * q;
    const adminLine = Math.max(0, adminMarginD - halfDiscount) * q;
    return {
        repCommissionLine: Math.round(repLine * 100) / 100,
        adminRevenueLine: Math.round(adminLine * 100) / 100,
        saleSplitApplied: true,
        discountPerUnit: discount
    };
}

// Chemical Price History Model (for tracking price changes over time)
const chemicalPriceHistorySchema = new mongoose.Schema({
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical', required: true },
    productName: String,
    sourceSupplier: String,
    packSize: String,
    unit: String,
    costPrice: { type: Number },
    sellPrice: { type: Number },
    priceDate: { type: Date, default: Date.now },
    priceVersion: String,
    changedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now }
});

const CHEMICAL_PRICE_HISTORY_MONEY_PATHS = {
    'costPrice': 4,
    'sellPrice': 4,
};
chemicalPriceHistorySchema.set('toJSON', { transform: decimalToJSONTransform });
chemicalPriceHistorySchema.pre('validate', function (next) { coerceMoneyFields(this, CHEMICAL_PRICE_HISTORY_MONEY_PATHS); next(); });

const ChemicalPriceHistory = mongoose.model('ChemicalPriceHistory', chemicalPriceHistorySchema);

// ============ AUDIT LOG MODEL ============
// Immutable record of sensitive actions: impersonation, price changes, role changes, etc.
const auditLogSchema = new mongoose.Schema({
    action: {
        type: String,
        required: true,
        enum: [
            'impersonation_start',
            'impersonation_end',
            'order_placed_as_customer',
            'price_change',
            'margin_change',
            'ledger_entry_edit',
            'password_reset',
            'force_password_change',
            'role_change',
            'customer_created',
            'cash_deposit',
            'check_written',
            'inventory_adjustment',
            'rup_block',
            'license_change',
            'login_failure',
            'supplier_delete',
            'invoice_delete',
            'invoice_voided',
            'credit_note_issued',
            'credit_note_refund_completed',
            'credit_note_refund_failed',
            'bid_sheet_sent',
            'llc_info_change',
            'llc_document_upload',
            'llc_document_change'
        ]
    },
    performedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    performedByName: String,
    performedByRole: String,
    targetUser: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    targetUserName: String,
    entityType: String,
    entityId: mongoose.Schema.Types.ObjectId,
    entityRef: String,
    before: mongoose.Schema.Types.Mixed,
    after: mongoose.Schema.Types.Mixed,
    amount: Number,
    reason: String,
    ipAddress: String,
    userAgent: String,
    createdAt: { type: Date, default: Date.now, immutable: true }
});
auditLogSchema.index({ performedBy: 1, createdAt: -1 });
auditLogSchema.index({ action: 1, createdAt: -1 });
auditLogSchema.index({ targetUser: 1, createdAt: -1 });
auditLogSchema.index({ entityType: 1, entityId: 1 });

// Enforce createdAt immutability (per Grok Round 3 hardening)
auditLogSchema.pre('save', function(next) {
    if (!this.isNew && this.isModified('createdAt')) {
        return next(new Error('AuditLog.createdAt is immutable'));
    }
    next();
});
// Block updates that would mutate an audit entry
auditLogSchema.pre('findOneAndUpdate', function(next) {
    const update = this.getUpdate() || {};
    if (update.createdAt || (update.$set && update.$set.createdAt)) {
        return next(new Error('AuditLog.createdAt is immutable'));
    }
    next();
});

const AUDIT_LOG_MONEY_PATHS = {
    'amount': 2,
};
auditLogSchema.set('toJSON', { transform: decimalToJSONTransform });
auditLogSchema.pre('validate', function (next) { coerceMoneyFields(this, AUDIT_LOG_MONEY_PATHS); next(); });

const AuditLog = mongoose.model('AuditLog', auditLogSchema);

// ============ RUP COMPLIANCE VALIDATOR ============
// Validates that a customer has the required licenses/certifications
// to purchase any restricted-use pesticide in their order.
// Returns { ok: true } if all clear, or { ok: false, errors: [...] } if blocked.
async function validateRupCompliance({ customer, items, allChemicals }) {
    const errors = [];
    const now = new Date();

    // Helper: does the customer have a valid applicator license?
    const hasValidApplicatorLicense = () => {
        const priv = customer?.privateApplicatorLicense;
        const comm = customer?.commercialApplicatorLicense;

        const validPriv = priv?.hasLicense
            && priv?.verificationStatus === 'verified'
            && priv?.expirationDate
            && new Date(priv.expirationDate) > now;

        const validComm = comm?.hasLicense
            && comm?.verificationStatus === 'verified'
            && comm?.expirationDate
            && new Date(comm.expirationDate) > now;

        return validPriv || validComm;
    };

    const licenseExpDate = () => {
        const priv = customer?.privateApplicatorLicense;
        const comm = customer?.commercialApplicatorLicense;
        if (priv?.hasLicense && priv?.expirationDate) return new Date(priv.expirationDate);
        if (comm?.hasLicense && comm?.expirationDate) return new Date(comm.expirationDate);
        return null;
    };

    const hasValidParaquatCert = () => {
        const cert = customer?.paraquatCertification;
        return cert?.completed && cert?.expirationDate && new Date(cert.expirationDate) > now;
    };

    const hasValidDicambaCert = () => {
        const cert = customer?.dicambaCertification;
        return cert?.completed && cert?.expirationDate && new Date(cert.expirationDate) > now;
    };

    for (const item of items) {
        const productName = item.productName || item.name;
        if (!productName) continue;

        const chemical = allChemicals.find(c =>
            c.productName === productName ||
            c.productName?.toLowerCase() === productName.toLowerCase()
        );
        if (!chemical) continue;
        if (!chemical.isRestrictedUse) continue;

        // Restricted-use pesticide - need at minimum a valid applicator license
        if (!hasValidApplicatorLicense()) {
            const exp = licenseExpDate();
            if (exp && exp <= now) {
                errors.push({
                    product: productName,
                    reason: `${productName} is a Restricted Use Pesticide. Your applicator license expired on ${exp.toLocaleDateString()}. Please renew before ordering.`
                });
            } else {
                errors.push({
                    product: productName,
                    reason: `${productName} is a Restricted Use Pesticide. A verified Private or Commercial Applicator License is required. Upload yours at /compliance.html or contact your rep.`
                });
            }
            continue;
        }

        // Product-specific certifications
        const required = chemical.requiredCertifications || [];
        if (required.includes('paraquat_training') && !hasValidParaquatCert()) {
            errors.push({
                product: productName,
                reason: `${productName} contains Paraquat. EPA-mandated Paraquat Training certification (valid for 3 years) is required. Upload yours at /compliance.html.`
            });
        }
        if (required.includes('dicamba_training') && !hasValidDicambaCert()) {
            errors.push({
                product: productName,
                reason: `${productName} contains Dicamba. Annual Dicamba training certification is required. Upload yours at /compliance.html.`
            });
        }
    }

    return errors.length === 0 ? { ok: true } : { ok: false, errors };
}

// Helper: non-blocking audit log writes (failures logged but don't break the audited action)
async function logAudit({ action, req, targetUser, targetUserName, entityType, entityId, entityRef, before, after, amount, reason }) {
    try {
        await AuditLog.create({
            action,
            performedBy: req?.user?._id,
            performedByName: req?.user?.name,
            performedByRole: req?.user?.role,
            targetUser,
            targetUserName,
            entityType,
            entityId,
            entityRef,
            before,
            after,
            amount,
            reason,
            ipAddress: req?.ip || req?.headers?.['x-forwarded-for'],
            userAgent: req?.headers?.['user-agent']
        });
    } catch (e) {
        console.error('Audit log failed (non-blocking):', e.message);
    }
}

// ============ DISTRIBUTOR PRICING MODEL ============
// Allows each distributor to set their own retail prices
// Distributors cannot see wholesale/cost prices - only their retail price
const distributorPricingSchema = new mongoose.Schema({
    distributorId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical', required: true },

    // The retail price this distributor charges their customers
    retailPrice: { type: Number, required: true },

    // Optional markup percentage (for reference)
    markupPercent: { type: Number },

    // Whether this product is available from this distributor
    isAvailable: { type: Boolean, default: true },

    // Notes
    notes: String,

    updatedAt: { type: Date, default: Date.now },
    updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
});

distributorPricingSchema.index({ distributorId: 1, chemicalId: 1 }, { unique: true });
distributorPricingSchema.index({ distributorId: 1 });
distributorPricingSchema.index({ chemicalId: 1 });

const DISTRIBUTOR_PRICING_MONEY_PATHS = {
    'retailPrice': 4,
};
distributorPricingSchema.set('toJSON', { transform: decimalToJSONTransform });
distributorPricingSchema.pre('validate', function (next) { coerceMoneyFields(this, DISTRIBUTOR_PRICING_MONEY_PATHS); next(); });

const DistributorPricing = mongoose.model('DistributorPricing', distributorPricingSchema);

// ============ CHEMICAL QUOTE MODEL ============
// For comparing prices from different suppliers for the same product
// Allows tracking quotes over time to find best deals
const chemicalQuoteSchema = new mongoose.Schema({
    // Product identification (normalized name for comparison)
    productName: { type: String, required: true }, // Generic/common name: "Dicamba DMA", "Atrazine 4-L"
    brandName: String, // Brand-specific name if different

    // Supplier info
    supplier: { type: String, required: true }, // "Sims", "CPD", "Agri-Star", etc.
    supplierId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },

    // Packaging
    packSize: { type: String, required: true }, // "265 gal", "2.5 gal", "16 oz"
    unit: { type: String, required: true }, // "gal", "oz", "lb"
    unitsPerPack: Number, // Total units in the pack

    // Pricing
    pricePerUnit: { type: Number, required: true }, // Price per gallon/oz/lb
    packPrice: Number, // Full pack price (calculated)

    // Volume discounts / special pricing
    volumeDiscount: {
        minQuantity: Number, // e.g., "10 totes"
        discountedPrice: Number, // e.g., "$12.75/gal for 10+ totes"
        notes: String // "for only 10 totes and no other product"
    },

    // Quote metadata
    quoteDate: { type: Date, default: Date.now },
    expirationDate: Date, // When quote expires
    quoteReference: String, // Quote number or reference from supplier

    // Status
    isActive: { type: Boolean, default: true },
    isPurchased: { type: Boolean, default: false }, // Did we buy at this price?
    purchaseDate: Date,
    purchaseOrderId: { type: mongoose.Schema.Types.ObjectId, ref: 'PurchaseOrder' },

    // Notes
    notes: String, // "same as Anthem Maxx - no longer making the Maxx"

    // Audit
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

// Indexes for quick lookups and comparisons
chemicalQuoteSchema.index({ productName: 1 });
chemicalQuoteSchema.index({ supplier: 1 });
chemicalQuoteSchema.index({ productName: 1, supplier: 1 });
chemicalQuoteSchema.index({ quoteDate: -1 });
chemicalQuoteSchema.index({ pricePerUnit: 1 });
chemicalQuoteSchema.index({ isActive: 1, productName: 1, pricePerUnit: 1 }); // For finding best active price

// Virtual to calculate savings vs other quotes
chemicalQuoteSchema.virtual('packPriceCalculated').get(function() {
    if (this.pricePerUnit && this.unitsPerPack) {
        return Math.round(this.pricePerUnit * this.unitsPerPack * 100) / 100;
    }
    return this.packPrice;
});

const CHEMICAL_QUOTE_MONEY_PATHS = {
    'pricePerUnit': 4,
    'packPrice': 4,
    'volumeDiscount.discountedPrice': 4,
};
chemicalQuoteSchema.set('toJSON', { transform: decimalToJSONTransform });
chemicalQuoteSchema.pre('validate', function (next) { coerceMoneyFields(this, CHEMICAL_QUOTE_MONEY_PATHS); next(); });

const ChemicalQuote = mongoose.model('ChemicalQuote', chemicalQuoteSchema);

// ============ RUP SALE RECORD MODEL ============
// Required by EPA/state law to maintain records of all Restricted Use Pesticide sales
// Must be kept for minimum 2 years (recommend 3 years)
const rupSaleRecordSchema = new mongoose.Schema({
    // Transaction Info
    saleDate: { type: Date, required: true, default: Date.now },
    orderNumber: String, // Reference to the order
    orderId: { type: mongoose.Schema.Types.ObjectId, ref: 'ChemicalOrder' },

    // Seller Info (Acre Profit / Rep)
    sellerId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    sellerName: String,
    dealerLicenseNumber: String,      // Your pesticide dealer license
    dealerLicenseState: String,

    // Purchaser Info (Customer)
    purchaserId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    purchaserName: { type: String, required: true },
    purchaserAddress: {
        street: String,
        city: String,
        state: String,
        zip: String
    },
    purchaserPhone: String,
    purchaserEmail: String,

    // Applicator License Info (REQUIRED for RUP sales)
    applicatorLicenseType: {
        type: String,
        enum: ['private', 'commercial'],
        required: true
    },
    applicatorLicenseNumber: { type: String, required: true },
    applicatorLicenseState: { type: String, required: true },
    applicatorLicenseExpiration: Date,
    applicatorCertificationCategories: [String],

    // License Verification
    licenseVerificationMethod: {
        type: String,
        enum: ['document_on_file', 'online_verification', 'phone_verification', 'in_person'],
        required: true
    },
    licenseVerifiedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    licenseVerifiedAt: Date,
    licenseDocumentUrl: String,       // Copy of license on file

    // Product Info
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
    productName: { type: String, required: true },
    epaRegistrationNumber: { type: String, required: true },
    activeIngredient: String,
    signalWord: String,

    // Quantity
    quantity: { type: Number, required: true },
    unit: String,
    packSize: String,
    totalAmount: Number,              // Total dollar amount

    // Additional Certifications (if required)
    paraquatCertRequired: { type: Boolean, default: false },
    paraquatCertVerified: { type: Boolean, default: false },
    paraquatCertNumber: String,
    paraquatCertDate: Date,

    dicambaCertRequired: { type: Boolean, default: false },
    dicambaCertVerified: { type: Boolean, default: false },
    dicambaCertYear: Number,

    // Buyer Acknowledgement
    buyerAcknowledgement: {
        acknowledged: { type: Boolean, default: false },
        acknowledgedAt: Date,
        ipAddress: String,
        statement: { type: String, default: 'I certify that I am a licensed applicator and will use this product in accordance with the label.' }
    },

    // Compliance Notes
    notes: String,

    // Record Status
    status: {
        type: String,
        enum: ['completed', 'pending_verification', 'cancelled', 'flagged'],
        default: 'completed'
    },

    // Audit Trail
    createdAt: { type: Date, default: Date.now },
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    updatedAt: { type: Date, default: Date.now },
    updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
});

// Indexes for compliance reporting
rupSaleRecordSchema.index({ saleDate: -1 });
rupSaleRecordSchema.index({ purchaserId: 1 });
rupSaleRecordSchema.index({ epaRegistrationNumber: 1 });
rupSaleRecordSchema.index({ applicatorLicenseNumber: 1 });
rupSaleRecordSchema.index({ status: 1 });

const RUP_SALE_RECORD_MONEY_PATHS = {
    'totalAmount': 2,
};
rupSaleRecordSchema.set('toJSON', { transform: decimalToJSONTransform });
rupSaleRecordSchema.pre('validate', function (next) { coerceMoneyFields(this, RUP_SALE_RECORD_MONEY_PATHS); next(); });

const RupSaleRecord = mongoose.model('RupSaleRecord', rupSaleRecordSchema);

// ============ COMPANY SETTINGS MODEL ============
// Stores business settings, licenses, and credentials
// Confidential fields are only accessible to superadmin
const companySettingsSchema = new mongoose.Schema({
    // Company Info (public)
    companyName: { type: String, default: 'AcreProfit, LLC' },
    companyAddress: {
        street: String,
        city: String,
        state: String,
        zip: String
    },
    companyPhone: String,
    companyEmail: String,

    // Colorado Pesticide Dealer License (public fields)
    pesticideDealerLicense: {
        licenseNumber: { type: String }, // CO Dealer ID: 90575
        state: { type: String, default: 'CO' },
        issuedDate: Date,
        expirationDate: Date, // December 31 of current year
        status: {
            type: String,
            enum: ['active', 'expired', 'pending', 'suspended'],
            default: 'active'
        },
        // Show on invoices and to distributors
        displayOnInvoices: { type: Boolean, default: true },
        displayToDistributors: { type: Boolean, default: true }
    },

    // Confidential License Details (superadmin only)
    confidentialLicenseInfo: {
        agLicenseId: String,  // AgLicense ID: 0050BD
        pin: String,         // Pin: 110081
        portalUrl: String,   // https://www.ag.state.co.us/elicense/SecurityLogin.aspx
        portalUsername: String,
        notes: String        // Any admin notes
    },

    // Reminders
    reminders: [{
        title: String,
        description: String,
        dueDate: Date,
        reminderType: {
            type: String,
            enum: ['license_renewal', 'compliance', 'payment', 'other'],
            default: 'other'
        },
        status: {
            type: String,
            enum: ['pending', 'completed', 'dismissed'],
            default: 'pending'
        },
        createdAt: { type: Date, default: Date.now },
        completedAt: Date,
        completedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
    }],

    // LLC entity record (superadmin only). Read/written ONLY through
    // /api/admin/llc-info*, never through the generic company-settings PUT.
    // No values are hardcoded in source - this repo is public.
    llcInfo: {
        legalName: String,
        entityType: String,
        stateOfFormation: String,
        sosId: String,
        formationDate: Date,
        sosStatus: String,              // e.g. "Good Standing"
        periodicReportMonth: String,    // CO SOS periodic report due month
        ein: String,                    // confidential
        principalOffice: { street: String, city: String, state: String, zip: String },
        mailingAddress: { street: String, city: String, state: String, zip: String },
        registeredAgent: { name: String, street: String, city: String, state: String, zip: String },
        managementStructure: { type: String, enum: ['', 'member-managed', 'manager-managed'], default: '' },
        taxClassification: { type: String, enum: ['', 'disregarded-entity', 'partnership', 's-corp', 'c-corp'], default: '' },
        fiscalYearEnd: String,
        members: [{
            name: { type: String, required: true },
            ownershipPercent: { type: Number, min: 0, max: 100 },
            role: String,
            address: String,
            admittedDate: Date,
            status: { type: String, enum: ['active', 'pending', 'former'], default: 'active' }
        }],
        notes: String
    },

    // LLC formation/governance documents (superadmin only). Files live on
    // disk in llcDocumentsPath; never hard-deleted - archive instead.
    llcDocuments: [{
        title: { type: String, required: true },
        docType: {
            type: String,
            enum: ['articles_of_organization', 'operating_agreement', 'amendment', 'statement_of_change',
                   'periodic_report', 'ein_letter', 'certificate_of_good_standing', 'membership_assignment', 'other'],
            default: 'other'
        },
        status: { type: String, enum: ['draft', 'executed', 'filed'], default: 'filed' },
        effectiveDate: Date,
        fileName: String,
        storedName: String,
        fileType: String,
        fileSize: Number,
        notes: String,
        archived: { type: Boolean, default: false },
        uploadedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        uploadedAt: { type: Date, default: Date.now }
    }],

    updatedAt: { type: Date, default: Date.now },
    updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
});

const CompanySettings = mongoose.model('CompanySettings', companySettingsSchema);

// Chemical Order Model
const chemicalOrderSchema = new mongoose.Schema({
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    representativeId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },

    // Order details
    orderNumber: { type: String, unique: true },
    // Lifecycle link: the invoice this order was turned into (the "sale"). Its
    // presence means the order has been invoiced (cart -> sale). Bidirectional
    // with invoice.orderId; set when an invoice is generated from this order.
    invoiceId: { type: mongoose.Schema.Types.ObjectId, ref: 'Invoice' },
    invoicedAt: { type: Date },
    orderType: { type: String, enum: ['direct', 'program', 'custom'], default: 'direct' },

    // Items ordered
    items: [{
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: String,
        packSize: String,
        unit: String,
        quantity: Number, // Number of packs
        unitPrice: Number, // Price per unit at time of order
        totalPrice: Number,
        timing: String, // Delivery timing (early-spring, pre-plant, etc.)
        isCustom: { type: Boolean, default: false },
        // For program orders
        acres: Number,
        rate: Number,
        rateUnit: String,
        calculatedAmount: Number, // Total amount needed before rounding to packs

        // Inventory allocation - which batch(es) this item will be fulfilled from
        batchAllocations: [{
            batchId: { type: mongoose.Schema.Types.ObjectId, ref: 'InventoryBatch' },
            poNumber: String,
            lotNumber: String,
            quantityFromBatch: Number,
            allocatedAt: { type: Date, default: Date.now }
        }],
        // Inventory fulfillment status for this line item
        inventoryStatus: {
            type: String,
            enum: ['pending_allocation', 'allocated', 'picked', 'delivered', 'backordered'],
            default: 'pending_allocation'
        }
    }],

    // Program reference (if ordering from a program)
    programId: { type: mongoose.Schema.Types.ObjectId, ref: 'SprayProgram' },
    programName: String,
    totalAcres: Number,

    // Totals
    subtotal: Number,
    discount: { type: Number, default: 0 },
    discountReason: String,
    marginAdjustment: { type: Number, default: 0 },       // Per-unit margin adjustment ($ off or on)
    marginAdjustmentReason: String,                        // Why distributor adjusted margin
    marginAdjustedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }, // Who approved it
    freight: { type: Number, default: 0 },                 // Delivery/freight charge
    deliveryOption: { type: String, enum: ['pickup', 'delivery'], default: 'pickup' },
    deliveryAddress: String,
    processingFee: { type: Number, default: 0 },
    total: Number,

    // Pickup & Year
    pickupLocation: String,
    year: Number,

    // Contact info (for checkout)
    contactInfo: {
        name: String,
        email: String,
        phone: String,
        farm: String
    },

    // Status tracking
    status: {
        type: String,
        enum: ['draft', 'submitted', 'confirmed', 'ordered_from_supplier', 'received', 'ready_for_pickup', 'delivered', 'cancelled', 'archived', 'payment_pending', 'payment_secured'],
        default: 'draft'
    },

    // Payment
    paymentStatus: { type: String, enum: ['pending', 'processing', 'paid', 'partial', 'failed'], default: 'pending' },
    paymentMethod: { type: String, enum: ['ach', 'check', 'card', 'stripe_ach'], default: 'check' },

    // Payment verification (distributor confirms payment received before release)
    paymentVerified: { type: Boolean, default: false },
    paymentVerifiedAt: Date,
    paymentVerifiedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    paymentVerificationNotes: String,

    // Overall inventory status for the order
    inventoryStatus: {
        type: String,
        enum: ['pending_allocation', 'partially_allocated', 'fully_allocated', 'picked', 'delivered'],
        default: 'pending_allocation'
    },
    inventoryAllocatedAt: Date,
    inventoryPickedAt: Date,
    pickedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },

    // Dates
    submittedAt: Date,
    confirmedAt: Date,
    orderedFromSupplierAt: Date,
    receivedAt: Date,
    deliveredAt: Date,

    // Spray application parameters (from Build a Recipe).
    // tankSize + totalCarrierGallons replaced nozzle* on the INPUT form
    // (2026-04-19); nozzle* kept here so historical orders still hydrate.
    sprayParams: {
        gallonsPerAcre: Number,
        tankSize: Number,             // gal — sprayer tank capacity, drives load count
        totalCarrierGallons: Number,  // gal — total water for the job, drives Hydrovant 0.1% v/v
        nozzlePressure: Number,       // PSI — legacy, pre-2026-04-19
        nozzleType: String,           // legacy, pre-2026-04-19 (e.g., AIXR, TTI, XR)
        crop: String,
        acres: Number
    },

    // Notes
    customerNotes: String,
    internalNotes: String,

    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

// ============ ATOMIC SEQUENCE COUNTER (I8) ============
// Single Counter collection, one doc per (kind-year) sequence. nextSequence()
// uses findOneAndUpdate/$inc/upsert which is atomic under MongoDB, so two
// concurrent saves can never produce the same number. Replaces the old
// countDocuments()+1 pattern that was race-prone under concurrent order
// creation.

const counterSchema = new mongoose.Schema({
    _id: { type: String, required: true },  // e.g. 'chemicalOrder-2026'
    seq: { type: Number, default: 0 }
});
const Counter = mongoose.model('Counter', counterSchema);

async function nextSequence(name) {
    const result = await Counter.findOneAndUpdate(
        { _id: name },
        { $inc: { seq: 1 } },
        { new: true, upsert: true }
    );
    return result.seq;
}

// Seed counters from existing records. $setOnInsert means this is a no-op on
// redeploy - never stomps a live counter. Safe to run every startup.
// Parses the max numeric suffix from existing XXX-YYYY-NNNNN numbers so the
// first atomic increment after deploy returns a unique next number.
async function initializeCounters() {
    try {
        const year = new Date().getFullYear();

        const seedOne = async (counterName, Model, field, prefix) => {
            const escPrefix = prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
            const last = await Model.findOne({ [field]: { $regex: `^${escPrefix}` } })
                .sort({ [field]: -1 })
                .select(field)
                .lean();
            let seed = 0;
            if (last && last[field]) {
                const parts = last[field].split('-');
                const n = parseInt(parts[parts.length - 1], 10);
                if (!isNaN(n)) seed = n;
            }
            const result = await Counter.findOneAndUpdate(
                { _id: counterName },
                { $setOnInsert: { seq: seed } },
                { upsert: true, new: true }
            );
            console.log(`Counter ${counterName}: seq=${result.seq} (seeded from max=${seed})`);
        };

        await seedOne(`chemicalOrder-${year}`, mongoose.model('ChemicalOrder'), 'orderNumber', `CO-${year}-`);
        await seedOne(`invoice-${year}`, mongoose.model('Invoice'), 'invoiceNumber', `INV-${year}-`);
        await seedOne(`creditNote-${year}`, mongoose.model('CreditNote'), 'creditNoteNumber', `CN-${year}-`);
        await seedOne(`quoteRequest-${year}`, mongoose.model('QuoteRequest'), 'quoteNumber', `QR-${year}-`);
        await seedOne(`supplierBidSheet-${year}`, mongoose.model('SupplierBidSheet'), 'bidNumber', `BID-${year}-`);
    } catch (err) {
        console.error('initializeCounters error:', err.message);
    }
}

// Auto-generate order number
chemicalOrderSchema.pre('save', async function(next) {
    if (!this.orderNumber) {
        const year = new Date().getFullYear();
        const seq = await nextSequence(`chemicalOrder-${year}`);
        this.orderNumber = `CO-${year}-${String(seq).padStart(5, '0')}`;
    }
    next();
});

const CHEMICAL_ORDER_MONEY_PATHS = {
    'items.unitPrice': 4,
    'items.totalPrice': 2,
    'subtotal': 2,
    'discount': 2,
    'marginAdjustment': 4,
    'freight': 2,
    'processingFee': 2,
    'total': 2,
};
chemicalOrderSchema.set('toJSON', { transform: decimalToJSONTransform });
chemicalOrderSchema.pre('validate', function (next) { coerceMoneyFields(this, CHEMICAL_ORDER_MONEY_PATHS); next(); });

const ChemicalOrder = mongoose.model('ChemicalOrder', chemicalOrderSchema);

// Ledger Entry Model (Who Owes Who tracking)
const ledgerEntrySchema = new mongoose.Schema({
    representativeId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    date: { type: Date, default: Date.now },
    description: { type: String, required: true },
    amount: { type: Number, required: true }, // Always positive
    // debit = rep owes Acre Profit more, credit = rep's debt decreases
    type: { type: String, enum: ['debit', 'credit'], required: true },
    category: {
        type: String,
        enum: ['order', 'payment', 'supplier_payment', 'commission', 'adjustment', 'refund', 'cash_deposit', 'admin_withdrawal'],
        default: 'adjustment'
    },
    referenceType: { type: String, enum: ['ChemicalOrder', 'Order', 'PurchaseOrder', 'Manual'], default: 'Manual' },
    referenceId: { type: mongoose.Schema.Types.ObjectId },
    // Positive = rep owes Acre Profit, Negative = Acre Profit owes rep
    runningBalance: { type: Number, default: 0 },
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    notes: String,
    createdAt: { type: Date, default: Date.now }
});

ledgerEntrySchema.index({ representativeId: 1, date: -1 });
ledgerEntrySchema.index({ referenceType: 1, referenceId: 1 });

const LEDGER_ENTRY_MONEY_PATHS = {
    'amount': 2,
    'runningBalance': 2,
};
ledgerEntrySchema.set('toJSON', { transform: decimalToJSONTransform });
ledgerEntrySchema.pre('validate', function (next) { coerceMoneyFields(this, LEDGER_ENTRY_MONEY_PATHS); next(); });

const LedgerEntry = mongoose.model('LedgerEntry', ledgerEntrySchema);

// Helper: Create a ledger entry and compute running balance
async function createLedgerEntry({ representativeId, description, amount, type, category, referenceType, referenceId, createdBy, notes, session }) {
    const query = LedgerEntry.findOne({ representativeId }).sort({ date: -1, createdAt: -1 });
    if (session) query.session(session);
    const lastEntry = await query.lean();

    const previousBalance = lastEntry ? lastEntry.runningBalance : 0;
    const balanceChange = type === 'debit' ? amount : -amount;
    const newBalance = Math.round((previousBalance + balanceChange) * 100) / 100;

    const entry = new LedgerEntry({
        representativeId,
        description,
        amount,
        type,
        category: category || 'adjustment',
        referenceType: referenceType || 'Manual',
        referenceId,
        runningBalance: newBalance,
        createdBy,
        notes,
        date: new Date()
    });

    await entry.save({ session });
    return entry;
}

// Spray Program Model — consolidated file schema at server/models/SprayProgram.js.
// Path 2 merge (PR #132 pattern): single source of truth with pre-save mirror
// hook that keeps passes[]<->applications[], rate<->suggestedRate,
// active<->isActive, rotationNotes<->rotationRestrictions populated in both
// directions. See header of that file for full notes.
const SprayProgram = require('./models/SprayProgram');

// ============ CHEMICAL RESTRICTION DATA ============
// Maps active ingredients/product names to their known restrictions
const chemicalRestrictions = {
    'glyphosate': {
        rotation: 'No crop rotation restrictions',
        grazing: 'Do not graze treated areas for 7 days',
        groundNotes: 'Non-selective - kills all green vegetation on contact'
    },
    'flumioxazin': {
        rotation: 'Sorghum/Milo: 10 months after application at 2 oz/acre with 15+ inches rainfall (corn-to-milo spring rotation is typically fine). Wheat: 4 months. Soybeans: 12 months. Pre-plant to sorghum: 30 days minimum at max 2 oz/acre.',
        grazing: 'Do not graze or harvest forage for 30 days',
        groundNotes: 'Pre-emerge residual broadleaf control. Works best on medium-textured soils. Need rainfall/irrigation to activate.'
    },
    'dicamba': {
        rotation: 'Soybeans/sensitive broadleaf crops: 30 days minimum',
        grazing: 'Do not graze treated areas for 7 days',
        groundNotes: 'Broadleaf systemic herbicide. Watch for drift to sensitive crops'
    },
    'atrazine': {
        rotation: 'Soybeans: 12 months. Small grains: next season OK if under 1 lb ai/acre',
        grazing: 'Do not graze sorghum forage for 60 days. Corn silage: 21 days',
        groundNotes: 'Corn/sorghum residual. Restricted Use Pesticide (ground/surface water)'
    },
    'mesotrione': {
        rotation: 'Wheat: 10 months. Soybeans: 18 months. Sorghum: 18 months',
        grazing: 'Do not graze treated areas for 45 days',
        groundNotes: 'Group 27 bleaching herbicide for corn. Post-emerge broadleaf and grass control'
    },
    'sulfentrazone': {
        rotation: 'Wheat: 4 months. Corn: 18 months. Sorghum: 18 months. Soybeans: 12 months',
        grazing: 'Do not graze treated areas for 28 days',
        groundNotes: 'Pre-emerge residual. Avoid sandy soils or pH above 7.5'
    },
    'metribuzin': {
        rotation: 'Sorghum/oats: 12 months. Follow label for specific crops',
        grazing: 'Do not graze or harvest within 28 days',
        groundNotes: 'Group 5 herbicide. Effective on broadleaf weeds and some grasses'
    },
    '2,4-d': {
        rotation: 'No crop rotation restrictions',
        grazing: 'Do not graze dairy cattle for 7 days. Meat animals: no restriction after 3 days',
        groundNotes: 'Post-emerge broadleaf herbicide for wheat, corn, sorghum, pasture'
    },
    'metsulfuron': {
        rotation: 'Corn, sorghum, grass crops: 60 days. Wheat: no restriction',
        grazing: 'Do not graze or cut for hay within 28 days',
        groundNotes: 'Low-rate broadleaf control for wheat and pasture'
    },
    'pyroxasulfone': {
        rotation: 'Check label for specific crops. Generally 12-18 months for non-labeled crops',
        grazing: 'Do not graze treated areas for 30 days',
        groundNotes: 'Group 15 residual grass herbicide. Extended pre-emerge control'
    },
    'hydrovant': {
        rotation: 'No restrictions (adjuvant)',
        grazing: 'No restrictions (adjuvant)',
        groundNotes: 'Activator-sticker adjuvant - improves coverage and uptake'
    }
};

// Map product names to their active ingredient keys in chemicalRestrictions
function matchChemicalToRestriction(productName) {
    if (!productName) return null;
    const name = productName.toLowerCase();

    // Direct active ingredient matches
    if (name.includes('glyphosate') || name.includes('xsate') || name.includes('glystar')) return 'glyphosate';
    if (name.includes('flumioxazin') || name.includes('valor')) return 'flumioxazin';
    if (name.includes('dicamba')) return 'dicamba';
    if (name.includes('atrazine')) return 'atrazine';
    if (name.includes('mesotrione') || name.includes('meso 4sc') || name.includes('meso ')) return 'mesotrione';
    if (name.includes('sulfentrazone')) return 'sulfentrazone';
    if (name.includes('metribuzin') || name.includes('rancor')) return 'metribuzin';
    if (name.includes('2,4-d') || name.includes('2,4d') || name.includes('lv 6') || name.includes('lv-6') || name.includes('defy lv')) return '2,4-d';
    if (name.includes('metsulfuron') || name.includes('mivum')) return 'metsulfuron';
    if (name.includes('pyroxasulfone') || name.includes('anthem')) return 'pyroxasulfone';
    if (name.includes('hydrovant')) return 'hydrovant';

    return null;
}

// Extract the numeric day count from a grazing restriction string
function extractGrazingDays(grazingStr) {
    if (!grazingStr) return 0;
    const matches = grazingStr.match(/(\d+)\s*days?/gi);
    if (!matches) return 0;
    let maxDays = 0;
    for (const m of matches) {
        const num = parseInt(m);
        if (num > maxDays) maxDays = num;
    }
    return maxDays;
}

// Auto-generate restrictions from a list of chemicals
// chemicals: array of objects with productName (or name) field
function generateRecipeRestrictions(chemicals) {
    if (!chemicals || chemicals.length === 0) {
        return { groundType: null, rotationRestrictions: null, grazingRestrictions: null };
    }

    const rotationParts = [];
    const grazingEntries = [];
    const groundNotes = [];
    const seen = new Set();

    for (const chem of chemicals) {
        const productName = chem.productName || chem.name || '';
        const key = matchChemicalToRestriction(productName);
        if (!key || seen.has(key)) continue;
        seen.add(key);

        const data = chemicalRestrictions[key];
        if (!data) continue;

        // Skip adjuvants for rotation/grazing (they have no real restrictions)
        const isAdjuvant = key === 'hydrovant';

        if (!isAdjuvant && data.rotation && !data.rotation.toLowerCase().includes('no crop rotation restrictions') && !data.rotation.toLowerCase().includes('no restrictions')) {
            rotationParts.push(`${productName}: ${data.rotation}`);
        }

        if (!isAdjuvant && data.grazing && !data.grazing.toLowerCase().includes('no restrictions')) {
            grazingEntries.push({ text: data.grazing, days: extractGrazingDays(data.grazing), productName });
        }

        if (data.groundNotes && !isAdjuvant) {
            groundNotes.push(data.groundNotes);
        }
    }

    // Build rotation restrictions - combine all
    const rotationRestrictions = rotationParts.length > 0
        ? rotationParts.join('. ')
        : 'No specific crop rotation restrictions for this mix';

    // Build grazing restrictions - use the most restrictive (longest wait)
    let grazingRestrictions;
    if (grazingEntries.length > 0) {
        // Sort by days descending to get the most restrictive first
        grazingEntries.sort((a, b) => b.days - a.days);
        const mostRestrictive = grazingEntries[0];
        if (grazingEntries.length === 1) {
            grazingRestrictions = mostRestrictive.text;
        } else {
            // Show the most restrictive, then note other restrictions
            const otherNotes = grazingEntries.slice(1)
                .filter(e => e.days > 0 && e.days !== mostRestrictive.days)
                .map(e => `${e.productName}: ${e.days} days`);
            grazingRestrictions = mostRestrictive.text;
            if (otherNotes.length > 0) {
                grazingRestrictions += '. Other components: ' + otherNotes.join('; ');
            }
        }
    } else {
        grazingRestrictions = 'No specific grazing restrictions for this mix';
    }

    // Build ground type description from combined notes
    const groundType = groundNotes.length > 0
        ? groundNotes.join('. ')
        : null;

    return { groundType, rotationRestrictions, grazingRestrictions };
}

// Merch Order Model - REMOVED (Printify integration was never completed)

// Purchase Order Model (Orders FROM suppliers - what Acre Profit buys)
const purchaseOrderSchema = new mongoose.Schema({
    // Auto-generated PO number: PO-2026-00001
    poNumber: { type: String, unique: true },

    // Supplier information
    supplier: {
        name: { type: String, required: true },
        contact: String,
        phone: String,
        email: String
    },

    // Line items - products ordered with quantities and pricing
    items: [{
        productName: { type: String, required: true },
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        description: String,
        packSize: String,
        unit: String, // gal, case, bag, etc.

        // Quantity and pricing (prices can be edited)
        quantityOrdered: { type: Number, required: true },
        pricePerUnit: { type: Number, required: true }, // Cost price from supplier
        totalPrice: Number, // Calculated: quantity * price

        // For tracking receives and splits
        quantityReceived: { type: Number, default: 0 }, // Total received so far
        quantityAllocated: { type: Number, default: 0 }, // Total allocated to distributors
        quantityRemaining: Number // Calculated: ordered - allocated
    }],

    // Totals
    subtotal: Number,
    freight: { type: Number, default: 0 },
    otherFees: { type: Number, default: 0 },
    superAdminFee: { type: Number, default: 0 }, // Admin markup/fee - only visible to superadmins
    totalCost: Number,

    // Status workflow
    status: {
        type: String,
        enum: ['draft', 'submitted', 'confirmed', 'partial_received', 'received', 'closed', 'cancelled'],
        default: 'draft'
    },

    // Payment tracking
    paidBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }, // Who paid the supplier
    paidDate: Date,
    paymentStatus: {
        type: String,
        enum: ['unpaid', 'paid', 'partial'],
        default: 'unpaid'
    },
    paymentMethod: String, // 'check', 'ach', 'wire', etc.
    checkNumber: String,

    // Dates
    orderDate: { type: Date, default: Date.now },
    expectedDeliveryDate: Date,
    receivedDate: Date,

    // Shipping/delivery info
    deliveryLocation: String,
    bolNumber: String, // Bill of Lading
    trackingInfo: String,

    // Notes
    notes: String,
    internalNotes: String,

    // Attached documents (invoices, receipts, BOLs)
    documents: [{
        fileName: String,           // Original filename
        storedName: String,         // Filename in storage (PO-2026-00001-invoice.pdf)
        fileType: String,           // MIME type
        fileSize: Number,           // Size in bytes
        documentType: {             // Type of document
            type: String,
            enum: ['invoice', 'receipt', 'bol', 'packing_slip', 'other'],
            default: 'invoice'
        },
        uploadedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        uploadedAt: { type: Date, default: Date.now },
        notes: String
    }],

    // Audit trail
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

purchaseOrderSchema.index({ poNumber: 1 });
purchaseOrderSchema.index({ 'supplier.name': 1 });
purchaseOrderSchema.index({ status: 1 });
purchaseOrderSchema.index({ orderDate: -1 });

const PURCHASE_ORDER_MONEY_PATHS = {
    'items.pricePerUnit': 4,
    'items.totalPrice': 2,
    'subtotal': 2,
    'freight': 2,
    'otherFees': 2,
    'superAdminFee': 2,
    'totalCost': 2,
};
purchaseOrderSchema.set('toJSON', { transform: decimalToJSONTransform });
purchaseOrderSchema.pre('validate', function (next) { coerceMoneyFields(this, PURCHASE_ORDER_MONEY_PATHS); next(); });

const PurchaseOrder = mongoose.model('PurchaseOrder', purchaseOrderSchema);

// Supplier Model - Save supplier information for reuse
// Suppliers live in the User collection with role:'supplier'. The legacy
// Supplier/supplierSchema model (previously defined here) was removed along
// with Block B's dead routes. See the seeder at server/seedSuppliers.js.

// Quote Request Model - Customers submit quantity needed, admin provides pricing
const quoteRequestSchema = new mongoose.Schema({
    // Auto-generated quote number: QR-2026-00001
    quoteNumber: { type: String, unique: true },

    // Customer info.
    // customerId is required for admin-created / authenticated quote requests,
    // but OPTIONAL for public sale-preorder submissions (source='sale-preorder'),
    // because walk-up buyers hitting /sale.html have no User account. The
    // conditional `required` function reads `this.source` so Mongoose validation
    // only enforces customerId when the row is NOT a sale-preorder.
    customerId: {
        type: mongoose.Schema.Types.ObjectId,
        ref: 'User',
        required: function () { return this.source !== 'sale-preorder'; }
    },
    customerName: String,
    customerEmail: String,
    customerPhone: String,

    // Representative (if any)
    representativeId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },

    // Spray program context
    crop: String,              // corn, wheat, soybeans, sorghum, fallow, etc.
    timing: String,            // fall, early-spring, pre-emerge, post-emerge, post-harvest
    acres: Number,             // How many acres for this program
    gallonsPerAcre: { type: Number, default: 15 },

    // Items requested - customer specifies product and quantity needed
    items: [{
        productName: { type: String, required: true },
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        category: String,
        packSize: String,
        unit: String,
        quantityNeeded: { type: Number, required: true },

        // Admin fills in pricing after quote review
        costPrice: Number,        // Supplier cost (admin enters)
        adminPrice: Number,       // Admin price
        sellPrice: Number,        // Customer price (what they'll pay)
        totalPrice: Number,       // sellPrice * quantityNeeded
        priceNotes: String,       // Notes about pricing (e.g., "bulk discount applied")
        isPriced: { type: Boolean, default: false }
    }],

    // Totals (calculated after pricing)
    estimatedTotal: Number,

    // Status workflow
    status: {
        type: String,
        enum: ['submitted', 'pricing', 'quoted', 'accepted', 'declined', 'expired', 'converted'],
        default: 'submitted'
    },

    // Important dates
    submittedAt: { type: Date, default: Date.now },
    pricedAt: Date,           // When admin added pricing
    quotedAt: Date,           // When quote was sent to customer
    expiresAt: Date,          // Quote expiration (e.g., 7 days from quoted)
    respondedAt: Date,        // When customer accepted/declined

    // If converted to order
    convertedToOrderId: { type: mongoose.Schema.Types.ObjectId, ref: 'Order' },
    convertedAt: Date,

    // Notes
    customerNotes: String,    // Notes from customer about their request
    adminNotes: String,       // Internal admin notes

    // Delivery info for quote
    deliveryLocation: String,
    preferredDeliveryDate: Date,

    // Preorder source — 'sale-preorder' tags submissions from the public
    // /sale.html page (flash sale intake). Omitted/null for regular quotes.
    source: { type: String, default: null, index: true },

    // Metadata
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

// Auto-generate quote number
quoteRequestSchema.pre('save', async function(next) {
    if (!this.quoteNumber) {
        const year = new Date().getFullYear();
        const seq = await nextSequence(`quoteRequest-${year}`);
        this.quoteNumber = `QR-${year}-${String(seq).padStart(5, '0')}`;
    }
    next();
});

quoteRequestSchema.index({ customerId: 1 });
quoteRequestSchema.index({ representativeId: 1 });
quoteRequestSchema.index({ status: 1 });
quoteRequestSchema.index({ submittedAt: -1 });

const QUOTE_REQUEST_MONEY_PATHS = {
    'items.costPrice': 4,
    'items.adminPrice': 4,
    'items.sellPrice': 4,
    'items.totalPrice': 2,
    'estimatedTotal': 2,
};
quoteRequestSchema.set('toJSON', { transform: decimalToJSONTransform });
quoteRequestSchema.pre('validate', function (next) { coerceMoneyFields(this, QUOTE_REQUEST_MONEY_PATHS); next(); });

const QuoteRequest = mongoose.model('QuoteRequest', quoteRequestSchema);

// Supplier Bid Sheet Model - Send quantity needs to suppliers, compare prices
const supplierBidSheetSchema = new mongoose.Schema({
    // Auto-generated bid number: BID-2026-00001
    bidNumber: { type: String, unique: true },

    // Title/description for this bid
    title: { type: String, required: true },
    description: String,

    // Items we need quotes for
    items: [{
        productName: { type: String, required: true },
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        category: String,
        packSize: String,
        unit: String,
        quantityNeeded: { type: Number, required: true },
        notes: String // Any special requirements
    }],

    // Suppliers invited to bid
    invitedSuppliers: [{
        supplierId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        supplierName: String,
        contactEmail: String,
        contactPhone: String,
        invitedAt: Date,
        emailedAt: Date,              // Set when bid invitation email actually sent
        lastEmailError: String,       // Populated on send failure or placeholder-email skip
        status: {
            type: String,
            enum: ['invited', 'viewed', 'responded', 'declined', 'no_response'],
            default: 'invited'
        }
    }],

    // Supplier responses/bids
    supplierBids: [{
        supplierId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        supplierName: String,
        receivedAt: { type: Date, default: Date.now },

        // Their pricing for each item
        itemPricing: [{
            productName: String,
            itemIndex: Number, // Reference to items array
            pricePerUnit: Number,
            totalPrice: Number,
            availableQuantity: Number, // How much they can supply
            leadTimeDays: Number,
            notes: String
        }],

        // Totals
        subtotal: Number,
        freight: Number,
        totalBid: Number,

        // Validity
        validUntil: Date,
        paymentTerms: String,
        deliveryTerms: String,
        bidNotes: String,

        // Selection
        isSelected: { type: Boolean, default: false },
        selectedAt: Date
    }],

    // Status workflow
    status: {
        type: String,
        enum: ['draft', 'sent', 'responses_received', 'evaluating', 'awarded', 'po_created', 'cancelled', 'expired'],
        default: 'draft'
    },

    // Dates
    createdAt: { type: Date, default: Date.now },
    sentAt: Date,
    responseDueDate: Date,
    awardedAt: Date,
    expiresAt: Date,

    // If converted to PO
    awardedSupplierId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    awardedSupplierName: String,
    purchaseOrderId: { type: mongoose.Schema.Types.ObjectId, ref: 'PurchaseOrder' },

    // Metadata
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    updatedAt: { type: Date, default: Date.now }
});

// Auto-generate bid number
supplierBidSheetSchema.pre('save', async function(next) {
    if (!this.bidNumber) {
        const year = new Date().getFullYear();
        const seq = await nextSequence(`supplierBidSheet-${year}`);
        this.bidNumber = `BID-${year}-${String(seq).padStart(5, '0')}`;
    }
    next();
});

supplierBidSheetSchema.index({ status: 1 });
supplierBidSheetSchema.index({ createdAt: -1 });
supplierBidSheetSchema.index({ 'invitedSuppliers.supplierId': 1 });

const SUPPLIER_BID_SHEET_MONEY_PATHS = {
    'supplierBids.itemPricing.pricePerUnit': 4,
    'supplierBids.itemPricing.totalPrice': 2,
    'supplierBids.subtotal': 2,
    'supplierBids.freight': 2,
    'supplierBids.totalBid': 2,
};
supplierBidSheetSchema.set('toJSON', { transform: decimalToJSONTransform });
supplierBidSheetSchema.pre('validate', function (next) { coerceMoneyFields(this, SUPPLIER_BID_SHEET_MONEY_PATHS); next(); });

const SupplierBidSheet = mongoose.model('SupplierBidSheet', supplierBidSheetSchema);

// Purchase Order Split Model (How a PO is split between distributors)
const purchaseOrderSplitSchema = new mongoose.Schema({
    // Link to parent purchase order
    purchaseOrderId: { type: mongoose.Schema.Types.ObjectId, ref: 'PurchaseOrder', required: true },
    poNumber: String, // Denormalized for quick display

    // Distributor receiving this portion
    distributorId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    distributorName: String, // Denormalized

    // Split number for this PO (e.g., PO-2026-00001-A, PO-2026-00001-B)
    splitCode: String, // A, B, C, etc.

    // Items allocated to this distributor
    items: [{
        productName: String,
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        packSize: String,
        unit: String,

        // Allocation
        quantityAllocated: { type: Number, required: true },
        pricePerUnit: Number, // May be different if distributor pricing differs
        totalPrice: Number,

        // Reference to original PO item index
        originalItemIndex: Number
    }],

    // Totals for this split
    subtotal: Number,
    freightAllocation: { type: Number, default: 0 },
    totalCost: Number,

    // Status
    status: {
        type: String,
        enum: ['allocated', 'shipped', 'delivered', 'invoiced', 'paid'],
        default: 'allocated'
    },

    // Delivery tracking
    deliveryDate: Date,
    deliveryLocation: String,
    receivedBy: String,

    // Notes
    notes: String,

    // Audit
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

purchaseOrderSplitSchema.index({ purchaseOrderId: 1 });
purchaseOrderSplitSchema.index({ distributorId: 1 });
purchaseOrderSplitSchema.index({ status: 1 });

const PURCHASE_ORDER_SPLIT_MONEY_PATHS = {
    'items.pricePerUnit': 4,
    'items.totalPrice': 2,
    'subtotal': 2,
    'freightAllocation': 2,
    'totalCost': 2,
};
purchaseOrderSplitSchema.set('toJSON', { transform: decimalToJSONTransform });
purchaseOrderSplitSchema.pre('validate', function (next) { coerceMoneyFields(this, PURCHASE_ORDER_SPLIT_MONEY_PATHS); next(); });

const PurchaseOrderSplit = mongoose.model('PurchaseOrderSplit', purchaseOrderSplitSchema);

// ============ DISTRIBUTOR SETTLEMENT MODEL ============
// A directional ledger of value/money moved between two distributors so the net
// "who owes whom" can be reconciled and edited. Each entry means fromDistributor
// gave toDistributor `amount` of value, so toDistributor owes fromDistributor
// that amount. Net for a pair = sum(A->B) - sum(B->A). A 'payment'/settle-up is
// just an entry in the opposite direction that nets the balance down.
const distributorSettlementSchema = new mongoose.Schema({
    fromDistributorId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    fromName: String,
    toDistributorId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    toName: String,
    amount: { type: Number, required: true }, // positive dollars
    date: { type: Date, default: Date.now },
    category: { type: String, enum: ['transfer', 'payment', 'adjustment'], default: 'transfer' },
    description: String,
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});
distributorSettlementSchema.index({ fromDistributorId: 1, toDistributorId: 1, date: -1 });
const DISTRIBUTOR_SETTLEMENT_MONEY_PATHS = { 'amount': 2 };
distributorSettlementSchema.set('toJSON', { transform: decimalToJSONTransform });
distributorSettlementSchema.pre('validate', function (next) { coerceMoneyFields(this, DISTRIBUTOR_SETTLEMENT_MONEY_PATHS); next(); });
const DistributorSettlement = mongoose.model('DistributorSettlement', distributorSettlementSchema);

// ============ DISTRIBUTOR LOAN MODEL ============
// Tracks loans / product credits from distributors (Kyle, Ty) to Acre Profit LLC,
// and repayments back. Each entry is directional: a loan increases what the
// business owes, a repayment decreases it. Running balance is computed per lender.
const distributorLoanSchema = new mongoose.Schema({
    loanId: { type: String, unique: true }, // auto-generated friendly id
    lenderId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    lenderName: { type: String, required: true },
    borrower: { type: String, default: 'Acre Profit LLC' },
    amount: { type: Number, required: true }, // always positive
    description: { type: String, required: true },
    category: {
        type: String,
        enum: ['loan', 'repayment', 'product_credit', 'adjustment'],
        required: true
    },
    date: { type: Date, default: Date.now },
    referenceNumber: String,
    notes: String,
    runningBalance: { type: Number, default: 0 }, // positive = business owes lender
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now }
});
distributorLoanSchema.index({ lenderId: 1, date: -1 });
distributorLoanSchema.index({ loanId: 1 });

const DISTRIBUTOR_LOAN_MONEY_PATHS = { 'amount': 2, 'runningBalance': 2 };
distributorLoanSchema.set('toJSON', { transform: decimalToJSONTransform });
distributorLoanSchema.pre('validate', function (next) { coerceMoneyFields(this, DISTRIBUTOR_LOAN_MONEY_PATHS); next(); });

// Auto-generate loanId before save if not set
distributorLoanSchema.pre('save', async function (next) {
    if (!this.loanId) {
        const prefix = this.category === 'repayment' ? 'PAY' : 'LOAN';
        const count = await mongoose.model('DistributorLoan').countDocuments();
        this.loanId = `${prefix}-${String(count + 1).padStart(4, '0')}`;
    }
    next();
});

const DistributorLoan = mongoose.model('DistributorLoan', distributorLoanSchema);

// ============ INVENTORY MODEL ============
// Tracks actual stock levels by product and location
const inventorySchema = new mongoose.Schema({
    // Product reference
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical', required: true },
    productName: { type: String, required: true },
    packSize: String,
    unit: String, // gal, case, bag, lb, oz

    // Stock levels
    quantityOnHand: { type: Number, default: 0 }, // Current available stock
    quantityReserved: { type: Number, default: 0 }, // Reserved for pending orders
    quantityAvailable: { type: Number, default: 0 }, // onHand - reserved

    // Reorder tracking
    reorderPoint: { type: Number, default: 0 }, // Alert when stock falls below
    reorderQuantity: { type: Number, default: 0 }, // Suggested reorder amount

    // Location (for multi-warehouse)
    location: { type: String, default: 'main' }, // main, haxtun, otis, etc.
    distributorId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }, // Which distributor holds this

    // Cost tracking (FIFO/average cost)
    averageCost: { type: Number, default: 0 }, // Weighted average cost
    lastCost: { type: Number, default: 0 }, // Most recent purchase cost

    // Timestamps
    lastReceivedDate: Date,
    lastSoldDate: Date,

    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

inventorySchema.index({ chemicalId: 1, location: 1 }, { unique: true });
inventorySchema.index({ productName: 1 });
inventorySchema.index({ distributorId: 1 });
inventorySchema.index({ quantityOnHand: 1 });

const INVENTORY_MONEY_PATHS = {
    'averageCost': 4,
    'lastCost': 4,
};
inventorySchema.set('toJSON', { transform: decimalToJSONTransform });
inventorySchema.pre('validate', function (next) { coerceMoneyFields(this, INVENTORY_MONEY_PATHS); next(); });

const Inventory = mongoose.model('Inventory', inventorySchema);

// ============ INVENTORY TRANSACTION MODEL ============
// Audit trail for all inventory movements
const inventoryTransactionSchema = new mongoose.Schema({
    inventoryId: { type: mongoose.Schema.Types.ObjectId, ref: 'Inventory', required: true },
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
    productName: String,

    // Transaction type
    type: {
        type: String,
        enum: ['receive', 'sale', 'adjustment', 'transfer', 'return', 'damage', 'expired', 'reserve', 'release'],
        required: true
    },

    // Quantity change (positive for additions, negative for removals)
    quantityChange: { type: Number, required: true },
    previousQuantity: Number,
    newQuantity: Number,

    // Cost info
    unitCost: Number,
    totalCost: Number,

    // Reference documents
    referenceType: { type: String, enum: ['PurchaseOrder', 'ChemicalOrder', 'Manual', 'Transfer'] },
    referenceId: { type: mongoose.Schema.Types.ObjectId },
    referenceNumber: String, // PO number, Order number, etc.

    // Location
    location: String,
    fromLocation: String, // For transfers
    toLocation: String, // For transfers

    // Notes
    notes: String,
    reason: String, // For adjustments

    // Audit
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now }
});

inventoryTransactionSchema.index({ inventoryId: 1, createdAt: -1 });
inventoryTransactionSchema.index({ referenceType: 1, referenceId: 1 });
inventoryTransactionSchema.index({ type: 1 });
inventoryTransactionSchema.index({ createdAt: -1 });

const INVENTORY_TRANSACTION_MONEY_PATHS = {
    'unitCost': 4,
    'totalCost': 2,
};
inventoryTransactionSchema.set('toJSON', { transform: decimalToJSONTransform });
inventoryTransactionSchema.pre('validate', function (next) { coerceMoneyFields(this, INVENTORY_TRANSACTION_MONEY_PATHS); next(); });

const InventoryTransaction = mongoose.model('InventoryTransaction', inventoryTransactionSchema);

// ============ INVENTORY BATCH/LOT MODEL ============
// Tracks inventory by PO - each batch has its own cost and quantity
const inventoryBatchSchema = new mongoose.Schema({
    // Product reference
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical', required: true },
    productName: { type: String, required: true },
    packSize: String,
    unit: String,

    // Batch identification - PO is the primary identifier
    poNumber: { type: String, required: true }, // e.g., "JABCO-2026-001"
    poId: { type: mongoose.Schema.Types.ObjectId, ref: 'PurchaseOrder' },
    lotNumber: String, // Supplier's lot number from label (e.g., "05826M254M")

    // Quantities (in base units - gallons, lbs, etc.)
    quantityReceived: { type: Number, required: true }, // Original amount from this PO
    quantityRemaining: { type: Number, required: true }, // What's left to sell
    quantitySold: { type: Number, default: 0 }, // Sold from this batch
    quantityAdjusted: { type: Number, default: 0 }, // Manual adjustments (+/-)

    // Cost for THIS specific batch
    costPerUnit: { type: Number, required: true }, // What we paid per unit for this PO
    totalCost: { type: Number }, // Total cost for this batch

    // Location
    location: { type: String, default: 'main' },

    // Status
    status: {
        type: String,
        enum: ['active', 'depleted', 'expired', 'damaged', 'returned'],
        default: 'active'
    },

    // Dates
    receivedDate: { type: Date, default: Date.now },
    expirationDate: Date,

    // Supplier info
    supplierId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    supplierName: String,

    // Link to supplier invoice (tracks what we paid supplier)
    supplierInvoiceId: { type: mongoose.Schema.Types.ObjectId, ref: 'SupplierInvoice' },

    // Additional tracking
    manufactureDate: Date,

    // Sales allocations - tracks which customer orders pulled from this batch
    salesAllocations: [{
        orderId: { type: mongoose.Schema.Types.ObjectId, ref: 'ChemicalOrder' },
        orderNumber: String,
        invoiceId: { type: mongoose.Schema.Types.ObjectId, ref: 'Invoice' },
        invoiceNumber: String,
        quantitySold: Number,
        saleDate: { type: Date, default: Date.now },
        customerId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        customerName: String,
        paymentVerified: { type: Boolean, default: false }
    }],

    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

inventoryBatchSchema.index({ chemicalId: 1, status: 1 });
inventoryBatchSchema.index({ supplierInvoiceId: 1 });
inventoryBatchSchema.index({ poNumber: 1 });
inventoryBatchSchema.index({ productName: 1 });
inventoryBatchSchema.index({ status: 1, quantityRemaining: 1 });

const INVENTORY_BATCH_MONEY_PATHS = {
    'costPerUnit': 4,
    'totalCost': 2,
};
inventoryBatchSchema.set('toJSON', { transform: decimalToJSONTransform });
inventoryBatchSchema.pre('validate', function (next) { coerceMoneyFields(this, INVENTORY_BATCH_MONEY_PATHS); next(); });

const InventoryBatch = mongoose.model('InventoryBatch', inventoryBatchSchema);

// ============ SUPPLIER INVOICE MODEL ============
// Tracks invoices received FROM suppliers - links PO receipt to inventory batches
// This is the "purchase" side of inventory lifecycle tracking
const supplierInvoiceSchema = new mongoose.Schema({
    // Invoice identification
    invoiceNumber: { type: String, required: true },          // Supplier's invoice number
    internalReference: { type: String, unique: true },        // Our internal ref: SI-2026-00001

    // Link to Purchase Order
    purchaseOrderId: { type: mongoose.Schema.Types.ObjectId, ref: 'PurchaseOrder' },
    poNumber: String,

    // Supplier info
    supplierId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    supplierName: { type: String, required: true },
    supplierContact: String,

    // Line items received
    items: [{
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: { type: String, required: true },
        packSize: String,
        unit: String,
        quantityOrdered: Number,                              // What was on the PO
        quantityReceived: { type: Number, required: true },   // What actually arrived
        quantityDamaged: { type: Number, default: 0 },        // Damaged on arrival
        unitCost: { type: Number, required: true },           // Cost per unit
        totalCost: Number,                                    // Extended cost
        lotNumber: String,                                    // Supplier's lot number
        expirationDate: Date,
        manufactureDate: Date,
        // Link to inventory batch created from this line item
        inventoryBatchId: { type: mongoose.Schema.Types.ObjectId, ref: 'InventoryBatch' }
    }],

    // Financial totals
    subtotal: { type: Number, required: true },
    freight: { type: Number, default: 0 },
    otherFees: { type: Number, default: 0 },
    taxAmount: { type: Number, default: 0 },
    totalAmount: { type: Number, required: true },

    // Payment tracking (what WE owe the supplier)
    paymentStatus: {
        type: String,
        enum: ['unpaid', 'partial', 'paid', 'disputed'],
        default: 'unpaid'
    },
    amountPaid: { type: Number, default: 0 },
    paymentDueDate: Date,
    paymentTerms: String,                                     // e.g., "Net 30", "2/10 Net 30"
    payments: [{
        amount: Number,
        date: { type: Date, default: Date.now },
        method: { type: String, enum: ['check', 'ach', 'wire', 'card'] },
        checkNumber: String,
        reference: String,
        recordedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
    }],

    // Document storage
    documentUrl: String,                                      // Scanned/uploaded invoice PDF
    documentName: String,

    // Receiving info
    receivedDate: { type: Date, default: Date.now },          // When goods arrived
    receivedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    receivedByName: String,
    receivingLocation: { type: String, default: 'main' },     // Which warehouse
    receivingNotes: String,

    // Dates
    invoiceDate: Date,                                        // Date on supplier's invoice

    // Status
    status: {
        type: String,
        enum: ['draft', 'received', 'verified', 'paid', 'disputed', 'voided'],
        default: 'received'
    },

    // Audit
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

supplierInvoiceSchema.index({ invoiceNumber: 1, supplierId: 1 });
supplierInvoiceSchema.index({ internalReference: 1 });
supplierInvoiceSchema.index({ purchaseOrderId: 1 });
supplierInvoiceSchema.index({ paymentStatus: 1 });
supplierInvoiceSchema.index({ status: 1 });
supplierInvoiceSchema.index({ receivedDate: -1 });

// Auto-generate internal reference number
supplierInvoiceSchema.pre('save', async function(next) {
    if (!this.internalReference) {
        const year = new Date().getFullYear();
        const seq = await nextSequence(`supplierInvoice-${year}`);
        this.internalReference = `SI-${year}-${String(seq).padStart(5, '0')}`;
    }
    // Calculate totals
    if (this.items && this.items.length > 0) {
        this.items.forEach(item => {
            if (item.unitCost && item.quantityReceived) {
                item.totalCost = Math.round(item.unitCost * item.quantityReceived * 100) / 100;
            }
        });
    }
    this.updatedAt = Date.now();
    next();
});

const SUPPLIER_INVOICE_MONEY_PATHS = {
    'items.unitCost': 4,
    'items.totalCost': 2,
    'subtotal': 2,
    'freight': 2,
    'otherFees': 2,
    'taxAmount': 2,
    'totalAmount': 2,
    'amountPaid': 2,
    'payments.amount': 2,
};
supplierInvoiceSchema.set('toJSON', { transform: decimalToJSONTransform });
supplierInvoiceSchema.pre('validate', function (next) { coerceMoneyFields(this, SUPPLIER_INVOICE_MONEY_PATHS); next(); });

const SupplierInvoice = mongoose.model('SupplierInvoice', supplierInvoiceSchema);

// ============ CUSTOMER INVOICE MODEL ============
// Generated invoices for customer orders
const invoiceSchema = new mongoose.Schema({
    // Invoice number: INV-2026-00001
    invoiceNumber: { type: String, unique: true },

    // Customer info
    customerId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    customerName: String,
    customerEmail: String,
    customerPhone: String,
    customerAddress: {
        street: String,
        city: String,
        state: String,
        zip: String
    },

    // Order reference
    orderId: { type: mongoose.Schema.Types.ObjectId, ref: 'ChemicalOrder' },
    orderNumber: String,

    // Representative
    representativeId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    representativeName: String,

    // Line items
    items: [{
        // Authoritative reference to the catalog product. Required for discount
        // codes to recompute prices by identity (product names are not unique).
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: String,
        description: String,
        packSize: String,
        unit: String,
        unitsPerPack: Number,
        quantity: Number,     // Total units (e.g., 265 gal)
        packQuantity: Number, // Number of packs ordered (e.g., 1 tote)
        unitPrice: Number,    // Sell price per unit (customer pays)
        costPrice: Number,    // Cost price per unit (what we paid) - admin only
        adminPrice: Number,   // Admin price per unit - admin only
        totalPrice: Number,   // quantity * unitPrice
        margin: Number        // (unitPrice - costPrice) * quantity - admin only
    }],

    // Totals
    subtotal: Number,
    discount: { type: Number, default: 0 },
    discountReason: String,
    tax: { type: Number, default: 0 },
    shipping: { type: Number, default: 0 },
    total: Number,

    // Payment tracking
    amountPaid: { type: Number, default: 0 },
    amountDue: Number,
    // Sum of amounts on CreditNotes issued against this invoice. Denormalized
    // for fast UI + report reads. Incremented by the credit note endpoint.
    creditedAmount: { type: Number, default: 0 },
    paymentStatus: {
        type: String,
        enum: ['unpaid', 'partial', 'paid', 'refunded'],
        default: 'unpaid'
    },
    paymentMethod: String,
    paymentDate: Date,
    paidAt: Date,
    // Individual payment records - audit trail for every payment received
    payments: [{
        amount: Number,
        method: String,
        checkNumber: String,
        reference: String,
        notes: String,
        date: { type: Date, default: Date.now },
        recordedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
        recordedByName: String
    }],
    // Inventory deduction guard - prevents double-deduction on repeated delivery
    inventoryDeducted: { type: Boolean, default: false },
    stripePaymentIntentId: String,
    // Stripe Checkout Session for the Pay Now email button. Created on invoice
    // send (and regenerated if the hosted URL expires before customer clicks).
    // stripeHostedUrl is what we embed in the email; session-id is what the
    // webhook correlates back to this invoice via metadata.invoiceId.
    stripeCheckoutSessionId: String,
    stripeHostedUrl: String,
    stripeCheckoutExpiresAt: Date,
    // Card convenience fee (3.5%) applied when customer chose card at the
    // Pay Now chooser page. $0 for ACH / check / unpaid. Dollars, matches
    // invoice.total convention. invoice.total stays the original product
    // amount so AR reports stay clean.
    surchargeAmount: { type: Number, default: 0 },

    // Dates
    invoiceDate: { type: Date, default: Date.now },
    dueDate: Date,

    // Status
    status: {
        type: String,
        enum: ['draft', 'sent', 'viewed', 'paid', 'overdue', 'cancelled', 'voided'],
        default: 'draft'
    },
    // Void audit (inline for fast UI read; AuditLog entry is the compliance trail).
    voidedAt: Date,
    voidedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    voidReason: String,

    // Engagement tracking (collections signal).
    // viewedAt: first time the customer loaded the pay-invoice page. Hard signal.
    // emailMessageId: SendGrid short message id from the most recent send; used to
    //   correlate 'open' events from the event webhook back to this invoice.
    // emailOpenedAt: first 'open' event after the most recent send. Soft signal -
    //   unreliable due to Apple Mail Privacy Protection pre-fetching tracking pixels.
    viewedAt: Date,
    emailMessageId: String,
    emailOpenedAt: Date,

    // Delivery info
    deliveryStatus: {
        type: String,
        enum: ['pending', 'ready', 'shipped', 'delivered', 'signed'],
        default: 'pending'
    },
    deliveryDate: Date,
    deliveryLocation: String,
    deliverySignature: String, // Base64 signature image
    deliverySignedBy: String,
    deliverySignedAt: Date,
    deliveryNotes: String,

    // Notes
    notes: String,
    internalNotes: String,

    // Audit
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    sentAt: Date,
    sentBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

invoiceSchema.index({ invoiceNumber: 1 });
invoiceSchema.index({ customerId: 1 });
invoiceSchema.index({ orderId: 1 });
invoiceSchema.index({ status: 1 });
invoiceSchema.index({ invoiceDate: -1 });

const INVOICE_MONEY_PATHS = {
    'subtotal': 2,
    'discount': 2,
    'tax': 2,
    'shipping': 2,
    'total': 2,
    'amountPaid': 2,
    'amountDue': 2,
    'creditedAmount': 2,
    'surchargeAmount': 2,
    'items.unitPrice': 4,
    'items.costPrice': 4,
    'items.adminPrice': 4,
    'items.totalPrice': 2,
    'items.margin': 4,
};
invoiceSchema.set('toJSON', { transform: decimalToJSONTransform });
invoiceSchema.pre('validate', function (next) { coerceMoneyFields(this, INVOICE_MONEY_PATHS); next(); });

const Invoice = mongoose.model('Invoice', invoiceSchema);

// ============ CREDIT NOTE MODEL ============
// Sibling ledger entry to Invoice. Invoice stays paid; CreditNote captures
// the credit/refund as its own record. One Invoice → many CreditNotes.
// Amount capped at (amountPaid - creditedAmount) by the endpoint so credits
// can't exceed money actually received. Store credit against a future
// invoice is out of scope v1.
const creditNoteSchema = new mongoose.Schema({
    creditNoteNumber: { type: String, unique: true }, // e.g., CN-2026-00001
    invoiceId: { type: mongoose.Schema.Types.ObjectId, ref: 'Invoice', required: true, index: true },
    invoiceNumber: String, // denormalized for list views

    customerId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    customerName: String,
    customerEmail: String,

    amount: { type: Number, required: true, min: 0.01 },
    reason: { type: String, required: true },

    // 'stripe' calls stripe.refunds.create; 'record_only' is a ledger-only
    // entry (check reversal, manual ACH, etc. handled out-of-band).
    refundMode: { type: String, enum: ['stripe', 'record_only'], required: true },
    status: {
        type: String,
        enum: ['issued', 'refund_pending', 'refund_completed', 'refund_failed', 'record_only'],
        default: 'issued'
    },

    // Stripe refund tracking (populated when refundMode === 'stripe')
    stripePaymentIntentId: String, // copied from invoice at issue time
    stripeRefundId: { type: String, sparse: true, unique: true },
    stripeRefundStatus: String, // Stripe's own status: pending/succeeded/failed/canceled
    stripeFailureReason: String,
    refundCompletedAt: Date,

    // Customer notification
    customerEmailSent: { type: Boolean, default: false },
    customerEmailSentAt: Date,
    customerEmailError: String,

    // Audit
    issuedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    issuedByName: String,
    issuedAt: { type: Date, default: Date.now },
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});
creditNoteSchema.index({ invoiceId: 1, createdAt: -1 });
creditNoteSchema.index({ creditNoteNumber: 1 });

const CREDIT_NOTE_MONEY_PATHS = {
    'amount': 2,
};
creditNoteSchema.set('toJSON', { transform: decimalToJSONTransform });
creditNoteSchema.pre('validate', function (next) { coerceMoneyFields(this, CREDIT_NOTE_MONEY_PATHS); next(); });

const CreditNote = mongoose.model('CreditNote', creditNoteSchema);

// ============ PROGRAM QUOTE MODEL ============
// Snapshot of a spray program priced for a specific customer at a specific
// acreage. Sent via email as a conversation-starter — farmer reviews, logs
// in to build their own order OR replies and admin clicks "Create Invoice
// & Collect Payment" on the customer card. Distinct from QuoteRequest
// (price-mining off-catalog requests) and PriceMiningQuote (supplier bids).
const programQuoteSchema = new mongoose.Schema({
    quoteNumber: { type: String, unique: true }, // e.g., PQ-2026-00001
    customerId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    representativeId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },

    programId: { type: mongoose.Schema.Types.ObjectId, ref: 'SprayProgram' },
    programName: String,
    crop: String,
    totalAcres: Number,

    // Snapshot of the items at quote time. Prices locked here so the farmer
    // sees the same numbers in the email and on the customer card even if
    // the catalog moves. Convert-to-Invoice re-reads these directly.
    items: [{
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: String,
        packSize: String,
        unit: String,
        quantity: Number,
        unitPrice: Number,
        totalPrice: Number,
        acres: Number,
        rate: Number,
        rateUnit: String,
        calculatedAmount: Number
    }],

    subtotal: Number,
    total: Number,
    costPerAcre: Number,

    sprayParams: {
        gallonsPerAcre: Number,
        tankSize: Number
    },

    status: {
        type: String,
        enum: ['draft', 'sent', 'converted', 'expired', 'declined'],
        default: 'draft'
    },
    sentAt: Date,
    convertedAt: Date,
    convertedToInvoiceId: { type: mongoose.Schema.Types.ObjectId, ref: 'Invoice' },
    // Expiry = createdAt + 30 days unless overridden. Status transitions to
    // 'expired' are a separate concern (cron/on-read check); not enforced here.
    expiresAt: Date,

    notes: String,

    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

programQuoteSchema.index({ quoteNumber: 1 });
programQuoteSchema.index({ customerId: 1 });
programQuoteSchema.index({ status: 1 });
programQuoteSchema.index({ createdAt: -1 });

const PROGRAM_QUOTE_MONEY_PATHS = {
    'items.unitPrice': 4,
    'items.totalPrice': 2,
    'subtotal': 2,
    'total': 2,
    'costPerAcre': 4,
};
programQuoteSchema.set('toJSON', { transform: decimalToJSONTransform });
programQuoteSchema.pre('validate', function (next) { coerceMoneyFields(this, PROGRAM_QUOTE_MONEY_PATHS); next(); });

const ProgramQuote = mongoose.model('ProgramQuote', programQuoteSchema);

// ============ CHEMICAL MIX RECIPE BOOK ============

// Chemical Mix Model - "Recipe Book" for custom chemical cocktails
const chemicalMixSchema = new mongoose.Schema({
    // Mix identification
    name: { type: String, required: true }, // "Dad's Bean Blend", "Kyle's Burndown Special"
    slug: { type: String, unique: true }, // URL-friendly version of name

    // Creator info
    createdBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    isAnonymous: { type: Boolean, default: true }, // Hide creator identity
    creatorDisplayName: String, // Optional: show this name instead (e.g., "McConnell Farms")

    // Crop and timing
    crop: { type: String, required: true }, // corn, soybeans, wheat, etc.
    timing: {
        type: String,
        enum: [
            'burndown',           // Pre-plant burndown
            'pre-emerge',         // After planting, before emergence
            'early-post',         // V1-V3 / VC-V2 beans
            'post-emerge',        // General post-emerge
            'v4-v6',              // Corn V4-V6 window
            'v6-plus',            // Corn V6+ / late post
            'r1-r3',              // Reproductive stages (beans)
            'layby',              // Last application before canopy
            'tassel',             // At/around tasseling
            'harvest-aid',        // Pre-harvest / desiccant
            'fall-application',   // Post-harvest fall app
            'cover-crop',         // Cover crop termination
            'other'
        ],
        required: true
    },
    maxGrowthStage: String, // e.g., "V6", "R2" - max crop height/stage for this mix
    timingNotes: String, // e.g., "Apply before 12 inch weeds", "Best in morning"

    // The recipe - ingredients list
    ingredients: [{
        chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },
        productName: String, // Stored for reference even if chemical deleted
        category: String, // herbicide, fungicide, etc.
        rate: { type: Number, required: true }, // Application rate
        rateUnit: { type: String, required: true }, // oz/acre, pt/acre, qt/acre, lb/acre
        notes: String // e.g., "Can sub with generic glyphosate"
    }],

    // Total water/carrier volume
    gallonsPerAcre: { type: Number, default: 15 }, // GPA for the mix

    // Story and description
    description: String, // Brief description of what it does
    story: String, // The full story - why they developed it, how it came to be
    tips: String, // Application tips, what to watch for

    // Media
    images: [{
        url: String,
        caption: String,
        uploadedAt: { type: Date, default: Date.now }
    }],

    // Yield map / success data
    yieldData: [{
        year: Number,
        crop: String,
        acres: Number,
        yieldPerAcre: Number, // bu/acre, tons/acre, etc.
        yieldUnit: { type: String, default: 'bu/acre' },
        location: String, // General area, county, etc.
        notes: String,
        imageUrl: String // Yield map image
    }],

    // AI Analysis (from Claude)
    aiAnalysis: {
        lastAnalyzedAt: Date,
        compatibility: String, // Tank mix compatibility notes
        restrictions: String, // Label restrictions summary
        rotationalCrops: String, // Rotational restrictions
        bufferZones: String, // Buffer zone requirements
        ppeRequired: String, // PPE requirements
        modesOfAction: [String], // List of MOA groups
        resistanceManagement: String, // Resistance management notes
        warnings: [String], // Any warnings or cautions
        fullAnalysis: String // Complete analysis text
    },

    // Auto-generated restriction fields
    groundType: String, // Description of best ground/soil conditions for this mix
    rotationRestrictions: String, // Combined crop rotation restrictions from all chemicals
    grazingRestrictions: String, // Combined grazing/forage restrictions from all chemicals

    // Ratings and popularity
    totalRatings: { type: Number, default: 0 },
    averageRating: { type: Number, default: 0 },
    totalViews: { type: Number, default: 0 },
    totalOrders: { type: Number, default: 0 }, // Times ingredients were ordered

    // Tags for searchability
    tags: [String], // e.g., ["waterhemp", "marestail", "burndown", "no-till"]

    // Status
    status: {
        type: String,
        enum: ['draft', 'published', 'archived'],
        default: 'draft'
    },
    isPublic: { type: Boolean, default: true }, // Visible to other farmers
    isFeatured: { type: Boolean, default: false }, // Admin can feature top recipes

    // Timestamps
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now },
    publishedAt: Date
});

// Indexes for searching
chemicalMixSchema.index({ crop: 1, timing: 1 });
chemicalMixSchema.index({ status: 1, isPublic: 1 });
chemicalMixSchema.index({ averageRating: -1 });
chemicalMixSchema.index({ totalOrders: -1 });
chemicalMixSchema.index({ tags: 1 });
chemicalMixSchema.index({ createdBy: 1 });
chemicalMixSchema.index({ slug: 1 });
chemicalMixSchema.index({ name: 'text', description: 'text', story: 'text', tags: 'text' });

// Generate slug before save
chemicalMixSchema.pre('save', function(next) {
    if (this.isModified('name') || !this.slug) {
        // Create URL-friendly slug
        let slug = this.name
            .toLowerCase()
            .replace(/[^a-z0-9]+/g, '-')
            .replace(/^-|-$/g, '');
        // Add random suffix for uniqueness
        slug = `${slug}-${Math.random().toString(36).substring(2, 8)}`;
        this.slug = slug;
    }
    this.updatedAt = new Date();
    next();
});

const ChemicalMix = mongoose.model('ChemicalMix', chemicalMixSchema);

// Chemical Mix Rating Model
const chemicalMixRatingSchema = new mongoose.Schema({
    mixId: { type: mongoose.Schema.Types.ObjectId, ref: 'ChemicalMix', required: true },
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },

    // Rating (1-5 stars)
    rating: { type: Number, required: true, min: 1, max: 5 },

    // Optional review
    review: String,

    // Their results
    usedOnCrop: String,
    usedOnAcres: Number,
    yieldResult: Number,
    yieldUnit: String,
    wouldRecommend: { type: Boolean, default: true },

    // Did they modify it?
    madeModifications: { type: Boolean, default: false },
    modifications: String, // What they changed

    // Photos of their results
    images: [{
        url: String,
        caption: String
    }],

    // Helpful votes
    helpfulVotes: { type: Number, default: 0 },

    createdAt: { type: Date, default: Date.now }
});

// One rating per user per mix
chemicalMixRatingSchema.index({ mixId: 1, userId: 1 }, { unique: true });
chemicalMixRatingSchema.index({ mixId: 1, rating: -1 });

const ChemicalMixRating = mongoose.model('ChemicalMixRating', chemicalMixRatingSchema);

// Helper: Update mix rating averages
async function updateMixRatingStats(mixId) {
    const stats = await ChemicalMixRating.aggregate([
        { $match: { mixId: new mongoose.Types.ObjectId(mixId) } },
        { $group: {
            _id: '$mixId',
            averageRating: { $avg: '$rating' },
            totalRatings: { $sum: 1 }
        }}
    ]);

    if (stats.length > 0) {
        await ChemicalMix.findByIdAndUpdate(mixId, {
            averageRating: Math.round(stats[0].averageRating * 10) / 10,
            totalRatings: stats[0].totalRatings
        });
    }
}

// Helper: Generate invoice number
async function generateInvoiceNumber() {
    const year = new Date().getFullYear();
    const seq = await nextSequence(`invoice-${year}`);
    return `INV-${year}-${String(seq).padStart(5, '0')}`;
}

// Helper: Generate credit note number (CN-YYYY-NNNNN)
async function generateCreditNoteNumber() {
    const year = new Date().getFullYear();
    const seq = await nextSequence(`creditNote-${year}`);
    return `CN-${year}-${String(seq).padStart(5, '0')}`;
}

// Helper: Generate program-quote number. Same atomic sequence pattern as
// invoices so concurrent quote creations never collide on the unique index.
async function generateQuoteNumber() {
    const year = new Date().getFullYear();
    const seq = await nextSequence(`programQuote-${year}`);
    return `PQ-${year}-${String(seq).padStart(5, '0')}`;
}

// Auto-generate an Invoice record when an order transitions to paid.
// Fires from the Stripe webhook (payment_intent.succeeded / charge.succeeded)
// and from the admin check-received route. Idempotent - one invoice per order.
// Never throws - logs and returns null on failure so it can't break the
// payment confirmation flow.
// Set the bidirectional order -> invoice link (the cart -> sale transition).
// invoice.orderId already points at the order; this sets order.invoiceId back.
// Idempotent and best-effort: a link failure must never break invoicing.
async function linkOrderToInvoice(order, invoice) {
    try {
        if (!order || !invoice) return;
        if (order.invoiceId && order.invoiceId.toString() === invoice._id.toString()) return;
        order.invoiceId = invoice._id;
        if (!order.invoicedAt) order.invoicedAt = new Date();
        await order.save();
    } catch (e) {
        console.error(`linkOrderToInvoice failed for order ${order?._id}:`, e.message);
    }
}

async function autoGenerateInvoiceForPaidOrder(order) {
    try {
        if (!order) return null;
        if (order.paymentStatus !== 'paid') {
            console.log(`autoGenerateInvoice: skipping ${order._id} - paymentStatus=${order.paymentStatus}`);
            return null;
        }

        // Idempotency - one invoice per order. Backfill the back-link if missing.
        const existing = await Invoice.findOne({ orderId: order._id });
        if (existing) {
            await linkOrderToInvoice(order, existing);
            return existing;
        }

        // Detect which order collection this is (ChemicalOrder vs legacy Order)
        const isChemicalOrder = order.constructor?.modelName === 'ChemicalOrder'
            || (typeof order.orderNumber === 'string' && order.orderNumber.startsWith('CO-'));

        const customer = await User.findById(order.userId).lean();
        if (!customer) {
            console.error(`autoGenerateInvoice: customer not found for order ${order._id}`);
            return null;
        }

        const invoiceNumber = await generateInvoiceNumber();

        let invoiceItems = [];
        let subtotal = 0;
        let total = 0;
        let orderNumber = '';

        if (isChemicalOrder) {
            // Enrich items with catalog cost/margin data
            const chemicalIds = (order.items || []).map(i => i.chemicalId).filter(Boolean);
            const chemicalsMap = {};
            if (chemicalIds.length > 0) {
                const chems = await Chemical.find({ _id: { $in: chemicalIds } }).lean();
                chems.forEach(c => { chemicalsMap[c._id.toString()] = c; });
            }

            invoiceItems = (order.items || []).map(item => {
                const chem = item.chemicalId ? chemicalsMap[item.chemicalId.toString()] : null;
                const costPrice = chem?.costPrice || 0;
                const adminPrice = chem?.adminPrice || 0;
                const unitPrice = item.unitPrice || item.pricePerUnit || chem?.sellPrice || 0;
                const qty = item.quantity || 0;
                // C3a: compute totalPrice + margin in Decimal, write back as Number
                // (cents-precision for totalPrice, per-unit precision for margin since
                // margin is per-unit dollars × qty).
                const totalPriceDec = new Decimal(qty).times(unitPrice);
                const marginDec = new Decimal(unitPrice).minus(costPrice).times(qty);
                return {
                    productName: item.productName,
                    description: `${item.packSize || ''} ${item.unit || ''}`.trim(),
                    packSize: item.packSize,
                    unit: item.unit,
                    unitsPerPack: chem?.unitsPerPack || 1,
                    quantity: qty,
                    packQuantity: item.packQuantity || (chem?.unitsPerPack ? Math.ceil(qty / chem.unitsPerPack) : qty),
                    unitPrice,
                    costPrice,
                    adminPrice,
                    totalPrice: Number(totalPriceDec.toFixed(2)),
                    margin: Number(marginDec.toFixed(4)),
                };
            });
            subtotal = order.subtotal || 0;
            total = order.total || subtotal;
            orderNumber = order.orderNumber || '';
        } else {
            // Legacy Order model has chemicals/seeds/pivotBio arrays
            (order.chemicals || []).forEach(chem => {
                invoiceItems.push({
                    productName: chem.name,
                    description: `${chem.packageSize} ${chem.packageUnit}`,
                    packSize: `${chem.packageSize}`,
                    unit: chem.packageUnit,
                    quantity: chem.packagesNeeded,
                    unitPrice: chem.pricePerPackage,
                    totalPrice: chem.totalPrice
                });
            });
            (order.seeds || []).forEach(seed => {
                invoiceItems.push({
                    productName: seed.name,
                    description: `${seed.crop} seed`,
                    packSize: 'bag',
                    unit: 'bags',
                    quantity: seed.bagsNeeded,
                    unitPrice: seed.pricePerBag,
                    totalPrice: seed.totalPrice
                });
            });
            (order.pivotBio || []).forEach(pb => {
                invoiceItems.push({
                    productName: pb.product,
                    description: 'PivotBio',
                    packSize: 'unit',
                    unit: 'units',
                    quantity: Math.ceil(pb.totalAmount),
                    unitPrice: pb.pricePerUnit,
                    totalPrice: pb.totalPrice
                });
            });
            subtotal = order.totalCost || Number(invoiceItems.reduce((sum, i) => sum.plus(new Decimal(i.totalPrice || 0)), new Decimal(0)).toFixed(2));
            total = subtotal;
            orderNumber = `ORD-${order._id.toString().slice(-8).toUpperCase()}`;
        }

        const invoice = new Invoice({
            invoiceNumber,
            customerId: customer._id,
            customerName: customer.name,
            customerEmail: customer.email,
            customerPhone: customer.phone,
            customerAddress: customer.address,
            orderId: order._id,
            orderNumber,
            representativeId: order.representativeId,
            items: invoiceItems,
            subtotal,
            discount: order.discount || 0,
            total,
            amountPaid: total,
            amountDue: 0,
            paymentStatus: 'paid',
            paymentMethod: order.paymentMethod,
            paymentDate: order.paidAt || new Date(),
            paidAt: order.paidAt || new Date(),
            stripePaymentIntentId: order.stripePaymentIntentId || null,
            status: 'paid',
            invoiceDate: new Date(),
            dueDate: new Date(Date.now() + 30 * 24 * 60 * 60 * 1000),
            createdBy: order.createdBy || order.representativeId || null
        });

        await invoice.save();
        await linkOrderToInvoice(order, invoice);
        console.log(`Invoice ${invoice.invoiceNumber} auto-generated for order ${order._id}`);
        return invoice;
    } catch (err) {
        console.error(`autoGenerateInvoice error for order ${order?._id}:`, err.message);
        return null;
    }
}

// ============ RUP SALE RECORD AUTO-CREATION (I5) ============
// Colorado + FIFRA require a record of every Restricted Use Pesticide sale to a
// licensed applicator, maintained for at least 2 years. Lifecycle:
//   order placed with RUP item -> RupSaleRecord(status='pending_verification')
//   payment clears            -> status='completed', saleDate = payment date
//   order cancelled/archived  -> status='cancelled' (never deleted - audit trail)
// Detection is always via the Chemical.isRestrictedUse schema field.

// Helper: return [{item, chemical}] pairs for every RUP item on an order
async function getRupItemsForOrder(order) {
    if (!order?.items?.length) return [];
    const chemicalIds = order.items.map(i => i.chemicalId).filter(Boolean);
    if (chemicalIds.length === 0) return [];
    const rupChems = await Chemical.find({
        _id: { $in: chemicalIds },
        isRestrictedUse: true
    }).lean();
    if (rupChems.length === 0) return [];
    const rupChemMap = {};
    rupChems.forEach(c => { rupChemMap[c._id.toString()] = c; });
    return order.items
        .filter(i => i.chemicalId && rupChemMap[i.chemicalId.toString()])
        .map(i => ({ item: i, chemical: rupChemMap[i.chemicalId.toString()] }));
}

// Auto-create RupSaleRecord(s) for every RUP item on an order.
// Idempotent - skips any (orderId, chemicalId) pair that already has a non-cancelled record.
// Never throws - logs and returns on failure.
async function autoCreateRupRecordsForOrder(order, opts = {}) {
    try {
        if (!order) return [];
        const status = opts.status || 'pending_verification';
        const rupPairs = await getRupItemsForOrder(order);
        if (rupPairs.length === 0) return [];

        const customer = await User.findById(order.userId).lean();
        if (!customer) {
            console.error(`autoCreateRupRecords: customer not found for order ${order._id}`);
            return [];
        }

        const created = [];
        for (const { item, chemical } of rupPairs) {
            // Idempotency - one active record per (orderId, chemicalId)
            const existing = await RupSaleRecord.findOne({
                orderId: order._id,
                chemicalId: chemical._id,
                status: { $ne: 'cancelled' }
            });
            if (existing) continue;

            // Pick whichever license the customer has verified (private or commercial)
            const hasPrivate = customer.privateApplicatorLicense?.hasLicense;
            const license = hasPrivate
                ? customer.privateApplicatorLicense
                : customer.commercialApplicatorLicense;
            const licenseType = hasPrivate ? 'private' : 'commercial';

            if (!license?.licenseNumber || !license?.state) {
                // Should not happen - validateRupCompliance blocks orders without a valid license.
                // If we're here, something upstream is broken - log and skip this item.
                console.warn(`autoCreateRupRecords: customer ${customer._id} missing license data - skipping ${chemical.productName}`);
                continue;
            }

            const totalUnits = (item.quantity || 0) * (chemical.unitsPerPack || 1);
            const unitPrice = item.unitPrice || chemical.sellPrice || 0;
            const totalAmount = Number(new Decimal(totalUnits).times(unitPrice).toFixed(2));
            const requiredCerts = chemical.requiredCertifications || [];

            const record = new RupSaleRecord({
                saleDate: new Date(),
                orderNumber: order.orderNumber,
                orderId: order._id,
                sellerId: order.representativeId || order.createdBy,
                sellerName: order.representativeName || '',
                purchaserId: customer._id,
                purchaserName: customer.name,
                purchaserAddress: customer.address || {},
                purchaserPhone: customer.phone,
                purchaserEmail: customer.email,
                applicatorLicenseType: licenseType,
                applicatorLicenseNumber: license.licenseNumber,
                applicatorLicenseState: license.state,
                applicatorLicenseExpiration: license.expirationDate,
                applicatorCertificationCategories: license.certificationCategories || [],
                licenseVerificationMethod: 'document_on_file',
                licenseVerifiedBy: license.verifiedBy,
                licenseVerifiedAt: license.verifiedAt,
                licenseDocumentUrl: license.licenseDocumentUrl,
                chemicalId: chemical._id,
                productName: chemical.productName,
                epaRegistrationNumber: chemical.epaRegistrationNumber || 'UNKNOWN',
                activeIngredient: Array.isArray(chemical.activeIngredients) ? chemical.activeIngredients[0] : '',
                signalWord: chemical.signalWord,
                quantity: totalUnits,
                unit: chemical.unit,
                packSize: chemical.packSize,
                totalAmount,
                paraquatCertRequired: requiredCerts.includes('paraquat_training'),
                paraquatCertVerified: customer.paraquatCertification?.completed === true,
                paraquatCertNumber: customer.paraquatCertification?.certificateNumber,
                paraquatCertDate: customer.paraquatCertification?.completionDate,
                dicambaCertRequired: requiredCerts.includes('dicamba_training'),
                dicambaCertVerified: customer.dicambaCertification?.completed === true,
                dicambaCertYear: customer.dicambaCertification?.trainingYear,
                status,
                createdBy: order.createdBy || order.representativeId || null
            });

            await record.save();
            created.push(record);
            console.log(`RupSaleRecord created (${status}) for order ${order._id} product ${chemical.productName}`);
        }
        return created;
    } catch (err) {
        console.error(`autoCreateRupRecords error for order ${order?._id}:`, err.message);
        return [];
    }
}

// Promote pending_verification records to completed once payment clears.
// If no pending records exist but the order has RUP items (e.g., record creation
// previously failed), create them directly as 'completed' so we never ship RUP
// product without a record.
async function promoteRupRecordsToCompleted(order) {
    try {
        if (!order?._id) return;
        const result = await RupSaleRecord.updateMany(
            { orderId: order._id, status: 'pending_verification' },
            { $set: { status: 'completed', saleDate: order.paidAt || new Date(), updatedAt: new Date() } }
        );
        if (result.modifiedCount > 0) {
            console.log(`RupSaleRecords promoted to completed for order ${order._id}: ${result.modifiedCount}`);
            return;
        }
        // No pending records - fallback: create as completed if RUP items exist on this order
        const rupPairs = await getRupItemsForOrder(order);
        if (rupPairs.length > 0) {
            await autoCreateRupRecordsForOrder(order, { status: 'completed' });
        }
    } catch (err) {
        console.error(`promoteRupRecords error for order ${order?._id}:`, err.message);
    }
}

// Cancel any non-cancelled records tied to this order. Never delete - audit trail.
async function cancelRupRecordsForOrder(order) {
    try {
        if (!order?._id) return;
        const result = await RupSaleRecord.updateMany(
            { orderId: order._id, status: { $ne: 'cancelled' } },
            { $set: { status: 'cancelled', updatedAt: new Date() } }
        );
        if (result.modifiedCount > 0) {
            console.log(`RupSaleRecords cancelled for order ${order._id}: ${result.modifiedCount}`);
        }
    } catch (err) {
        console.error(`cancelRupRecords error for order ${order?._id}:`, err.message);
    }
}

// Helper: Update inventory when receiving a PO
async function receiveInventory({ chemicalId, productName, packSize, unit, quantity, unitCost, location, purchaseOrderId, poNumber, lotNumber, supplierName, userId, session }) {
    const invQuery = Inventory.findOne({ chemicalId, location: location || 'main' });
    if (session) invQuery.session(session);
    let inventory = await invQuery;

    if (!inventory) {
        inventory = new Inventory({
            chemicalId,
            productName,
            packSize,
            unit,
            location: location || 'main',
            quantityOnHand: 0,
            quantityReserved: 0,
            quantityAvailable: 0,
            averageCost: unitCost,
            lastCost: unitCost
        });
    }

    const previousQuantity = inventory.quantityOnHand;
    const newQuantity = previousQuantity + quantity;

    if (previousQuantity > 0 && inventory.averageCost > 0) {
        const totalOldValue = Number(new Decimal(previousQuantity).times(inventory.averageCost).toFixed(4));
        const totalNewValue = Number(new Decimal(quantity).times(unitCost).toFixed(4));
        inventory.averageCost = (totalOldValue + totalNewValue) / newQuantity;
    } else {
        inventory.averageCost = unitCost;
    }

    inventory.quantityOnHand = newQuantity;
    inventory.quantityAvailable = newQuantity - inventory.quantityReserved;
    inventory.lastCost = unitCost;
    inventory.lastReceivedDate = new Date();
    inventory.updatedAt = new Date();

    await inventory.save({ session });

    const batch = new InventoryBatch({
        chemicalId,
        productName,
        packSize,
        unit,
        poNumber: poNumber || 'UNTRACKED',
        poId: purchaseOrderId,
        lotNumber: lotNumber || '',
        quantityReceived: quantity,
        quantityRemaining: quantity,
        costPerUnit: unitCost,
        totalCost: Number(new Decimal(quantity).times(unitCost).toFixed(2)),
        location: location || 'main',
        supplierName: supplierName || '',
        status: 'active',
        receivedDate: new Date()
    });

    await batch.save({ session });

    const transaction = new InventoryTransaction({
        inventoryId: inventory._id,
        chemicalId,
        productName,
        type: 'receive',
        quantityChange: quantity,
        previousQuantity,
        newQuantity,
        unitCost,
        totalCost: Number(new Decimal(quantity).times(unitCost).toFixed(2)),
        referenceType: 'PurchaseOrder',
        referenceId: purchaseOrderId,
        referenceNumber: poNumber,
        location: location || 'main',
        createdBy: userId
    });

    await transaction.save({ session });

    // Auto-update product cost when new batch arrives at a different price
    const chemQuery = Chemical.findById(chemicalId);
    if (session) chemQuery.session(session);
    const chemical = await chemQuery;
    if (chemical) {
        // Clear speculation flag on any PO receive — price is now confirmed
        if (chemical.priceIsSpeculated === true) {
            chemical.priceIsSpeculated = false;
            chemical.priceDate = new Date();
            chemical.updatedAt = new Date();
            await chemical.save({ session });
            console.log(`Speculation cleared: ${productName} — PO ${poNumber || 'manual'} landed`);
        }

        // Audit finding F fix (2026-11-29): previously this auto-rewrote
        // sellPrice/adminPrice on every PO receive. A single miskeyed cost
        // or freight re-bill would silently jump retail across the system,
        // change per-order commissions mid-flight, and could violate the
        // 95% sale floor on active sale items. New rules:
        //   1. costPrice always updates to reflect the most recent invoice
        //      (that is literally what COGS is).
        //   2. adminPrice/sellPrice ONLY update when the cost delta is
        //      modest (≤15% change) AND the product is NOT currently on
        //      sale. A larger jump or an onSale product writes to
        //      ChemicalPriceHistory as pendingReview — admin must confirm
        //      in the Pricing tab before retail moves.
        //   3. Every change, applied or pending, is logged to
        //      ChemicalPriceHistory.
        if (unitCost !== chemical.costPrice) {
            const oldCost = Number(chemical.costPrice) || 0;
            const newCost = Number(unitCost) || 0;
            const costDeltaPct = oldCost > 0 ? Math.abs(newCost - oldCost) / oldCost : 1;
            const onSaleLock = !!chemical.onSale;
            const shouldAutoUpdate = costDeltaPct <= 0.15 && !onSaleLock;

            chemical.costPrice = newCost;
            chemical.priceDate = new Date();
            chemical.updatedAt = new Date();

            let newAdminPrice = chemical.adminPrice;
            let newSellPrice = chemical.sellPrice;
            let noteSuffix;
            if (shouldAutoUpdate) {
                newAdminPrice = Math.round((newCost + (chemical.adminMarginDollars || 0)) * 100) / 100;
                newSellPrice = Math.round((newAdminPrice + (chemical.marginDollars || 0)) * 100) / 100;
                chemical.adminPrice = newAdminPrice;
                chemical.sellPrice = newSellPrice;
                chemical.margin = newSellPrice > 0 ? Math.round(((newSellPrice - newCost) / newSellPrice) * 10000) / 100 : 0;
                noteSuffix = `Auto-applied: margins unchanged, retail $${newSellPrice.toFixed(2)}.`;
            } else {
                const reasons = [];
                if (costDeltaPct > 0.15) reasons.push(`cost delta ${(costDeltaPct * 100).toFixed(1)}% exceeds 15% auto-apply threshold`);
                if (onSaleLock) reasons.push('product is currently on sale (retail locked while onSale=true)');
                noteSuffix = `PENDING ADMIN REVIEW — ${reasons.join('; ')}. costPrice updated; adminPrice/sellPrice NOT touched. Confirm in Products → Pricing.`;
            }
            await chemical.save({ session });

            await ChemicalPriceHistory.create([{
                chemicalId: chemical._id,
                productName: chemical.productName,
                sourceSupplier: chemical.sourceSupplier,
                packSize: chemical.packSize,
                unit: chemical.unit,
                costPrice: newCost,
                previousCostPrice: oldCost,
                adminPrice: newAdminPrice,
                sellPrice: newSellPrice,
                priceVersion: `PO-${poNumber || 'manual'}`,
                notes: `Cost $${oldCost.toFixed(2)} → $${newCost.toFixed(2)} via ${poNumber || 'receive'}. ${noteSuffix}`
            }], { session });

            console.log(`Price ${shouldAutoUpdate ? 'auto-updated' : 'PENDING REVIEW'}: ${productName} cost $${oldCost.toFixed(2)} → $${newCost.toFixed(2)}${shouldAutoUpdate ? `, sell $${newSellPrice.toFixed(2)}` : ' (retail unchanged, needs admin confirm)'}`);
        }
    }

    return { inventory, transaction, batch };
}

// Helper: Deduct inventory when fulfilling an order.
// CRITICAL FIX (audit finding B, 2026-11-29): previously this only decremented
// quantityOnHand and recomputed quantityAvailable = onHand - reserved — without
// ever lowering quantityReserved. Every delivered order that was reserved first
// left a permanent ghost reservation. Over time quantityReserved drifted high,
// quantityAvailable went negative, and new orders got refused ("Insufficient
// inventory") even when shelves were full. Now we ALSO release the reservation
// (bounded by what's actually reserved — some paths may deduct without a prior
// reserve, e.g. direct-sale, and shouldn't go negative).
async function deductInventory({ chemicalId, quantity, location, orderId, orderNumber, userId, notes, session }) {
    const invQuery = Inventory.findOne({ chemicalId, location: location || 'main' });
    if (session) invQuery.session(session);
    const inventory = await invQuery;

    if (!inventory) {
        throw new Error(`No inventory found for product at location ${location || 'main'}`);
    }

    // Overcheck uses onHand (not available) because the reservation is almost
    // always our own — we're about to release it. Oversell throws loudly instead
    // of silently clamping at zero so the problem shows up in the audit log.
    if (inventory.quantityOnHand < quantity) {
        throw new Error(`OVERSELL: Cannot deduct ${quantity} ${inventory.unit || 'units'} of ${inventory.productName} from ${location || 'main'} — only ${inventory.quantityOnHand} on hand.`);
    }

    const previousQuantity = inventory.quantityOnHand;
    const newQuantity = previousQuantity - quantity;
    const prevReserved = Number(inventory.quantityReserved) || 0;
    const releaseQty = Math.min(quantity, prevReserved); // can't release more than reserved

    inventory.quantityOnHand = newQuantity;
    inventory.quantityReserved = prevReserved - releaseQty;
    inventory.quantityAvailable = newQuantity - inventory.quantityReserved;
    inventory.lastSoldDate = new Date();
    inventory.updatedAt = new Date();

    await inventory.save({ session });

    // Create transaction record
    const transaction = new InventoryTransaction({
        inventoryId: inventory._id,
        chemicalId,
        productName: inventory.productName,
        type: 'sale',
        quantityChange: -quantity,
        previousQuantity,
        newQuantity,
        unitCost: inventory.averageCost,
        totalCost: quantity * inventory.averageCost,
        referenceType: 'ChemicalOrder',
        referenceId: orderId,
        referenceNumber: orderNumber,
        location: location || 'main',
        notes,
        createdBy: userId
    });

    await transaction.save({ session });

    return { inventory, transaction };
}

// Helper: pick the best warehouse location to sell from.
// Audit finding D (2026-11-29): the sell/reserve/release paths all hardcoded
// `location: 'main'`, meaning Ty's $208k in Otis would never decrement on
// sale — reserveInventory would auto-create a zero-qty main record and go
// negative. This resolver scans all Inventory docs for the chemical and
// picks the one with enough available stock, preferring locations in a
// stable order so the same product always ships from the same shelf
// until it runs out.
//
// Returns the chosen location string. If an explicit `hintedLocation` has
// enough stock, it wins. If no location has enough on its own, we fall back
// to the one with the most available (even if insufficient — the caller's
// downstream oversell warning handles that), and ultimately to main.
//
// Preference order: hinted > main > otis > haxtun > (any other) > main.
const LOCATION_PREF = ['main', 'otis', 'haxtun'];
async function _resolveSellLocation({ chemicalId, quantity, hintedLocation, session }) {
    const q = Inventory.find({ chemicalId })
        .select('location quantityOnHand quantityReserved quantityAvailable')
        .lean();
    if (session) q.session(session);
    const rows = await q;
    if (!rows.length) return hintedLocation || 'main';

    const available = (r) => Math.max(0, (Number(r.quantityOnHand) || 0) - (Number(r.quantityReserved) || 0));

    if (hintedLocation) {
        const hinted = rows.find(r => r.location === hintedLocation);
        if (hinted && available(hinted) >= quantity) return hintedLocation;
    }
    // Pref order
    for (const loc of LOCATION_PREF) {
        const row = rows.find(r => r.location === loc);
        if (row && available(row) >= quantity) return loc;
    }
    // Any other location with enough
    const other = rows.find(r => !LOCATION_PREF.includes(r.location) && available(r) >= quantity);
    if (other) return other.location;
    // Nothing has enough — pick the one with the most available.
    rows.sort((a, b) => available(b) - available(a));
    return rows[0]?.location || hintedLocation || 'main';
}

// Helper: Reserve inventory when an order is placed/updated.
// CRITICAL FIX (audit finding E, 2026-11-29): previously this blindly added to
// quantityReserved with no availability check — any flow could reserve more
// than existed, pushing quantityAvailable negative and leaving orphan reservations
// when downstream deduct threw. Now we validate up front; the caller gets a
// clear INSUFFICIENT_INVENTORY error rather than a time-bomb reservation.
// Note on races: for multi-instance Render deploys, callers should wrap this
// in a transaction OR switch to findOneAndUpdate with a $gte guard. This helper
// is best-effort serialization only.
async function reserveInventory({ chemicalId, quantity, location, orderId, orderNumber, userId, notes, session, allowOverreserve = false }) {
    const invQuery = Inventory.findOne({ chemicalId, location: location || 'main' });
    if (session) invQuery.session(session);
    let inventory = await invQuery;

    if (!inventory) {
        const chemQuery = Chemical.findById(chemicalId);
        if (session) chemQuery.session(session);
        const chemical = await chemQuery;
        inventory = new Inventory({
            chemicalId,
            productName: chemical?.productName || 'Unknown Product',
            packSize: chemical?.packSize || '',
            unit: chemical?.unit || 'units',
            location: location || 'main',
            quantityOnHand: 0,
            quantityReserved: 0,
            quantityAvailable: 0,
            averageCost: 0,
            lastCost: 0
        });
    }

    const previousReserved = inventory.quantityReserved || 0;
    const onHand = Number(inventory.quantityOnHand) || 0;
    const available = onHand - previousReserved;

    // Availability guard — only skipped when the caller explicitly opts in
    // (allowOverreserve). Useful for order-edit flows where a prior reservation
    // is being replaced. Everywhere else, reserving more than exists is a bug.
    if (!allowOverreserve && available < quantity) {
        const err = new Error(`INSUFFICIENT_INVENTORY: cannot reserve ${quantity} ${inventory.unit || 'units'} of ${inventory.productName} at ${location || 'main'} — only ${available} available (${onHand} on hand, ${previousReserved} already reserved).`);
        err.code = 'INSUFFICIENT_INVENTORY';
        err.productName = inventory.productName;
        err.location = location || 'main';
        err.requested = quantity;
        err.available = available;
        throw err;
    }

    inventory.quantityReserved = previousReserved + quantity;
    inventory.quantityAvailable = onHand - inventory.quantityReserved;
    inventory.updatedAt = new Date();

    await inventory.save({ session });

    const transaction = new InventoryTransaction({
        inventoryId: inventory._id,
        chemicalId,
        productName: inventory.productName,
        type: 'reserve',
        quantityChange: quantity,
        previousQuantity: previousReserved,
        newQuantity: inventory.quantityReserved,
        unitCost: inventory.averageCost || 0,
        totalCost: quantity * (inventory.averageCost || 0),
        referenceType: 'ChemicalOrder',
        referenceId: orderId,
        referenceNumber: orderNumber,
        location: location || 'main',
        notes: notes || 'Inventory reserved for order',
        createdBy: userId
    });

    await transaction.save({ session });

    return { inventory, transaction };
}

// Helper: Release reserved inventory (order cancelled/modified)
async function releaseInventory({ chemicalId, quantity, location, orderId, orderNumber, userId, notes }) {
    const inventory = await Inventory.findOne({ chemicalId, location: location || 'main' });

    if (!inventory) {
        // No inventory to release from
        return null;
    }

    const previousReserved = inventory.quantityReserved || 0;
    const releaseQty = Math.min(quantity, previousReserved); // Can't release more than reserved

    inventory.quantityReserved = previousReserved - releaseQty;
    inventory.quantityAvailable = inventory.quantityOnHand - inventory.quantityReserved;
    inventory.updatedAt = new Date();

    await inventory.save();

    // Create transaction record for audit trail
    const transaction = new InventoryTransaction({
        inventoryId: inventory._id,
        chemicalId,
        productName: inventory.productName,
        type: 'release',
        quantityChange: -releaseQty,
        previousQuantity: previousReserved,
        newQuantity: inventory.quantityReserved,
        unitCost: inventory.averageCost || 0,
        totalCost: releaseQty * (inventory.averageCost || 0),
        referenceType: 'ChemicalOrder',
        referenceId: orderId,
        referenceNumber: orderNumber,
        location: location || 'main',
        notes: notes || 'Inventory released from order',
        createdBy: userId
    });

    await transaction.save();

    return { inventory, transaction };
}

// Helper: Update order inventory reservations (handles item changes)
async function updateOrderInventory({ oldItems, newItems, orderId, orderNumber, location, userId }) {
    const changes = [];

    // Build maps of old and new quantities by chemicalId
    const oldQtyMap = new Map();
    const newQtyMap = new Map();

    (oldItems || []).forEach(item => {
        if (item.chemicalId) {
            const key = item.chemicalId.toString();
            oldQtyMap.set(key, (oldQtyMap.get(key) || 0) + (item.quantity || 0));
        }
    });

    (newItems || []).forEach(item => {
        if (item.chemicalId) {
            const key = item.chemicalId.toString();
            newQtyMap.set(key, (newQtyMap.get(key) || 0) + (item.quantity || 0));
        }
    });

    // Get all unique chemicalIds
    const allChemicalIds = new Set([...oldQtyMap.keys(), ...newQtyMap.keys()]);

    for (const chemicalId of allChemicalIds) {
        const oldQty = oldQtyMap.get(chemicalId) || 0;
        const newQty = newQtyMap.get(chemicalId) || 0;
        const diff = newQty - oldQty;

        if (diff > 0) {
            // Need to reserve more
            const result = await reserveInventory({
                chemicalId,
                quantity: diff,
                location,
                orderId,
                orderNumber,
                userId,
                notes: `Order updated: reserved ${diff} more units`
            });
            changes.push({ chemicalId, action: 'reserve', quantity: diff, result });
        } else if (diff < 0) {
            // Need to release some
            const result = await releaseInventory({
                chemicalId,
                quantity: Math.abs(diff),
                location,
                orderId,
                orderNumber,
                userId,
                notes: `Order updated: released ${Math.abs(diff)} units`
            });
            changes.push({ chemicalId, action: 'release', quantity: Math.abs(diff), result });
        }
    }

    return changes;
}

// Helper: Generate next PO number
async function generatePONumber() {
    const year = new Date().getFullYear();
    const prefix = `PO-${year}-`;

    const lastPO = await PurchaseOrder.findOne({ poNumber: { $regex: `^${prefix}` } })
        .sort({ poNumber: -1 })
        .lean();

    let nextNum = 1;
    if (lastPO && lastPO.poNumber) {
        const lastNum = parseInt(lastPO.poNumber.split('-')[2], 10);
        if (!isNaN(lastNum)) {
            nextNum = lastNum + 1;
        }
    }

    return `${prefix}${String(nextNum).padStart(5, '0')}`;
}

// ============ INITIALIZE ADMIN USERS ============

async function initializeAdmins() {
    // slug: the string rep id ("kyle"/"ty"/...) the customer dropdown sends.
    // Stored on the distributor's User record so a customer's selected slug can
    // be resolved to this distributor's real _id at write time (attribution FK).
    const admins = [
        { name: 'Acre Profit Admin', email: 'contact@acreprofit.com', phone: '970-571-1015', role: 'superadmin' },
        { name: 'Kyle McConnell',    email: 'office@togoag.com',       phone: '970-571-1015', role: 'distributor', slug: 'kyle' },
        { name: 'Ty Mollohan',       email: 'tymollohan77@gmail.com',  phone: '970-520-2340', role: 'partner',     slug: 'ty' },
        { name: 'Chad Bamford',      email: 'ckbamford@yahoo.com',     phone: '970-520-3716', role: 'distributor', slug: 'chad' },
        { name: 'Seth Rolfs',        email: 'seth@acreprofit.com',     phone: '785-531-0680', role: 'distributor', slug: 'seth' },
        { name: 'Tyson',             email: 'fyeagllc@gmail.com',                             role: 'distributor', slug: 'tyson' }
    ];

    for (const admin of admins) {
        try {
            const existing = await User.findOne({ email: admin.email });
            if (!existing) {
                // New admin: random 12-char temp password, must-change flag on.
                // Temp is logged to the Render console - Kyle grabs it once and
                // distributes out-of-band. After first login the user changes it.
                const tempPassword = crypto.randomBytes(9).toString('base64').replace(/[+/=]/g, '').slice(0, 12);
                await User.create({
                    ...admin,
                    representativeId: admin.slug, // store the slug as the rep id (undefined for non-distributors)
                    password: tempPassword,
                    mustChangePassword: true
                });
                console.log(`[INITIAL PASSWORD] ${admin.email}: ${tempPassword} — MUST CHANGE ON FIRST LOGIN`);
                continue;
            }

            // Existing admin: sync the role, never touch the password or the
            // mustChangePassword flag. The initial flag migration was a one-shot
            // that's already run in production - running it every startup would
            // flip freshly-rotated admins BACK to mustChangePassword=true on
            // every Render restart, trapping them in a loop. Kyle confirmed
            // this bug in production. Future admins who need to be flagged
            // (e.g. compromised account) use POST /api/admin/users/:id/
            // force-password-change instead.
            const before = {
                role: existing.role,
                mustChangePassword: existing.mustChangePassword
            };
            let changed = false;

            if (existing.role !== admin.role) {
                existing.role = admin.role;
                changed = true;
            }

            // Additively backfill the rep slug onto existing distributor records
            // so slug -> _id resolution works for already-seeded distributors.
            if (admin.slug && existing.representativeId !== admin.slug) {
                existing.representativeId = admin.slug;
                changed = true;
            }

            if (changed) {
                await existing.save();
                const after = await User.findOne({ email: admin.email })
                    .select('role mustChangePassword')
                    .lean();
                console.log(`Admin ${admin.email}: role synced before=${JSON.stringify(before)} after=${JSON.stringify(after)}`);
            } else {
                console.log(`Admin ${admin.email}: OK (role=${existing.role}, mustChangePassword=${existing.mustChangePassword})`);
            }
        } catch (error) {
            console.error(`Admin ${admin.email} migration error:`, error.message);
        }
    }
}

// Seed Jabco Glyphosate Inventory (PO#2119 - 4,240 gal @ $13.25)
async function seedJabcoInventory() {
    try {
        // Check if batch already exists
        const existingBatch = await InventoryBatch.findOne({ lotNumber: 'jabco2119' });
        if (existingBatch) {
            console.log('Jabco inventory (jabco2119) already exists');
            return;
        }

        // Find or create the product
        let product = await Chemical.findOne({
            productName: 'XSATE Glyphosate 53.8%',
            packSize: '265 gal'
        });

        if (!product) {
            product = await Chemical.create({
                productName: 'XSATE Glyphosate 53.8%',
                packSize: '265 gal',
                unit: 'gal',
                unitsPerPack: 265,
                costPrice: 13.25,
                adminMarginDollars: 0,
                adminPrice: 13.25,
                marginDollars: 0,
                sellPrice: 13.25,
                category: 'herbicide',
                sourceSupplier: 'Jabco',
                epaRegistrationNumber: '89343-5',
                signalWord: 'CAUTION',
                notes: '5.4 lb/gal glyphosate - Xingfa USA',
                activeIngredients: [{ name: 'XSATE Glyphosate 53.8%', percentage: 53.8, poundsPerGallon: 5.4 }]
            });
            console.log('Created XSATE Glyphosate 53.8% product');
        } else {
            // Don't overwrite prices - set them in admin panel
            console.log('XSATE Glyphosate already exists - set margins in admin panel');
        }

        // Create inventory record
        let inventory = await Inventory.findOne({ chemicalId: product._id, location: 'main' });
        if (!inventory) {
            inventory = await Inventory.create({
                chemicalId: product._id,
                productName: 'XSATE Glyphosate 53.8%',
                packSize: '265 gal',
                unit: 'gal',
                location: 'main',
                quantityOnHand: 4240,
                quantityReserved: 0,
                quantityAvailable: 4240,
                averageCost: 13.25,
                lastCost: 13.25,
                lastReceivedDate: new Date('2026-03-09')
            });
        } else {
            // Update existing inventory
            inventory.quantityOnHand += 4240;
            inventory.quantityAvailable = inventory.quantityOnHand - inventory.quantityReserved;
            inventory.lastCost = 13.25;
            inventory.lastReceivedDate = new Date('2026-03-09');
            await inventory.save();
        }

        // Create batch record
        await InventoryBatch.create({
            chemicalId: product._id,
            productName: 'XSATE Glyphosate 53.8%',
            packSize: '265 gal',
            unit: 'gal',
            poNumber: 'JABCO-2119',
            lotNumber: 'jabco2119',
            quantityReceived: 4240,
            quantityRemaining: 4240,
            costPerUnit: 13.25,
            totalCost: 56180.00,
            location: 'main',
            supplierName: 'Jabco',
            status: 'active',
            receivedDate: new Date('2026-03-09')
        });

        // Create transaction record
        await InventoryTransaction.create({
            inventoryId: inventory._id,
            chemicalId: product._id,
            productName: 'XSATE Glyphosate 53.8%',
            type: 'receive',
            quantityChange: 4240,
            previousQuantity: 0,
            newQuantity: 4240,
            unitCost: 13.25,
            totalCost: 56180.00,
            referenceType: 'PurchaseOrder',
            referenceNumber: 'JABCO-2119',
            location: 'main',
            notes: 'Initial Jabco inventory - Sales Order #2119'
        });

        console.log('Seeded Jabco inventory: 4,240 gal XSATE Glyphosate @ $13.25/gal (lot: jabco2119)');
    } catch (error) {
        console.error('Error seeding Jabco inventory:', error.message);
    }
}

// Seed March 30, 2026 Purchase Orders (JABCO SO2129, Sims #103850, Sims #103849)
async function seedMarch2026PurchaseOrders() {
    try {
        // Check if already seeded
        const existingJabco = await PurchaseOrder.findOne({ poNumber: 'JABCO-SO2129' });
        const existingSims850 = await PurchaseOrder.findOne({ poNumber: 'SIMS-103850' });
        const existingSims849 = await PurchaseOrder.findOne({ poNumber: 'SIMS-103849' });

        if (existingJabco && existingSims850 && existingSims849) {
            console.log('March 2026 purchase orders already seeded');
            return;
        }

        // ============ JABCO SO2129 - Acre Profit LLC - 3/30/2026 ============
        if (!existingJabco) {
            // Find or create products for JABCO order
            const jabcoProducts = [
                {
                    productName: 'Meso 4SC',
                    packSize: '2x2.5 GL Case',
                    unit: 'gal',
                    unitsPerPack: 5,
                    qty: 720,
                    unitPrice: 45.75,
                    lineTotal: 32940.00,
                    category: 'herbicide'
                },
                {
                    productName: 'Flumioxazin 51% WDG',
                    packSize: '4x5 Lb Case',
                    unit: 'lb',
                    unitsPerPack: 20,
                    qty: 1440,
                    unitPrice: 14.00,
                    lineTotal: 20160.00,
                    category: 'herbicide'
                },
                {
                    productName: 'Sulfentrazone 39.6% SC',
                    packSize: '2x2.5 Gl Case',
                    unit: 'gal',
                    unitsPerPack: 5,
                    qty: 180,
                    unitPrice: 71.50,
                    lineTotal: 12870.00,
                    category: 'herbicide'
                },
                {
                    productName: 'Dicamba 49.8% SL',
                    packSize: '2x2.5 Gl Case',
                    unit: 'gal',
                    unitsPerPack: 5,
                    qty: 180,
                    unitPrice: 30.25,
                    lineTotal: 5445.00,
                    category: 'herbicide'
                },
                {
                    productName: 'Defy LV-6',
                    packSize: '2x2.5 Gl Case',
                    unit: 'gal',
                    unitsPerPack: 5,
                    qty: 180,
                    unitPrice: 28.90,
                    lineTotal: 5202.00,
                    category: 'herbicide'
                }
            ];

            const jabcoItems = [];
            for (const prod of jabcoProducts) {
                // Find or create the product
                let chemical = await Chemical.findOne({
                    productName: prod.productName,
                    packSize: prod.packSize
                });

                if (!chemical) {
                    chemical = await Chemical.create({
                        productName: prod.productName,
                        packSize: prod.packSize,
                        unit: prod.unit,
                        unitsPerPack: prod.unitsPerPack,
                        costPrice: prod.unitPrice,
                        adminMarginDollars: 0,
                        marginDollars: 0,
                        adminPrice: prod.unitPrice, // No margin until set by admin
                        sellPrice: prod.unitPrice, // No margin until set by admin
                        category: prod.category,
                        sourceSupplier: 'JABCO',
                        signalWord: 'CAUTION'
                    });
                }

                jabcoItems.push({
                    productName: prod.productName,
                    chemicalId: chemical._id,
                    packSize: prod.packSize,
                    unit: prod.unit,
                    quantityOrdered: prod.qty,
                    pricePerUnit: prod.unitPrice,
                    totalPrice: prod.lineTotal,
                    quantityAllocated: 0,
                    quantityRemaining: prod.qty
                });
            }

            await PurchaseOrder.create({
                poNumber: 'JABCO-SO2129',
                supplier: {
                    name: 'JABCO LLC',
                    contact: 'JABCO Sales'
                },
                items: jabcoItems,
                subtotal: 76617.00,
                freight: 0,
                totalCost: 76617.00,
                status: 'received',
                orderDate: new Date('2026-03-30'),
                notes: 'Billed to: Kyle McConnell'
            });

            console.log('Created JABCO SO2129 - $76,617.00 (5 products)');
        }

        // ============ Sims #103850 - Ty Mollohan - 3/30/2026 ============
        if (!existingSims850) {
            const simsProducts850 = [
                {
                    productName: 'Dicamba DMA (Tigris)',
                    packSize: '265 gal',
                    unit: 'gal',
                    unitsPerPack: 265,
                    qty: 1060,
                    unitPrice: 25.50,
                    lineTotal: 27030.00,
                    category: 'herbicide'
                },
                {
                    productName: 'LV6 De-Ester LV6 (Drexel)',
                    packSize: '265 gal',
                    unit: 'gal',
                    unitsPerPack: 265,
                    qty: 1060,
                    unitPrice: 22.75,
                    lineTotal: 24115.00,
                    category: 'herbicide'
                },
                {
                    productName: 'Anthem NXT',
                    packSize: '2x2.5 gal',
                    unit: 'gal',
                    unitsPerPack: 5,
                    qty: 90,
                    unitPrice: 430.00,
                    lineTotal: 38700.00,
                    category: 'herbicide'
                },
                {
                    productName: 'Mivum',
                    packSize: '8x16 oz',
                    unit: 'oz',
                    unitsPerPack: 128,
                    qty: 1600,
                    unitPrice: 2.25,
                    lineTotal: 3600.00,
                    category: 'herbicide'
                }
            ];

            const simsItems850 = [];
            for (const prod of simsProducts850) {
                let chemical = await Chemical.findOne({
                    productName: prod.productName,
                    packSize: prod.packSize
                });

                if (!chemical) {
                    chemical = await Chemical.create({
                        productName: prod.productName,
                        packSize: prod.packSize,
                        unit: prod.unit,
                        unitsPerPack: prod.unitsPerPack,
                        costPrice: prod.unitPrice,
                        adminMarginDollars: 0,
                        marginDollars: 0,
                        adminPrice: prod.unitPrice, // No margin until set by admin
                        sellPrice: prod.unitPrice, // No margin until set by admin
                        category: prod.category,
                        sourceSupplier: 'Sims Fertilizer & Chemical',
                        signalWord: 'CAUTION'
                    });
                }

                simsItems850.push({
                    productName: prod.productName,
                    chemicalId: chemical._id,
                    packSize: prod.packSize,
                    unit: prod.unit,
                    quantityOrdered: prod.qty,
                    pricePerUnit: prod.unitPrice,
                    totalPrice: prod.lineTotal,
                    quantityAllocated: 0,
                    quantityRemaining: prod.qty
                });
            }

            await PurchaseOrder.create({
                poNumber: 'SIMS-103850',
                supplier: {
                    name: 'Sims Fertilizer & Chemical',
                    contact: 'Sims Sales'
                },
                items: simsItems850,
                subtotal: 93445.00,
                freight: 0,
                totalCost: 93445.00,
                status: 'received',
                orderDate: new Date('2026-03-30'),
                notes: 'Billed to: Ty Mollohan'
            });

            console.log('Created Sims #103850 - $93,445.00 (4 products)');
        }

        // ============ Sims #103849 - Ty Mollohan - 3/30/2026 ============
        if (!existingSims849) {
            // Find or create Atrazine 4L Tote
            let atrazineTote = await Chemical.findOne({
                productName: 'Atrazine 4L',
                packSize: 'Tote'
            });

            if (!atrazineTote) {
                atrazineTote = await Chemical.create({
                    productName: 'Atrazine 4L',
                    packSize: 'Tote',
                    unit: 'gal',
                    unitsPerPack: 265, // Standard tote size
                    costPrice: 12.50,
                    adminMarginDollars: 0,
                    adminPrice: 12.50,
                    marginDollars: 0,
                    sellPrice: 12.50,
                    category: 'herbicide',
                    sourceSupplier: 'Sims Fertilizer & Chemical',
                    signalWord: 'CAUTION',
                    isRestrictedUse: true,
                    notes: 'Restricted Use Pesticide'
                });
            }

            await PurchaseOrder.create({
                poNumber: 'SIMS-103849',
                supplier: {
                    name: 'Sims Fertilizer & Chemical',
                    contact: 'Sims Sales'
                },
                items: [{
                    productName: 'Atrazine 4L',
                    chemicalId: atrazineTote._id,
                    packSize: 'Tote',
                    unit: 'gal',
                    quantityOrdered: 4240,
                    pricePerUnit: 12.50,
                    totalPrice: 53000.00,
                    quantityAllocated: 0,
                    quantityRemaining: 4240
                }],
                subtotal: 53000.00,
                freight: 0,
                totalCost: 53000.00,
                status: 'received',
                orderDate: new Date('2026-03-30'),
                notes: 'Billed to: Ty Mollohan'
            });

            console.log('Created Sims #103849 - $53,000.00 (Atrazine 4L Tote)');
        }

        console.log('March 2026 purchase orders seeded successfully. Total: $223,062.00');
    } catch (error) {
        console.error('Error seeding March 2026 purchase orders:', error.message);
    }
}

// Backfill inventory from all received POs that don't have inventory records yet
async function backfillInventoryFromPOs() {
    try {
        // Find all POs that are received or partially received
        const receivedPOs = await PurchaseOrder.find({
            status: { $in: ['received', 'partial_received'] }
        });

        if (receivedPOs.length === 0) {
            console.log('No received POs to backfill');
            return;
        }

        let totalBackfilled = 0;
        let ledgerEntriesCreated = 0;

        for (const po of receivedPOs) {
            // Check if this PO already has inventory batches
            const existingBatches = await InventoryBatch.find({ poId: po._id });
            if (existingBatches.length > 0) {
                continue; // Already has inventory records
            }

            // Also check by PO number
            const batchByNumber = await InventoryBatch.findOne({ poNumber: po.poNumber });
            if (batchByNumber) {
                continue;
            }

            console.log(`Backfilling inventory for PO ${po.poNumber}...`);

            for (const item of po.items) {
                let chemicalId = item.chemicalId;

                // Try to find chemical if not linked
                if (!chemicalId && item.productName) {
                    const chemical = await Chemical.findOne({
                        productName: { $regex: new RegExp(`^${item.productName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, 'i') }
                    });
                    if (chemical) {
                        chemicalId = chemical._id;
                        item.chemicalId = chemicalId;
                    }
                }

                if (!chemicalId) {
                    console.warn(`  Skipping item "${item.productName}" - no chemical ID found`);
                    continue;
                }

                const quantity = item.quantityOrdered;

                await receiveInventory({
                    chemicalId,
                    productName: item.productName,
                    packSize: item.packSize,
                    unit: item.unit,
                    quantity,
                    unitCost: item.pricePerUnit,
                    location: 'main',
                    purchaseOrderId: po._id,
                    poNumber: po.poNumber,
                    lotNumber: `backfill-${po.poNumber}`,
                    supplierName: po.supplier?.name || '',
                    userId: po.createdBy
                });

                totalBackfilled++;
                console.log(`  + ${item.productName}: ${quantity} ${item.unit}`);
            }

            // Update PO items with quantityReceived
            for (const item of po.items) {
                item.quantityReceived = item.quantityOrdered;
            }
            po.receivedDate = po.receivedDate || po.updatedAt || new Date();
            await po.save();

            // Create ledger entry for PO payment - figure out who paid
            const billedTo = po.notes || '';
            const billedToMatch = billedTo.match(/billed\s*to:\s*(.+)/i);
            if (billedToMatch) {
                const personName = billedToMatch[1].trim();
                // Find the rep by name
                const rep = await User.findOne({
                    name: { $regex: new RegExp(personName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i') },
                    role: { $in: ['distributor', 'admin', 'superadmin'] }
                });

                if (rep) {
                    // Check if ledger entry already exists for this PO
                    const existingLedger = await LedgerEntry.findOne({
                        referenceType: 'PurchaseOrder',
                        referenceId: po._id
                    });

                    if (!existingLedger) {
                        await createLedgerEntry({
                            representativeId: rep._id,
                            description: `PO ${po.poNumber} - ${po.supplier?.name || 'Supplier'} (${po.items.length} items)`,
                            amount: po.totalCost || po.subtotal || 0,
                            type: 'credit',
                            category: 'supplier_payment',
                            referenceType: 'PurchaseOrder',
                            referenceId: po._id,
                            notes: `${personName} paid supplier for inventory. AP owes ${personName}. ${billedTo}`
                        });
                        ledgerEntriesCreated++;
                        console.log(`  Ledger: AP owes ${personName} $${po.totalCost} for PO ${po.poNumber}`);
                    }
                }
            }
        }

        if (totalBackfilled > 0) {
            console.log(`Inventory backfill complete: ${totalBackfilled} items, ${ledgerEntriesCreated} ledger entries`);
        }
    } catch (error) {
        console.error('Error backfilling inventory:', error.message);
    }
}

// Seed Hydrovant inventory - 360 gal at $75/gal cost, paid by Kyle
async function seedHydrovantInventory() {
    try {
        // Check if already seeded
        const existingBatch = await InventoryBatch.findOne({ lotNumber: 'hydrovant-kyle-360' });
        if (existingBatch) {
            console.log('Hydrovant inventory already seeded');
            return;
        }

        // Find or create Hydrovant product
        let hydrovant = await Chemical.findOne({
            productName: { $regex: /^hydrovant$/i }
        });

        if (!hydrovant) {
            hydrovant = await Chemical.create({
                productName: 'Hydrovant fA',
                packSize: '2x2.5 gal',
                unit: 'gal',
                unitsPerPack: 5,
                costPrice: 75.00,
                adminMarginDollars: 0,
                adminPrice: 75.00,
                marginDollars: 0,
                sellPrice: 75.00,
                category: 'adjuvant',
                sourceSupplier: 'JABCO',
                signalWord: 'CAUTION',
                notes: 'Premium NIS, water conditioner & drift control',
                defaultRate: 0.1,
                rateUnit: '% v/v',
                availableForOrder: true
            });
            console.log('Created Hydrovant product');
        } else {
            // Update cost price if needed, but don't overwrite margins
            if (hydrovant.costPrice !== 75.00) {
                hydrovant.costPrice = 75.00;
                await hydrovant.save();
                console.log('Updated Hydrovant cost price');
            }
        }

        // Add to inventory
        await receiveInventory({
            chemicalId: hydrovant._id,
            productName: 'Hydrovant fA',
            packSize: hydrovant.packSize || '2x2.5 gal',
            unit: 'gal',
            quantity: 360,
            unitCost: 75.00,
            location: 'main',
            purchaseOrderId: null,
            poNumber: 'DIRECT-HYDROVANT',
            lotNumber: 'hydrovant-kyle-360',
            supplierName: 'JABCO',
            userId: null
        });

        console.log('Added Hydrovant inventory: 360 gal at $75/gal ($27,000 total)');

        // Create ledger entry for Kyle
        const kyle = await User.findOne({ email: 'office@togoag.com' });
        if (kyle) {
            const existingLedger = await LedgerEntry.findOne({
                referenceType: 'Manual',
                notes: { $regex: /hydrovant.*360/i }
            });

            if (!existingLedger) {
                await createLedgerEntry({
                    representativeId: kyle._id,
                    description: 'Hydrovant fA - 360 gal at $75.00/gal (direct purchase)',
                    amount: 27000.00,
                    type: 'credit',
                    category: 'supplier_payment',
                    referenceType: 'Manual',
                    notes: 'Kyle paid $27,000 for Hydrovant fA. AP owes Kyle.'
                });
                console.log('Ledger: AP owes Kyle $27,000 for Hydrovant fA');
            }
        } else {
            console.log('Warning: Could not find Kyle McConnell account for ledger entry');
        }
    } catch (error) {
        console.error('Error seeding Hydrovant inventory:', error.message);
    }
}

// Ensure correct ledger entries for all PO purchases
async function seedPOLedgerEntries() {
    try {
        // Map of PO numbers to who paid
        const poBilling = {
            'JABCO-SO2129': { email: 'office@togoag.com', name: 'Kyle McConnell' },
            'SIMS-103850': { email: 'tymollohan77@gmail.com', name: 'Ty Mollohan' },
            'SIMS-103849': { email: 'tymollohan77@gmail.com', name: 'Ty Mollohan' }
        };

        for (const [poNumber, billing] of Object.entries(poBilling)) {
            // Check if ledger entry already exists for this PO
            const existing = await LedgerEntry.findOne({
                description: { $regex: new RegExp(poNumber) }
            });
            if (existing) continue;

            const po = await PurchaseOrder.findOne({ poNumber });
            if (!po) continue;

            const rep = await User.findOne({ email: billing.email });
            if (!rep) {
                console.log(`Could not find ${billing.name} for PO ${poNumber} ledger entry`);
                continue;
            }

            // Also check if there's a PurchaseOrder reference entry from backfill
            const existingPORef = await LedgerEntry.findOne({
                referenceType: 'PurchaseOrder',
                referenceId: po._id
            });
            if (existingPORef) continue;

            const total = po.totalCost || po.subtotal || 0;
            if (total <= 0) continue;

            const itemSummary = po.items.map(i => `${i.productName} (${i.quantityOrdered} ${i.unit || ''})`).join(', ');

            await createLedgerEntry({
                representativeId: rep._id,
                description: `PO ${poNumber} - ${po.supplier?.name || 'Supplier'}`,
                amount: total,
                type: 'credit',
                category: 'supplier_payment',
                referenceType: 'PurchaseOrder',
                referenceId: po._id,
                notes: `${billing.name} paid supplier. AP owes ${billing.name}. Items: ${itemSummary}`
            });

            console.log(`Ledger: AP owes ${billing.name} $${total.toLocaleString()} for PO ${poNumber}`);
        }
    } catch (error) {
        console.error('Error seeding PO ledger entries:', error.message);
    }
}

// ============ SPRAY PROGRAMS DATA ============

const sprayPrograms = {
    corn: {
        '2-pass': {
            name: '2-Pass Corn Program',
            description: 'Pre-emergent + Post-emergent application',
            chemicals: [
                { name: 'XSATE Glyphosate 53.8%', defaultRate: 32, rateUnit: 'oz/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Atrazine 4L', defaultRate: 1.5, rateUnit: 'qt/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Metolachlor', defaultRate: 1.3, rateUnit: 'pt/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 }
            ]
        },
        '3-pass': {
            name: '3-Pass Corn Program',
            description: 'Burndown + Pre-emergent + Post-emergent application',
            chemicals: [
                { name: 'XSATE Glyphosate 53.8%', defaultRate: 32, rateUnit: 'oz/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Atrazine 4L', defaultRate: 2, rateUnit: 'qt/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Metolachlor', defaultRate: 1.5, rateUnit: 'pt/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: '2,4-D Amine', defaultRate: 1, rateUnit: 'pt/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 }
            ]
        }
    },
    soybeans: {
        '2-pass': {
            name: '2-Pass Soybean Program',
            description: 'Pre-emergent + Post-emergent application',
            chemicals: [
                { name: 'XSATE Glyphosate 53.8%', defaultRate: 32, rateUnit: 'oz/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Metribuzin', defaultRate: 0.5, rateUnit: 'lb/acre', packageSize: 50, packageUnit: 'lb', pricePerPackage: 0 }
            ]
        }
    },
    'dryland-corn': {
        'preplant': {
            name: 'Option 1 - Corn Preplant',
            description: '30 days pre-plant - wheat stubble with atrazine & valor',
            chemicals: [
                { name: 'XSATE Glyphosate 53.8%', defaultRate: 22, rateUnit: 'oz/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Flumioxazin 51% WDG', defaultRate: 3, rateUnit: 'oz/acre', packageSize: 5, packageUnit: 'lb', pricePerPackage: 0 },
                { name: 'Atrazine 4L', defaultRate: 1, rateUnit: 'lb/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Hydrovant fA', defaultRate: 0.1, rateUnit: '% v/v', packageSize: 2.5, packageUnit: 'gal', pricePerPackage: 0, isAdjuvant: true }
            ]
        },
        'post-plant-pre-emerge': {
            name: 'Option 2 - Corn Post Plant Pre-Emerge',
            description: 'Post plant pre-emerge - fall atrazine already applied',
            chemicals: [
                { name: 'XSATE Glyphosate 53.8%', defaultRate: 22, rateUnit: 'oz/acre', packageSize: 250, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Meso 4SC', defaultRate: 6, rateUnit: 'oz/acre', packageSize: 1, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Dicamba 49.8% SL', defaultRate: 4, rateUnit: 'oz/acre', packageSize: 2.5, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Anthem Max', defaultRate: 3, rateUnit: 'oz/acre', packageSize: 2.5, packageUnit: 'gal', pricePerPackage: 0 },
                { name: 'Hydrovant fA', defaultRate: 0.1, rateUnit: '% v/v', packageSize: 2.5, packageUnit: 'gal', pricePerPackage: 0, isAdjuvant: true }
            ]
        }
    }
};

// Seed Products
const seedProducts = {
    corn: {
        name: 'Corn Seed',
        rateUnit: 'seeds/acre',
        defaultRate: 32000,
        seedsPerBag: 80000,
        pricePerBag: 0
    },
    sorghum: {
        name: 'Sorghum Seed',
        rateUnit: 'seeds/acre',
        defaultRate: 50000,
        seedsPerBag: 600000,
        pricePerBag: 0
    },
    wheat: {
        name: 'Wheat Seed',
        rateUnit: 'lbs/acre',
        defaultRate: 90,
        lbsPerBag: 50,
        pricePerBag: 0
    },
    millet: {
        name: 'Millet Seed',
        rateUnit: 'lbs/acre',
        defaultRate: 25,
        lbsPerBag: 50,
        pricePerBag: 0
    },
    sorghum_sudan: {
        name: 'Sorghum Sudan Seed',
        rateUnit: 'lbs/acre',
        defaultRate: 30,
        lbsPerBag: 50,
        pricePerBag: 0
    }
};

// Pivot Bio Products
const pivotBioProducts = [
    {
        id: 'proven40',
        name: 'PROVEN 40',
        description: 'Nitrogen-fixing microbe for corn',
        infoUrl: 'https://www.pivotbio.com/proven-40',
        rateUnit: 'oz/acre',
        defaultRate: 3,
        pricePerUnit: 0
    },
    {
        id: 'return',
        name: 'RETURN',
        description: 'For small grains and cereals',
        infoUrl: 'https://www.pivotbio.com/return',
        rateUnit: 'oz/acre',
        defaultRate: 3,
        pricePerUnit: 0
    }
];

// Additional Products (standalone items)
const additionalProducts = {
    hydrovant: {
        id: 'hydrovant',
        name: 'Hydrovant',
        description: 'Drift reduction/deposition aid adjuvant',
        unit: 'gal',
        costPerUnit: 95,
        pricing: [
            { minQty: 1, maxQty: 9, pricePerUnit: 145 },
            { minQty: 10, maxQty: 60, pricePerUnit: 145 },
            { minQty: 61, maxQty: 180, pricePerUnit: 145 }
        ]
    },
    multiseal: {
        id: 'multiseal',
        name: 'Multi Seal',
        description: 'Sealant product',
        unit: 'bucket',
        pricePerUnit: 300
    },
    pump: {
        id: 'pump',
        name: 'Pump',
        description: 'Transfer pump',
        unit: 'each',
        pricePerUnit: 130
    }
};

// Helper function to calculate Hydrovant price
function calculateHydrovantPrice(quantity) {
    const pricing = additionalProducts.hydrovant.pricing;
    for (const tier of pricing) {
        if (quantity >= tier.minQty && quantity <= tier.maxQty) {
            return {
                pricePerUnit: tier.pricePerUnit,
                totalPrice: quantity * tier.pricePerUnit,
                tier: `${tier.minQty}-${tier.maxQty} gal`
            };
        }
    }
    // Default to highest tier for quantities over 180
    const lastTier = pricing[pricing.length - 1];
    return {
        pricePerUnit: lastTier.pricePerUnit,
        totalPrice: quantity * lastTier.pricePerUnit,
        tier: `${lastTier.minQty}+ gal`
    };
}

// ============ AUTH MIDDLEWARE ============

// Routes that a user with mustChangePassword=true is still allowed to hit.
// Anything else returns 403 so a determined admin who ignores the frontend
// redirect can't keep using their temp-password session.
const MUST_CHANGE_PASSWORD_ALLOWED_PATHS = new Set([
    '/api/auth/change-password',
    '/api/auth/me',
    '/api/auth/logout'
]);

const authMiddleware = async (req, res, next) => {
    const token = req.header('Authorization')?.replace('Bearer ', '');
    if (!token) {
        return res.status(401).json({ error: 'Authentication required' });
    }

    // Case 1: token verification. A missing/expired/tampered token is a
    // genuine auth failure -> 401.
    let decoded;
    try {
        decoded = jwt.verify(token, JWT_SECRET);
    } catch (error) {
        return res.status(401).json({ error: 'Invalid token' });
    }

    // The user lookup is isolated from verification so an infra/DB failure
    // here is never mislabeled as an auth failure (see case 3). A dropped
    // Atlas connection used to surface to the client as a 401 "logged out".
    let user;
    try {
        user = await User.findById(decoded.userId);
    } catch (error) {
        // Case 3: DB/lookup/infra failure. The token is valid - do NOT report
        // this as 401. Tell the client to retry, and log it for diagnosis.
        console.error('[authMiddleware] non-auth error:', error);
        return res.status(503).json({ error: 'Service temporarily unavailable, please retry' });
    }

    // Case 2: token valid but user genuinely gone -> 401.
    if (!user) {
        return res.status(401).json({ error: 'User not found' });
    }

    // S1: block everything except the change-password / me routes while
    // the user is still on a temp password.
    if (user.mustChangePassword && !MUST_CHANGE_PASSWORD_ALLOWED_PATHS.has(req.path)) {
        return res.status(403).json({
            error: 'Password change required',
            passwordChangeRequired: true
        });
    }

    req.user = user;
    req.token = token;
    next();
};

// Role hierarchy (top → bottom): superadmin > admin > partner > distributor > customer
// Partner is a new tier (added 2026-10-20) between admin and distributor. Partners
// see everything a distributor sees PLUS the Business tab (articles, bylaws, licenses,
// EIN, state filings, insurance). Partners cannot do superadmin-only destructive
// actions (user role changes, financial resets, catalog nukes).
const adminMiddleware = async (req, res, next) => {
    if (!['admin', 'distributor', 'superadmin', 'partner'].includes(req.user.role)) {
        return res.status(403).json({ error: 'Admin access required' });
    }
    next();
};

// Helper function to check if user has admin-level access
const isAdminLevel = (user) => {
    return ['admin', 'distributor', 'superadmin', 'partner'].includes(user.role);
};

// Helper function to check if user is a non-superadmin staff member (distributor/admin/partner)
const isDistributor = (user) => {
    return ['admin', 'distributor', 'partner'].includes(user.role);
};

// Partner-or-higher gate — business tab, financial summaries, member-level data
const isPartnerLevel = (user) => {
    return ['superadmin', 'admin', 'partner'].includes(user.role);
};

const partnerMiddleware = async (req, res, next) => {
    if (!isPartnerLevel(req.user)) {
        return res.status(403).json({ error: 'Partner access required' });
    }
    next();
};

const superAdminMiddleware = async (req, res, next) => {
    if (req.user.role !== 'superadmin') {
        return res.status(403).json({ error: 'Super admin access required' });
    }
    next();
};

const supplierMiddleware = async (req, res, next) => {
    if (req.user.role !== 'supplier') {
        return res.status(403).json({ error: 'Supplier access required' });
    }
    next();
};

// Inventory management access - distributors and superadmins only
const inventoryAccessMiddleware = async (req, res, next) => {
    if (req.user.role !== 'distributor' && req.user.role !== 'superadmin') {
        return res.status(403).json({ error: 'Distributor or Super Admin access required for inventory management' });
    }
    next();
};

// Mount MAINCHEM admin router with scope-specific prefix. Narrow prefix keeps
// superAdminMiddleware gate off the 38 inline /api/admin/* routes that rely
// on the permissive adminMiddleware (admin/distributor/superadmin).
app.use('/api/admin/mainchem', authMiddleware, superAdminMiddleware, mainchemRouter);

// Admin Programs editor — CRUD for SprayProgram docs, gated to superadmin
// only. Same scope-specific prefix pattern as /api/admin/mainchem.
app.use('/api/admin/spray-programs', authMiddleware, superAdminMiddleware, sprayProgramsAdminRouter);

// Farmer rating endpoints. authMiddleware only — any logged-in role may
// read and rate. Ownership + role checks live inside the router.
app.use('/api/ratings', authMiddleware, ratingsRouter);

// ============ INVENTORY LIFECYCLE ROUTES ============
// Supplier invoices - receive goods from suppliers, track what we owe
app.use('/api/admin/supplier-invoices', authMiddleware, inventoryAccessMiddleware, supplierInvoicesRouter);

// Inventory lifecycle - allocation, fulfillment, payment verification
app.use('/api/admin/inventory-lifecycle', authMiddleware, inventoryAccessMiddleware, inventoryLifecycleRouter);

// Warehouse tracking - warehouse views, transfers, customer accounting
app.use('/api/admin/warehouse', authMiddleware, inventoryAccessMiddleware, warehouseTrackingRouter);

// Distributor loans - track loans/repayments from distributors to the business
app.use('/api/admin/loans', authMiddleware, inventoryAccessMiddleware, loansRouter);

// Superadmin moderation queue for ratings. Scope-specific prefix keeps the
// strict superAdminMiddleware gate narrow.
app.use('/api/admin/ratings', authMiddleware, superAdminMiddleware, adminRatingsRouter);

// ============ ROUTES ============

// Health check
app.get('/api/health', (req, res) => {
    res.json({ status: 'ok', message: 'Acre Profit API is running' });
});

// Reset/reinitialize admin users (use this if login fails)
// S2: /api/admin/reset-admins was removed. It allowed anyone with the
// hardcoded secret 'acreprofit2026reset' (public in this repo) to delete
// and recreate every admin account. Recovery path now goes through Atlas
// directly - same place the JWT_SECRET and connection string live, so
// recovery requires the same level of access as everything else.

// ---- AUTH ROUTES ----

app.post('/api/auth/signup', signupLimiter, async (req, res) => {
    try {
        const { name, email, password, phone, address, farm, crops, representativeId } = req.body;

        const existingUser = await User.findOne({ email: email.toLowerCase() });
        if (existingUser) {
            return res.status(400).json({ error: 'Email already registered' });
        }

        // Look up the distributor ObjectId based on representativeId
        const repEmails = {
            kyle: 'office@togoag.com',
            ty: 'tymollohan77@gmail.com',
            chad: 'ckbamford@yahoo.com',
            seth: 'seth@acreprofit.com'
        };
        let representativeObjectId = null;
        if (representativeId && repEmails[representativeId]) {
            const distributor = await User.findOne({ email: repEmails[representativeId] });
            if (distributor) {
                representativeObjectId = distributor._id;
            }
        }

        const user = new User({
            name,
            email,
            password,
            phone,
            address,
            farm,
            crops,
            representativeId,
            representative: representativeObjectId, // Set the ObjectId for permission checks
            role: 'customer'
        });
        await user.save();

        const token = jwt.sign({ userId: user._id }, JWT_SECRET, { expiresIn: '30d' });

        res.status(201).json({
            user: {
                id: user._id,
                name: user.name,
                email: user.email,
                phone: user.phone,
                address: user.address,
                role: user.role,
                representativeId: user.representativeId,
                farm: user.farm
            },
            token
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.post('/api/auth/login', loginLimiter, async (req, res) => {
    try {
        const { email, password } = req.body;

        const user = await User.findOne({ email: email.toLowerCase() });
        if (!user) {
            return res.status(401).json({ error: 'Invalid email or password' });
        }

        const isMatch = await user.comparePassword(password);
        if (!isMatch) {
            return res.status(401).json({ error: 'Invalid email or password' });
        }

        // isActive === false check (not !isActive) so existing docs
        // without the field (undefined) are not blocked
        if (user.isActive === false) {
            return res.status(403).json({
                error: 'This account has been archived. Contact your rep or support to reactivate.'
            });
        }

        const token = jwt.sign({ userId: user._id }, JWT_SECRET, { expiresIn: '30d' });

        // Build user response based on role
        const userResponse = {
            id: user._id,
            name: user.name,
            email: user.email,
            role: user.role,
            farm: user.farm
        };

        // Add supplier-specific fields
        if (user.role === 'supplier') {
            userResponse.companyName = user.companyName;
            userResponse.supplierCode = user.supplierCode;
        }

        res.json({
            user: userResponse,
            token,
            passwordChangeRequired: user.mustChangePassword === true
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// S1: change password for an authenticated user. Used by the forced-rotation
// flow (mustChangePassword=true) and available any time after that. Verifies
// the old password, hashes the new via the userSchema.pre('save') hook,
// clears the flag, and returns a fresh JWT so the client doesn't need to
// re-login.
app.post('/api/auth/change-password', authMiddleware, async (req, res) => {
    try {
        const { currentPassword, newPassword } = req.body;
        if (!currentPassword || !newPassword) {
            return res.status(400).json({ error: 'Current and new password are required' });
        }
        if (newPassword.length < 8) {
            return res.status(400).json({ error: 'New password must be at least 8 characters' });
        }
        if (newPassword === currentPassword) {
            return res.status(400).json({ error: 'New password must be different from current password' });
        }

        const user = await User.findById(req.user._id);
        const isMatch = await user.comparePassword(currentPassword);
        if (!isMatch) {
            return res.status(401).json({ error: 'Current password is incorrect' });
        }

        user.password = newPassword;
        user.mustChangePassword = false;
        // Force dirty flag in case Mongoose's change detection skips a boolean
        // field whose new value matches the schema default (false).
        user.markModified('mustChangePassword');
        await user.save();

        // Issue a fresh token so the session continues seamlessly
        const token = jwt.sign({ userId: user._id }, JWT_SECRET, { expiresIn: '30d' });
        res.json({ message: 'Password changed successfully', token });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- PASSWORD RESET ROUTES ----

// EmailLog: audit trail for every transactional email attempt. Written by
// the createEmailTransporter wrapper below on every sendMail() call so all
// call sites are captured automatically. Bounce/complaint status updates
// arrive via the SendGrid event webhook at /api/webhooks/sendgrid.
//
// template/relatedEntityType/relatedEntityId are unused today because the
// existing sendMail call sites don't pass them (we preserve call-site
// compatibility). Kept in the schema so future work can populate them
// without a migration.
const emailLogSchema = new mongoose.Schema({
    to: { type: String, required: true, index: true },
    from: String,
    subject: String,
    transport: { type: String, enum: ['sendgrid', 'smtp', 'gmail'] },
    status: {
        type: String,
        enum: ['sent', 'failed', 'delivered', 'bounced', 'complained', 'opened'],
        default: 'sent',
        index: true
    },
    providerId: { type: String, index: true },
    error: String,
    template: String,
    relatedEntityType: String,
    relatedEntityId: mongoose.Schema.Types.ObjectId,
    // Populated when EMAIL_TEST_MODE redirected the recipient
    testMode: { type: Boolean, default: false },
    originalRecipient: String,
    sentAt: { type: Date, default: Date.now, index: true },
    updatedAt: Date
});
emailLogSchema.index({ sentAt: -1 });
const EmailLog = mongoose.model('EmailLog', emailLogSchema);

// ============================================================================
// EmailCampaign — mass-mail campaigns (flash sale, newsletters, announcements)
// ============================================================================
// Unlike EmailLog (one row per transactional send), a campaign is the thing
// the admin composes ONCE and fans out to many recipients. The per-recipient
// EmailLog rows are still written (so bounce/open tracking still works), but
// the campaign row holds the single source of truth: what was sent, to whom
// it was aimed, by whom, when, and the delivery stats.
const emailCampaignSchema = new mongoose.Schema({
    name: { type: String, required: true },            // Admin-facing label, e.g. "End of year flash sale"
    subject: { type: String, required: true },
    bodyHtml: { type: String, required: true },         // Full rendered HTML that went out
    bodyText: { type: String },                         // Plain-text fallback (optional)
    // Who received it. Resolved at send time from `audience`.
    audience: {
        roles: [{ type: String, enum: ['customer', 'distributor', 'partner', 'admin', 'superadmin'] }],
        includeArchived: { type: Boolean, default: false },
        userIds: [{ type: mongoose.Schema.Types.ObjectId, ref: 'User' }], // explicit list override
        extraEmails: [String]                           // one-off addresses not in User table
    },
    // Attached sale snapshot — frozen at send time so the campaign is reproducible.
    // Shape: [{ productName, packSize, unit, retailPrice, salePrice, savings }]
    saleSnapshot: [mongoose.Schema.Types.Mixed],
    // Delivery stats — updated during and after send.
    stats: {
        totalRecipients: { type: Number, default: 0 },
        sent: { type: Number, default: 0 },
        failed: { type: Number, default: 0 },
        bounced: { type: Number, default: 0 },
        opened: { type: Number, default: 0 },
        clicked: { type: Number, default: 0 }
    },
    status: {
        type: String,
        enum: ['draft', 'sending', 'sent', 'failed'],
        default: 'draft',
        index: true
    },
    sentBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    sentByName: String,
    sentAt: { type: Date, index: true },
    createdAt: { type: Date, default: Date.now },
    updatedAt: Date
});
emailCampaignSchema.index({ sentAt: -1 });
const EmailCampaign = mongoose.model('EmailCampaign', emailCampaignSchema);

// Raw transport - returns a nodemailer-compatible transporter (or null).
// SendGrid path returns a shim matching the nodemailer sendMail signature;
// SMTP/Gmail paths return actual nodemailer transporters. Never called
// directly by routes - always go through createEmailTransporter() which
// wraps this with test-mode redirect and EmailLog audit.
const createRawTransporter = () => {
    if (process.env.SENDGRID_API_KEY && sgMail) {
        return {
            _transport: 'sendgrid',
            sendMail: async ({ from, to, subject, html }) => {
                const [response] = await sgMail.send({ from, to, subject, html });
                // SendGrid returns the short message id in the x-message-id
                // header. The event webhook's sg_message_id is
                // `<shortId>.<random>.<timestamp>` - we store the short id
                // and prefix-match on incoming webhooks.
                const messageId = response?.headers?.['x-message-id'] || null;
                return { messageId };
            }
        };
    }
    if (process.env.SMTP_HOST) {
        const config = {
            host: process.env.SMTP_HOST,
            port: parseInt(process.env.SMTP_PORT) || 587,
            secure: process.env.SMTP_SECURE === 'true',
            auth: {
                user: process.env.SMTP_USER,
                pass: process.env.SMTP_PASS
            }
        };
        // Office 365 requires TLS
        if (process.env.SMTP_HOST.includes('office365') || process.env.SMTP_HOST.includes('outlook')) {
            config.tls = {
                ciphers: 'SSLv3',
                rejectUnauthorized: false
            };
        }
        const t = nodemailer.createTransport(config);
        t._transport = 'smtp';
        // Override sendMail to force the from address with envelope sender
        // This ensures M365 uses the alias display name, not the account name
        const originalSendMail = t.sendMail.bind(t);
        t.sendMail = async (opts) => {
            const fromAddr = process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>';
            opts.from = fromAddr;
            opts.sender = fromAddr;
            opts.envelope = {
                from: 'contact@acreprofit.com',
                to: opts.to
            };
            return originalSendMail(opts);
        };
        return t;
    }
    if (process.env.GMAIL_USER && process.env.GMAIL_APP_PASSWORD) {
        const t = nodemailer.createTransport({
            service: 'gmail',
            auth: {
                user: process.env.GMAIL_USER,
                pass: process.env.GMAIL_APP_PASSWORD
            }
        });
        t._transport = 'gmail';
        return t;
    }
    return null;
};

// Public transporter. Wraps the raw transport with:
//   1. EMAIL_TEST_MODE redirect - all outbound mail goes to EMAIL_TEST_RECIPIENT
//      regardless of the original `to`. Throws if test mode is on but no
//      recipient is configured (never silently default to an invented address).
//   2. EmailLog audit write - one record per sendMail call, on both success
//      and failure. Log write failures are swallowed so they never break the
//      actual send or the caller's flow.
// The returned object exposes the same sendMail({ from, to, subject, html })
// shape the existing call sites use - no call site changes required.
const createEmailTransporter = () => {
    const raw = createRawTransporter();
    if (!raw) return null;
    const transport = raw._transport || 'smtp';
    return {
        sendMail: async (opts) => {
            const testMode = process.env.EMAIL_TEST_MODE === 'true';
            const originalRecipient = opts.to;
            let to = opts.to;
            if (testMode) {
                const testTo = process.env.EMAIL_TEST_RECIPIENT;
                if (!testTo) {
                    throw new Error('EMAIL_TEST_MODE=true but EMAIL_TEST_RECIPIENT is not set - refusing to send to avoid accidental real delivery');
                }
                to = testTo;
            }
            const log = {
                to,
                from: opts.from,
                subject: opts.subject,
                transport,
                testMode,
                originalRecipient: testMode ? originalRecipient : undefined,
                sentAt: new Date()
            };
            try {
                const result = await raw.sendMail({ ...opts, to });
                log.status = 'sent';
                log.providerId = result?.messageId || result?.id || null;
                EmailLog.create(log).catch(e => console.error('EmailLog write failed:', e.message));
                return result;
            } catch (err) {
                log.status = 'failed';
                log.error = String(err.message || err).slice(0, 1000);
                EmailLog.create(log).catch(e => console.error('EmailLog write failed:', e.message));
                throw err;
            }
        }
    };
};

// Request password reset
app.post('/api/auth/forgot-password', passwordResetLimiter, async (req, res) => {
    try {
        const { email } = req.body;

        if (!email) {
            return res.status(400).json({ error: 'Email is required' });
        }

        const user = await User.findOne({ email: email.toLowerCase() });

        // Always return success to prevent email enumeration
        if (!user) {
            return res.json({ message: 'If an account exists with this email, a password reset link has been sent.' });
        }

        // Generate a secure token
        const token = crypto.randomBytes(32).toString('hex');
        const expiresAt = new Date(Date.now() + 60 * 60 * 1000); // 1 hour from now

        // Invalidate any existing tokens for this user
        await PasswordResetToken.updateMany(
            { userId: user._id, used: false },
            { used: true }
        );

        // Create new token
        await PasswordResetToken.create({
            userId: user._id,
            token,
            expiresAt
        });

        // Send email
        const transporter = createEmailTransporter();
        const resetUrl = `${process.env.FRONTEND_URL || 'https://acreprofit.com'}/reset-password.html?token=${token}`;

        if (transporter) {
            await transporter.sendMail({
                from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                to: user.email,
                subject: 'Reset Your Acre Profit Password',
                html: `
                    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
                        <div style="background-color: #2d5a27; padding: 20px; text-align: center;">
                            <h1 style="color: white; margin: 0;">Acre Profit</h1>
                        </div>
                        <div style="padding: 30px; background-color: #f9f9f9;">
                            <h2 style="color: #333;">Reset Your Password</h2>
                            <p style="color: #666; line-height: 1.6;">
                                Hi ${user.name},
                            </p>
                            <p style="color: #666; line-height: 1.6;">
                                We received a request to reset your password. Click the button below to create a new password:
                            </p>
                            <div style="text-align: center; margin: 30px 0;">
                                <a href="${resetUrl}" style="background-color: #d4a017; color: white; padding: 14px 28px; text-decoration: none; border-radius: 6px; font-weight: bold; display: inline-block;">
                                    Reset Password
                                </a>
                            </div>
                            <p style="color: #666; line-height: 1.6;">
                                This link will expire in 1 hour. If you didn't request this, you can safely ignore this email.
                            </p>
                            <hr style="border: none; border-top: 1px solid #ddd; margin: 30px 0;">
                            <p style="color: #999; font-size: 12px;">
                                If the button doesn't work, copy and paste this link into your browser:<br>
                                <a href="${resetUrl}" style="color: #2d5a27;">${resetUrl}</a>
                            </p>
                        </div>
                        <div style="padding: 20px; text-align: center; background-color: #333;">
                            <p style="color: #999; font-size: 12px; margin: 0;">
                                &copy; 2026 Acre Profit. Farmers Helping Farmers.
                            </p>
                        </div>
                    </div>
                `
            });
            console.log(`Password reset email sent to ${user.email}`);
        } else {
            console.log(`Password reset requested for ${user.email}. Token: ${token}`);
            console.log(`Reset URL: ${resetUrl}`);
            console.log('Note: Email not sent - no email service configured. Set SMTP or Gmail environment variables.');
        }

        res.json({ message: 'If an account exists with this email, a password reset link has been sent.' });
    } catch (error) {
        console.error('Forgot password error:', error);
        res.status(500).json({ error: 'Failed to process request' });
    }
});

// Reset password with token
app.post('/api/auth/reset-password', passwordResetLimiter, async (req, res) => {
    try {
        const { token, password } = req.body;

        if (!token || !password) {
            return res.status(400).json({ error: 'Token and password are required' });
        }

        if (password.length < 8) {
            return res.status(400).json({ error: 'Password must be at least 8 characters' });
        }

        // Find valid token
        const resetToken = await PasswordResetToken.findOne({
            token,
            used: false,
            expiresAt: { $gt: new Date() }
        });

        if (!resetToken) {
            return res.status(400).json({ error: 'Invalid or expired reset link' });
        }

        // Find user and update password
        const user = await User.findById(resetToken.userId);
        if (!user) {
            return res.status(400).json({ error: 'User not found' });
        }

        // Update password (the pre-save hook will hash it)
        user.password = password;
        await user.save();

        // Mark token as used
        resetToken.used = true;
        await resetToken.save();

        console.log(`Password reset successful for ${user.email}`);

        res.json({ message: 'Password reset successfully' });
    } catch (error) {
        console.error('Reset password error:', error);
        res.status(500).json({ error: 'Failed to reset password' });
    }
});

// Admin: Reset any user's password (superadmin only)
// Get users by role (for rep/distributor dropdowns)
app.get('/api/admin/users', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { role } = req.query;
        const query = {};
        if (role) query.role = role;
        const users = await User.find(query).select('name email role phone').sort({ name: 1 });
        res.json(users);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.post('/api/admin/users/:id/reset-password', authMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can reset passwords' });
        }
        const { newPassword } = req.body;
        if (!newPassword || newPassword.length < 6) {
            return res.status(400).json({ error: 'Password must be at least 6 characters' });
        }
        const user = await User.findById(req.params.id);
        if (!user) {
            return res.status(404).json({ error: 'User not found' });
        }
        user.password = newPassword;
        await user.save();

        await logAudit({
            action: 'password_reset',
            req,
            targetUser: user._id,
            targetUserName: user.name,
            entityType: 'User',
            entityId: user._id,
            reason: `Password reset by ${req.user.name} (${req.user.role})`
        });

        res.json({ message: `Password reset for ${user.email}` });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Superadmin-only: flip any user's mustChangePassword flag on without rotating
// their password. Forces them to rotate on next login. Used to patch accounts
// that slipped past initializeAdmins() migration, and as an operational tool
// when a password is suspected compromised but hasn't been confirmed.
app.post('/api/admin/users/:id/force-password-change', authMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can force password changes' });
        }
        const user = await User.findById(req.params.id);
        if (!user) {
            return res.status(404).json({ error: 'User not found' });
        }
        const before = { mustChangePassword: user.mustChangePassword };
        user.mustChangePassword = true;
        user.markModified('mustChangePassword');
        await user.save();

        await logAudit({
            action: 'force_password_change',
            req,
            targetUser: user._id,
            targetUserName: user.name,
            entityType: 'User',
            entityId: user._id,
            before,
            after: { mustChangePassword: true },
            reason: req.body.reason || `Forced by ${req.user.name} (${req.user.role})`
        });

        res.json({
            message: `${user.email} will be required to change password on next login`,
            user: { id: user._id, email: user.email, mustChangePassword: true }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

app.get('/api/auth/me', authMiddleware, async (req, res) => {
    const user = await User.findById(req.user._id).populate('representative', 'name email phone');
    res.json({
        user: {
            id: user._id,
            name: user.name,
            email: user.email,
            phone: user.phone,
            role: user.role,
            farm: user.farm,
            crops: user.crops,
            representative: user.representative,
            privateApplicatorLicense: user.privateApplicatorLicense
        }
    });
});

// Get user profile (alias for /api/auth/me)
app.get('/api/user/profile', authMiddleware, async (req, res) => {
    const user = await User.findById(req.user._id).populate('representative', 'name email phone');
    res.json({
        id: user._id,
        name: user.name,
        email: user.email,
        phone: user.phone,
        role: user.role,
        farm: user.farm,
        crops: user.crops,
        representative: user.representative,
        privateApplicatorLicense: user.privateApplicatorLicense,
        commercialApplicatorLicense: user.commercialApplicatorLicense
    });
});

// Update user's applicator license
app.put('/api/user/license', authMiddleware, async (req, res) => {
    try {
        const { privateApplicatorLicense } = req.body;

        if (!privateApplicatorLicense) {
            return res.status(400).json({ error: 'License data required' });
        }

        // User can submit license, but verification status defaults to pending
        const updatedLicense = {
            hasLicense: privateApplicatorLicense.hasLicense,
            licenseNumber: privateApplicatorLicense.licenseNumber,
            state: privateApplicatorLicense.state,
            expirationDate: privateApplicatorLicense.expirationDate,
            verificationStatus: 'pending' // Always pending until admin verifies
        };

        req.user.privateApplicatorLicense = {
            ...req.user.privateApplicatorLicense,
            ...updatedLicense
        };

        await req.user.save();

        res.json({
            message: 'License submitted for verification',
            privateApplicatorLicense: req.user.privateApplicatorLicense
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.put('/api/auth/me', authMiddleware, async (req, res) => {
    try {
        const updates = req.body;
        const allowedUpdates = ['name', 'phone', 'farm', 'crops'];

        Object.keys(updates).forEach(key => {
            if (allowedUpdates.includes(key)) {
                req.user[key] = updates[key];
            }
        });

        // Handle license / certification updates
        const licenseUpdates = {};
        if (updates.privateApplicatorLicense) {
            const incoming = updates.privateApplicatorLicense;
            const existing = req.user.privateApplicatorLicense?.toObject?.() || req.user.privateApplicatorLicense || {};
            req.user.privateApplicatorLicense = {
                ...existing,
                hasLicense: true,
                licenseNumber: incoming.licenseNumber || existing.licenseNumber,
                state: incoming.state || existing.state,
                expirationDate: incoming.expirationDate || existing.expirationDate,
                certificationCategories: incoming.certificationCategories || existing.certificationCategories || [],
                verificationStatus: 'pending' // reset verification on customer self-update
            };
            licenseUpdates.privateApplicatorLicense = req.user.privateApplicatorLicense;
        }
        if (updates.commercialApplicatorLicense) {
            const incoming = updates.commercialApplicatorLicense;
            const existing = req.user.commercialApplicatorLicense?.toObject?.() || req.user.commercialApplicatorLicense || {};
            req.user.commercialApplicatorLicense = {
                ...existing,
                hasLicense: true,
                licenseNumber: incoming.licenseNumber || existing.licenseNumber,
                state: incoming.state || existing.state,
                businessName: incoming.businessName || existing.businessName,
                expirationDate: incoming.expirationDate || existing.expirationDate,
                verificationStatus: 'pending'
            };
            licenseUpdates.commercialApplicatorLicense = req.user.commercialApplicatorLicense;
        }
        if (updates.paraquatCertification) {
            const incoming = updates.paraquatCertification;
            req.user.paraquatCertification = {
                ...(req.user.paraquatCertification?.toObject?.() || req.user.paraquatCertification || {}),
                completed: true,
                certificateNumber: incoming.certificateNumber,
                completionDate: incoming.completionDate,
                expirationDate: incoming.expirationDate
            };
            licenseUpdates.paraquatCertification = req.user.paraquatCertification;
        }
        if (updates.dicambaCertification) {
            const incoming = updates.dicambaCertification;
            req.user.dicambaCertification = {
                ...(req.user.dicambaCertification?.toObject?.() || req.user.dicambaCertification || {}),
                completed: true,
                certificateNumber: incoming.certificateNumber,
                completionDate: incoming.completionDate,
                expirationDate: incoming.expirationDate
            };
            licenseUpdates.dicambaCertification = req.user.dicambaCertification;
        }

        await req.user.save();

        // Audit log license changes
        if (Object.keys(licenseUpdates).length > 0) {
            await logAudit({
                action: 'license_change',
                req,
                targetUser: req.user._id,
                targetUserName: req.user.name,
                entityType: 'User',
                entityId: req.user._id,
                after: licenseUpdates,
                reason: 'Customer self-update via /compliance.html'
            });
        }

        res.json({ user: req.user });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- REPRESENTATIVES ROUTES ----

// GET /api/representatives — list reps for assignment dropdowns.
// Was public and returned name+email+phone — a scraper-friendly PII leak
// (Kyle's cell, Ty's cell, Chad's email, etc.). Now requires auth and
// returns name + _id only. Authenticated admin/partner users who need
// contact details have other endpoints (viewCustomer, etc.) that return
// it with the right gating.
app.get('/api/representatives', authMiddleware, async (req, res) => {
    try {
        const reps = await User.find({
            role: { $in: ['admin', 'distributor', 'superadmin', 'partner'] },
            isActive: { $ne: false }
        }).select('name role');
        res.json(reps);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Public endpoint: Get active distributors for checkout/pickup location selection
// Price Mining: customer-submitted competitor quotes
const priceMiningQuoteSchema = new mongoose.Schema({
    lines: [{
        product: String,
        quantity: String
    }],
    whenNeeded: String,
    neededBy: Date,      // Machine-filterable needed-by date; whenNeeded stays for soft context (growth stage)
    notes: String,
    // Legacy fields
    product: String,
    supplier: String,
    price: String,
    submittedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    submittedByName: String,
    status: { type: String, enum: ['open', 'quoted', 'ordered', 'closed'], default: 'open' },
    createdAt: { type: Date, default: Date.now }
});
const PriceMiningQuote = mongoose.models.PriceMiningQuote || mongoose.model('PriceMiningQuote', priceMiningQuoteSchema);

app.post('/api/price-mining/submit', async (req, res) => {
    try {
        const { lines, whenNeeded, neededBy, notes, product, supplier, price } = req.body;

        // Support both multi-line and legacy single-line submissions
        const hasLines = lines && Array.isArray(lines) && lines.some(l => l.product);
        const hasLegacy = product;
        if (!hasLines && !hasLegacy) return res.status(400).json({ error: 'Add at least one product' });

        let submittedBy, submittedByName;
        const authHeader = req.header('Authorization');
        if (authHeader) {
            try {
                const decoded = jwt.verify(authHeader.replace('Bearer ', ''), JWT_SECRET);
                const user = await User.findById(decoded.userId);
                if (user) {
                    submittedBy = user._id;
                    submittedByName = user.name;
                }
            } catch (e) { /* anonymous ok */ }
        }

        const quote = await PriceMiningQuote.create({
            lines: hasLines ? lines.filter(l => l.product) : [{ product, quantity: supplier || '' }],
            whenNeeded,
            neededBy: neededBy ? new Date(neededBy) : null,
            notes: notes || price,
            submittedBy,
            submittedByName
        });
        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.get('/api/price-mining/quotes', async (req, res) => {
    try {
        const quotes = await PriceMiningQuote.find().sort({ createdAt: -1 }).limit(100);
        res.json(quotes);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.get('/api/distributors', async (req, res) => {
    try {
        const distributors = await User.find({ role: { $in: ['admin', 'distributor', 'superadmin', 'partner'] } })
            .select('name email phone')
            .sort({ name: 1 });

        // Return distributors with derived pickup location key (last name lowercase)
        const result = distributors.map(d => ({
            _id: d._id,
            name: d.name,
            email: d.email,
            phone: d.phone,
            locationKey: d.name.split(' ').pop().toLowerCase()
        }));

        res.json(result);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- SPRAY PROGRAM ROUTES ----

app.get('/api/crops', (req, res) => {
    const crops = Object.keys(sprayPrograms).map(crop => ({
        id: crop,
        name: crop.charAt(0).toUpperCase() + crop.slice(1),
        programs: Object.keys(sprayPrograms[crop])
    }));
    res.json(crops);
});

app.get('/api/crops/:crop/programs', (req, res) => {
    const { crop } = req.params;
    const programs = sprayPrograms[crop.toLowerCase()];

    if (!programs) {
        return res.status(404).json({ error: 'Crop not found' });
    }

    const programList = Object.entries(programs).map(([id, program]) => ({
        id,
        name: program.name,
        description: program.description,
        chemicalCount: program.chemicals.length
    }));

    res.json(programList);
});

app.get('/api/crops/:crop/programs/:programId', authMiddleware, (req, res) => {
    const { crop, programId } = req.params;
    const program = sprayPrograms[crop.toLowerCase()]?.[programId];

    if (!program) {
        return res.status(404).json({ error: 'Program not found' });
    }

    res.json(program);
});

// ---- SEED ROUTES ----

app.get('/api/seeds', (req, res) => {
    res.json(seedProducts);
});

app.post('/api/seeds/calculate', authMiddleware, (req, res) => {
    const { seedType, acres, customRate } = req.body;
    const seed = seedProducts[seedType];

    if (!seed) {
        return res.status(404).json({ error: 'Seed type not found' });
    }

    const rate = customRate || seed.defaultRate;
    let bagsNeeded, totalAmount;

    if (seed.rateUnit === 'seeds/acre') {
        totalAmount = rate * acres;
        bagsNeeded = Math.ceil(totalAmount / seed.seedsPerBag);
    } else {
        totalAmount = rate * acres;
        bagsNeeded = Math.ceil(totalAmount / seed.lbsPerBag);
    }

    res.json({
        seed: seed.name,
        acres,
        rate,
        rateUnit: seed.rateUnit,
        totalAmount,
        bagsNeeded,
        unitsPerBag: seed.seedsPerBag || seed.lbsPerBag,
        pricePerBag: seed.pricePerBag,
        totalPrice: bagsNeeded * seed.pricePerBag
    });
});

// ---- PIVOT BIO ROUTES ----

app.get('/api/pivot-bio', (req, res) => {
    res.json(pivotBioProducts);
});

// ---- ADDITIONAL PRODUCTS ROUTES ----

app.get('/api/products', (req, res) => {
    res.json(additionalProducts);
});

app.post('/api/products/hydrovant/calculate', (req, res) => {
    const { quantity } = req.body;
    if (!quantity || quantity < 1) {
        return res.status(400).json({ error: 'Quantity must be at least 1' });
    }
    const result = calculateHydrovantPrice(quantity);
    res.json({
        product: 'Hydrovant',
        quantity,
        ...result
    });
});

app.post('/api/products/calculate', (req, res) => {
    const { productId, quantity } = req.body;
    const product = additionalProducts[productId];

    if (!product) {
        return res.status(404).json({ error: 'Product not found' });
    }

    if (productId === 'hydrovant') {
        const result = calculateHydrovantPrice(quantity);
        return res.json({
            product: product.name,
            quantity,
            unit: product.unit,
            ...result
        });
    }

    res.json({
        product: product.name,
        quantity,
        unit: product.unit,
        pricePerUnit: product.pricePerUnit,
        totalPrice: quantity * product.pricePerUnit
    });
});

// ---- ORDER/CALCULATION ROUTES ----

app.post('/api/calculate', authMiddleware, (req, res) => {
    try {
        const { crop, programId, acres, customRates } = req.body;

        const program = sprayPrograms[crop.toLowerCase()]?.[programId];
        if (!program) {
            return res.status(404).json({ error: 'Program not found' });
        }

        const calculations = program.chemicals.map(chemical => {
            const rate = customRates?.[chemical.name] ?? chemical.defaultRate;

            let totalGallons;
            switch (chemical.rateUnit) {
                case 'oz/acre':
                    totalGallons = (rate * acres) / 128;
                    break;
                case 'pt/acre':
                    totalGallons = (rate * acres) / 8;
                    break;
                case 'qt/acre':
                    totalGallons = (rate * acres) / 4;
                    break;
                case 'gal/acre':
                    totalGallons = rate * acres;
                    break;
                case 'lb/acre':
                    totalGallons = rate * acres;
                    break;
                default:
                    totalGallons = rate * acres;
            }

            const packagesNeeded = Math.ceil(totalGallons / chemical.packageSize);
            const totalPrice = Number(new Decimal(packagesNeeded).times(chemical.pricePerPackage || 0).toFixed(2));

            return {
                name: chemical.name,
                rate,
                rateUnit: chemical.rateUnit,
                totalAmount: Math.round(totalGallons * 100) / 100,
                totalUnit: chemical.rateUnit.includes('lb') ? 'lb' : 'gal',
                packageSize: chemical.packageSize,
                packageUnit: chemical.packageUnit,
                packagesNeeded,
                pricePerPackage: chemical.pricePerPackage || 0,
                totalPrice
            };
        });

        const totalPrice = Number(calculations.reduce((sum, c) => sum.plus(new Decimal(c.totalPrice || 0)), new Decimal(0)).toFixed(2));
        const costPerAcre = acres > 0 ? Math.round((totalPrice / acres) * 100) / 100 : 0;

        res.json({
            crop,
            program: program.name,
            acres,
            chemicals: calculations,
            totalPrice,
            costPerAcre
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Save order
app.post('/api/orders', authMiddleware, async (req, res) => {
    try {
        const { crop, programId, acres, chemicals, seeds, pivotBio, representativeId, totalPrice } = req.body;

        const costPerAcre = acres > 0 ? Math.round((totalPrice / acres) * 100) / 100 : 0;

        const order = new Order({
            userId: req.user._id,
            representativeId: representativeId || req.user.representative,
            crop,
            program: programId,
            acres,
            chemicals,
            seeds,
            pivotBio,
            totalCost: totalPrice,
            costPerAcre,
            status: 'draft'
        });

        await order.save();
        res.status(201).json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get user's orders
app.get('/api/orders', authMiddleware, async (req, res) => {
    try {
        const orders = await Order.find({ userId: req.user._id })
            .populate('representativeId', 'name email phone')
            .sort({ createdAt: -1 });
        res.json(orders);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single order (for spray sheet)
app.get('/api/orders/:orderId', authMiddleware, async (req, res) => {
    try {
        const order = await Order.findOne({ _id: req.params.orderId, userId: req.user._id })
            .populate('representativeId', 'name email phone')
            .populate('userId', 'name email phone farm');

        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Submit order
app.put('/api/orders/:orderId/submit', authMiddleware, async (req, res) => {
    try {
        const order = await Order.findOne({ _id: req.params.orderId, userId: req.user._id });
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        order.status = 'submitted';
        order.updatedAt = new Date();
        await order.save();

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- ADMIN ROUTES ----

// ========================================================================
// BUSINESS TAB — AcreProfit LLC filings, licenses, ID numbers, insurance.
// Partner-tier gate (superadmin + admin + partner). Distributors don't see
// member-level business data; customers never do. Backing store is a static
// JSON file (server/business.json) — partners can PUT to update it. Not in
// MongoDB because this data lives at the entity level, not per-user; the
// file is tiny and version-controlled with the server deploy.
// ========================================================================
const BUSINESS_JSON_PATH = require('path').join(__dirname, 'business.json');
const BANK_DEPOSITS_JSON_PATH = require('path').join(__dirname, 'bank-deposits.json');
const CHEMICAL_PURCHASES_JSON_PATH = require('path').join(__dirname, 'chemical-purchases.json');
const BANKING_JSON_PATH = require('path').join(__dirname, 'banking.json');

app.get('/api/admin/business', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        const raw = require('fs').readFileSync(BUSINESS_JSON_PATH, 'utf8');
        res.json(JSON.parse(raw));
    } catch (err) {
        res.status(500).json({ error: 'Could not read business profile: ' + err.message });
    }
});

app.put('/api/admin/business', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        const incoming = req.body;
        if (!incoming || typeof incoming !== 'object') {
            return res.status(400).json({ error: 'Request body must be a JSON object' });
        }
        // Stamp lastUpdated + preserve the editor's name for the audit field.
        if (incoming._meta) {
            incoming._meta.lastUpdated = new Date().toISOString().slice(0, 10);
            incoming._meta.editedBy = req.user.name || req.user.email;
        }
        require('fs').writeFileSync(BUSINESS_JSON_PATH, JSON.stringify(incoming, null, 2));
        res.json({ ok: true, business: incoming });
    } catch (err) {
        res.status(500).json({ error: 'Could not save business profile: ' + err.message });
    }
});

// ---- DEPOSIT-TO-INVOICE MATCHER (partner tier) ----
// For each customer bank deposit (parsed from Points West statements),
// propose the best-match unpaid invoice based on amount + date proximity.
// Partner confirms with one click → the matched invoice is marked
// paymentStatus=paid with the deposit as the reference.

// Normalize a name string for fuzzy match — lowercase, strip punctuation and
// common entity suffixes (LLC, Inc, Farms, Ranch, Corp, Co, Ltd) so
// "Seven Road LLC" matches "Seven Road" and "Jared Firme" matches
// "Seven Road / Jared Firme (check)".
function _normalizeNameForMatch(s) {
    return String(s || '')
        .toLowerCase()
        .replace(/\b(llc|inc|incorporated|corp|corporation|co|ltd|limited|farms?|ranch|group|ag)\b/g, '')
        .replace(/[^\w\s]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
}

// Scan one string for the presence of another's significant words.
// Returns true if any word (length ≥ 3) from needle appears in haystack.
function _nameContainsAny(haystackNorm, needleNorm) {
    if (!haystackNorm || !needleNorm) return false;
    const needleWords = needleNorm.split(/\s+/).filter(w => w.length >= 3);
    const haystackWords = new Set(haystackNorm.split(/\s+/));
    return needleWords.some(w => haystackWords.has(w));
}

function _scoreMatch(deposit, invoice) {
    // Returns {score, confidence, reasons} for one candidate pair.
    const depAmt = Number(deposit.amount) || 0;
    const invAmt = Number(invoice.total) || 0;
    const outstandingAmt = Math.max(0, invAmt - (Number(invoice.amountPaid) || 0));
    const diff = Math.abs(outstandingAmt - depAmt);
    const depDate = new Date(deposit.date);
    const invDate = new Date(invoice.date || invoice.createdAt);
    const daysAfter = (depDate - invDate) / (1000 * 60 * 60 * 24);
    const reasons = [];
    let score = 0;
    let confidence = 'none';

    // Deposit must come on/after invoice date; allow 3-day grace for same-day timing
    if (daysAfter < -3) {
        return { score: 0, confidence: 'none', reasons: ['Deposit earlier than invoice date'] };
    }

    // Amount match tiers
    if (diff < 0.01) {
        score += 100;
        reasons.push('Exact amount match');
    } else if (diff < 10) {
        score += 70;
        reasons.push(`Within $${diff.toFixed(2)} (likely Stripe/card fee deducted)`);
    } else if (diff < 50) {
        score += 30;
        reasons.push(`Within $${diff.toFixed(2)}`);
    } else {
        return { score: 0, confidence: 'none', reasons: ['Amount off by $' + diff.toFixed(2)] };
    }

    // Name-match tiebreaker — critical when multiple invoices share the same
    // amount. If the deposit's source hint names the invoice's customer,
    // boost the score substantially. If it names a DIFFERENT customer,
    // penalize so another candidate with name match wins.
    const srcNorm = _normalizeNameForMatch(deposit.sourceHint);
    const custNorm = _normalizeNameForMatch(invoice.customerName);
    if (srcNorm && custNorm) {
        if (_nameContainsAny(srcNorm, custNorm) || _nameContainsAny(custNorm, srcNorm)) {
            score += 100;
            reasons.push(`Name match: "${invoice.customerName}" in deposit source`);
        } else {
            // Different named customers — downrank this candidate so a true
            // name match wins when amounts collide.
            score -= 50;
            reasons.push(`Name mismatch: deposit from "${deposit.sourceHint}" vs invoice "${invoice.customerName}"`);
        }
    }

    // Date proximity
    if (daysAfter <= 14) {
        score += 30;
        reasons.push(`${Math.round(daysAfter)} day(s) after invoice`);
    } else if (daysAfter <= 60) {
        score += 15;
        reasons.push(`${Math.round(daysAfter)} day(s) after invoice`);
    } else {
        score += 0;
        reasons.push(`${Math.round(daysAfter)} day(s) after invoice (stale)`);
    }

    // Classify confidence
    if (score >= 115) confidence = 'high';
    else if (score >= 85) confidence = 'medium';
    else if (score >= 30) confidence = 'low';
    else confidence = 'none';

    return { score, confidence, reasons };
}

app.get('/api/admin/deposit-match/proposals', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        // Load deposit list
        let depositData;
        try {
            depositData = JSON.parse(require('fs').readFileSync(BANK_DEPOSITS_JSON_PATH, 'utf8'));
        } catch (err) {
            return res.status(500).json({ error: 'Could not read bank deposits: ' + err.message });
        }
        const allDeposits = Array.isArray(depositData.deposits) ? depositData.deposits : [];
        const customerDeposits = allDeposits.filter(d => d.kind === 'customer' && !d.skipMatch);
        const loanInDeposits   = allDeposits.filter(d => d.kind === 'loanIn');
        const internalDeposits = allDeposits.filter(d => d.kind === 'internal' || d.kind === 'capital');

        // Load unpaid/draft invoices (and read-back paid ones so we can show already-matched state)
        let invoices = [];
        try {
            invoices = await Invoice.find({ status: { $ne: 'void' } })
                .select('invoiceNumber customerId customerName total amountPaid paymentStatus status date createdAt depositRef')
                .lean();
        } catch (err) {
            console.warn('[deposit-match] Invoice read failed:', err.message);
        }

        // Candidate invoices for matching: paymentStatus not paid
        const unpaid = invoices.filter(inv => (inv.paymentStatus || 'unpaid') !== 'paid');

        // Build proposals
        const proposals = customerDeposits.map(deposit => {
            // Already-matched? Look for an invoice whose depositRef points at this deposit date+amount.
            const matchedInvoice = invoices.find(inv =>
                inv.depositRef &&
                inv.depositRef.date === deposit.date &&
                Math.abs((inv.depositRef.amount || 0) - deposit.amount) < 0.01
            );

            if (matchedInvoice) {
                return {
                    depositDate: deposit.date,
                    depositAmount: deposit.amount,
                    sourceHint: deposit.sourceHint,
                    notes: deposit.notes,
                    alreadyMatched: true,
                    matchedInvoice: {
                        _id: matchedInvoice._id,
                        invoiceNumber: matchedInvoice.invoiceNumber,
                        customerName: matchedInvoice.customerName,
                        total: matchedInvoice.total,
                        paymentStatus: matchedInvoice.paymentStatus
                    },
                    candidates: []
                };
            }

            // Score every unpaid invoice
            const scored = unpaid.map(inv => ({
                invoice: inv,
                ...(_scoreMatch(deposit, inv))
            })).filter(c => c.score > 0)
              .sort((a, b) => b.score - a.score)
              .slice(0, 5);

            const top = scored[0];
            return {
                depositDate: deposit.date,
                depositAmount: deposit.amount,
                sourceHint: deposit.sourceHint,
                notes: deposit.notes,
                alreadyMatched: false,
                suggestion: top ? {
                    _id: top.invoice._id,
                    invoiceNumber: top.invoice.invoiceNumber,
                    customerName: top.invoice.customerName,
                    total: top.invoice.total,
                    paymentStatus: top.invoice.paymentStatus,
                    invoiceDate: top.invoice.date || top.invoice.createdAt,
                    score: top.score,
                    confidence: top.confidence,
                    reasons: top.reasons
                } : null,
                candidates: scored.map(c => ({
                    _id: c.invoice._id,
                    invoiceNumber: c.invoice.invoiceNumber,
                    customerName: c.invoice.customerName,
                    total: c.invoice.total,
                    paymentStatus: c.invoice.paymentStatus,
                    score: c.score,
                    confidence: c.confidence,
                    reasons: c.reasons
                }))
            };
        });

        // Unmatched outstanding invoices: sent/draft/unpaid that haven't been matched to any deposit
        const matchedInvoiceIds = new Set();
        proposals.forEach(p => {
            if (p.alreadyMatched && p.matchedInvoice) matchedInvoiceIds.add(String(p.matchedInvoice._id));
        });
        const unmatchedOutstanding = unpaid
            .filter(inv => !matchedInvoiceIds.has(String(inv._id)))
            .map(inv => ({
                _id: inv._id,
                invoiceNumber: inv.invoiceNumber,
                customerName: inv.customerName,
                total: inv.total,
                paymentStatus: inv.paymentStatus,
                date: inv.date || inv.createdAt
            }));

        res.json({
            generatedAt: new Date().toISOString(),
            depositCount: customerDeposits.length,
            loanInCount: loanInDeposits.length,
            internalCount: internalDeposits.length,
            proposals,
            unmatchedOutstanding,
            loanIns: loanInDeposits.map(d => ({ date: d.date, amount: d.amount, source: d.sourceHint, notes: d.notes }))
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

app.post('/api/admin/deposit-match/confirm', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        const { depositDate, depositAmount, invoiceId } = req.body || {};
        if (!depositDate || !depositAmount || !invoiceId) {
            return res.status(400).json({ error: 'depositDate, depositAmount, invoiceId required' });
        }
        const invoice = await Invoice.findById(invoiceId);
        if (!invoice) return res.status(404).json({ error: 'Invoice not found' });

        invoice.paymentStatus = 'paid';
        invoice.amountPaid = Number(invoice.total) || 0;
        invoice.paidAt = new Date();
        invoice.depositRef = {
            date: depositDate,
            amount: Number(depositAmount),
            confirmedBy: req.user.name || req.user.email,
            confirmedAt: new Date().toISOString()
        };
        await invoice.save();

        res.json({
            ok: true,
            invoice: {
                _id: invoice._id,
                invoiceNumber: invoice.invoiceNumber,
                paymentStatus: invoice.paymentStatus,
                amountPaid: invoice.amountPaid,
                depositRef: invoice.depositRef
            }
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ---- RECONCILIATION CENTER (partner tier) ----
// Single page that consolidates every piece of the AcreProfit financial
// picture Kyle and Ty need to see together: lender balances (M77 Ag,
// M5 Ag), customer A/R, supplier A/P, chemical inventory, cash position.
// Reads from banking.json (loans, repayments, deposits), bank-deposits.json
// (deposits classified), chemical-purchases.json (supplier purchases),
// and live DB for A/R + inventory.
app.get('/api/admin/reconciliation/center', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        // Load the three static JSON sources
        let banking = {};
        let deposits = {};
        let purchases = {};
        try {
            banking = JSON.parse(require('fs').readFileSync(BANKING_JSON_PATH, 'utf8'));
        } catch (err) {
            console.warn('[reconciliation] banking.json read failed:', err.message);
        }
        try {
            deposits = JSON.parse(require('fs').readFileSync(BANK_DEPOSITS_JSON_PATH, 'utf8'));
        } catch (err) {
            console.warn('[reconciliation] bank-deposits.json read failed:', err.message);
        }
        try {
            purchases = JSON.parse(require('fs').readFileSync(CHEMICAL_PURCHASES_JSON_PATH, 'utf8'));
        } catch (err) {
            console.warn('[reconciliation] chemical-purchases.json read failed:', err.message);
        }

        // Live A/R from Invoice collection
        let arOutstanding = 0, arCount = 0, arPastDue = 0, arPastDueCount = 0;
        let revenueCollected = 0, revenueCollectedCount = 0;
        let draftCount = 0, draftAmount = 0;
        try {
            const invoices = await Invoice.find({ status: { $ne: 'void' } })
                .select('total amountPaid paymentStatus status date dueDate')
                .lean();
            const now = new Date();
            invoices.forEach(inv => {
                const total = Number(inv.total) || 0;
                const paid = Number(inv.amountPaid) || 0;
                const outstanding = Math.max(0, total - paid);
                if (inv.status === 'draft') {
                    draftCount++;
                    draftAmount += total;
                    return;
                }
                if ((inv.paymentStatus || 'unpaid') === 'paid') {
                    revenueCollected += paid || total;
                    revenueCollectedCount++;
                } else {
                    arCount++;
                    arOutstanding += outstanding;
                    if (inv.dueDate && new Date(inv.dueDate) < now) {
                        arPastDueCount++;
                        arPastDue += outstanding;
                    }
                }
            });
        } catch (err) {
            console.warn('[reconciliation] Invoice read failed:', err.message);
        }

        // Inventory value: prefer the hand-counted snapshot in banking.json
        // (from Kyle's photos + Ty's PDF). Fall back to the live Inventory
        // collection summed across every location only if the snapshot is
        // missing. Audit finding A fix (2026-11-29): the previous fallback
        // queried Chemical.quantityOnHand — a field that doesn't exist on
        // the Chemical schema — so it always returned 0. Real on-hand is
        // on Inventory docs, keyed by (chemicalId, location).
        let inventoryValue = 0, inventoryItems = 0, inventorySource = 'none';
        if (banking.physicalInventoryOnHand && banking.physicalInventoryOnHand.totalValue !== undefined) {
            inventoryValue = Number(banking.physicalInventoryOnHand.totalValue) || 0;
            inventoryItems = Array.isArray(banking.physicalInventoryOnHand.locations)
                ? banking.physicalInventoryOnHand.locations.length
                : 0;
            inventorySource = 'physical-snapshot';
        } else {
            try {
                const invRows = await Inventory.find({ quantityOnHand: { $gt: 0 } })
                    .select('chemicalId location quantityOnHand averageCost lastCost')
                    .lean();
                invRows.forEach(r => {
                    const qty = Number(r.quantityOnHand) || 0;
                    const cost = Number(r.averageCost) || Number(r.lastCost) || 0;
                    if (qty > 0) {
                        inventoryValue += qty * cost;
                        inventoryItems++;
                    }
                });
                inventorySource = 'mongo-inventory-live';
            } catch (err) {
                console.warn('[reconciliation] Inventory read failed:', err.message);
            }
        }

        // Derived: supplier purchases totals from static JSON
        const purchaseRows = Array.isArray(purchases.purchases) ? purchases.purchases : [];
        const supplierTotals = {};
        purchaseRows.forEach(p => {
            const key = p.supplier || 'Unknown';
            if (!supplierTotals[key]) {
                supplierTotals[key] = { supplier: key, total: 0, invoiceCount: 0 };
            }
            supplierTotals[key].total += Number(p.totalCost) || 0;
            supplierTotals[key].invoiceCount += 1;
        });
        const supplierPurchases = Object.values(supplierTotals).sort((a, b) => b.total - a.total);
        const totalPurchased = supplierPurchases.reduce((s, r) => s + r.total, 0);

        // Lender balances from banking.json — the data lives nested under
        // loansFromRelatedEntities.outstandingLoanBalances in the canonical
        // file. Fall back to the top-level path for older snapshots.
        const lenderBalances =
            (banking.loansFromRelatedEntities && banking.loansFromRelatedEntities.outstandingLoanBalances) ||
            banking.outstandingLoanBalances ||
            {};
        const m77Ag = lenderBalances.m77Ag || null;
        const m5Ag = lenderBalances.m5Ag || null;
        // The per-lender detail (originations list) also lives nested.
        const m77Detail = banking.loansFromRelatedEntities && banking.loansFromRelatedEntities.outstandingLoanBalances && banking.loansFromRelatedEntities.outstandingLoanBalances.m77Ag;
        const m5Detail  = banking.loansFromRelatedEntities && banking.loansFromRelatedEntities.outstandingLoanBalances && banking.loansFromRelatedEntities.outstandingLoanBalances.m5Ag;

        // Cash position from banking.json
        const cashBalance = (banking.primaryAccount && banking.primaryAccount.currentBalance) || 0;
        const cashAsOf = (banking.primaryAccount && banking.primaryAccount.balanceAsOf) || null;

        // Deposits summary from bank-deposits.json
        const depositRows = Array.isArray(deposits.deposits) ? deposits.deposits : [];
        const customerDeposits = depositRows.filter(d => d.kind === 'customer');
        const loanInDeposits   = depositRows.filter(d => d.kind === 'loanIn');
        const totalCustomerDeposits = customerDeposits.reduce((s, d) => s + (Number(d.amount) || 0), 0);
        const totalLoanIns          = loanInDeposits.reduce((s, d) => s + (Number(d.amount) || 0), 0);

        // Total loan paydowns out
        const m77Paid = (m77Ag && m77Ag.repaidYTD) || 0;
        const m5Paid  = (m5Ag && m5Ag.repaidYTD) || 0;
        const totalLoanPaydownsOut = m77Paid + m5Paid;

        // Total supplier payments out (ACH / wire out that paid suppliers directly)
        const supplierPayments = Array.isArray(banking.supplierPayments) ? banking.supplierPayments : [];
        const totalSupplierPaymentsOut = supplierPayments.reduce((s, r) => s + (Number(r.amount) || 0), 0);

        // Equity estimate (net position)
        // Assets: cash + inventory + A/R
        // Liabilities: lender balances
        // Equity = assets - liabilities
        const m77Balance = (m77Ag && m77Ag.balanceOwed) || 0;
        const m5Balance  = (m5Ag && m5Ag.balanceOwed) || 0;
        const totalLenderBalance = m77Balance + m5Balance;
        const equityEstimate = cashBalance + inventoryValue + arOutstanding - totalLenderBalance;

        res.json({
            generatedAt: new Date().toISOString(),
            cash: {
                balance: cashBalance,
                asOf: cashAsOf
            },
            customers: {
                revenueCollectedYTD: Math.round(revenueCollected * 100) / 100,
                revenueCollectedCount,
                arOutstanding: Math.round(arOutstanding * 100) / 100,
                arCount,
                arPastDue: Math.round(arPastDue * 100) / 100,
                arPastDueCount,
                drafts: draftCount,
                draftAmount: Math.round(draftAmount * 100) / 100,
                totalCustomerDepositsYTD: Math.round(totalCustomerDeposits * 100) / 100
            },
            suppliers: {
                totalPurchased: Math.round(totalPurchased * 100) / 100,
                bySupplier: supplierPurchases.map(r => ({
                    supplier: r.supplier,
                    total: Math.round(r.total * 100) / 100,
                    invoiceCount: r.invoiceCount
                })),
                totalPaidDirectly: Math.round(totalSupplierPaymentsOut * 100) / 100,
                supplierPayments
            },
            inventory: {
                value: Math.round(inventoryValue * 100) / 100,
                items: inventoryItems,
                source: inventorySource,
                locations: (banking.physicalInventoryOnHand && Array.isArray(banking.physicalInventoryOnHand.locations))
                    ? banking.physicalInventoryOnHand.locations
                    : []
            },
            lenders: {
                totalBalance: Math.round(totalLenderBalance * 100) / 100,
                totalPaidYTD: Math.round(totalLoanPaydownsOut * 100) / 100,
                totalLoanInsYTD: Math.round(totalLoanIns * 100) / 100,
                m77Ag: m77Ag ? {
                    originated: m77Ag.originatedYTD_confirmed || m77Ag.originatedYTD || 0,
                    repaid: m77Paid,
                    balance: m77Balance,
                    originations: (banking.loanRepaymentsOut && banking.loanRepaymentsOut.m77AgLoanRepayments && banking.loanRepaymentsOut.m77AgLoanRepayments.transactions) || []
                } : null,
                m5Ag: m5Ag ? {
                    originated: m5Ag.originatedYTD_confirmed || m5Ag.originatedYTD || 0,
                    repaid: m5Paid,
                    balance: m5Balance,
                    originations: (banking.loanRepaymentsOut && banking.loanRepaymentsOut.m5AgLoanRepayments && banking.loanRepaymentsOut.m5AgLoanRepayments.transactions) || []
                } : null
            },
            equity: {
                estimate: Math.round(equityEstimate * 100) / 100,
                assets: {
                    cash: cashBalance,
                    inventory: Math.round(inventoryValue * 100) / 100,
                    arOutstanding: Math.round(arOutstanding * 100) / 100,
                    total: Math.round((cashBalance + inventoryValue + arOutstanding) * 100) / 100
                },
                liabilities: {
                    lenderBalances: Math.round(totalLenderBalance * 100) / 100,
                    total: Math.round(totalLenderBalance * 100) / 100
                }
            },
            distributionPolicy: banking.distributionPolicy || null
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ---- CHEMICAL LEDGER (partner tier) ----
// Per-product ledger: purchased (from parsed supplier statements in
// server/chemical-purchases.json) vs. sold (live aggregate of all
// Invoice.items) vs. on-hand (live sum across all Inventory locations
// for each chemicalId). The product-name match between suppliers and
// the AcreProfit catalog is fuzzy — the UI surfaces mismatches so
// partners can confirm which supplier product maps to which catalog
// product.
function _normalizeProductName(name) {
    return String(name || '').toLowerCase().replace(/\s+/g, ' ').trim();
}

app.get('/api/admin/chemical-ledger/summary', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        // 1. Purchases from static JSON
        let purchases;
        try {
            purchases = JSON.parse(require('fs').readFileSync(CHEMICAL_PURCHASES_JSON_PATH, 'utf8'));
        } catch (err) {
            return res.status(500).json({ error: 'Could not read chemical purchases: ' + err.message });
        }
        const purchaseRows = Array.isArray(purchases.purchases) ? purchases.purchases : [];

        // 2. Sold aggregated from Invoice.items (exclude voided invoices)
        let invoiceAgg = [];
        try {
            invoiceAgg = await Invoice.aggregate([
                { $match: { status: { $ne: 'void' } } },
                { $unwind: '$items' },
                { $group: {
                    _id: { productName: '$items.productName', unit: '$items.unit' },
                    totalQty: { $sum: '$items.quantity' },
                    totalRevenue: { $sum: '$items.totalPrice' },
                    invoiceCount: { $addToSet: '$_id' }
                }}
            ]);
        } catch (err) {
            console.warn('[chemical-ledger] Invoice aggregation failed:', err.message);
        }

        // 3. On-hand live from the Inventory collection, summed across locations.
        // Audit finding A fix (2026-11-29): previously this queried
        // Chemical.quantityOnHand — a nonexistent field — so every row's on-hand
        // was 0 and every product showed a huge negative delta in the ledger
        // report. We now aggregate by chemicalId in Inventory (where on-hand is
        // actually tracked) and join back to Chemical for name/unit/pricing.
        let chemicals = [];
        try {
            const chemicalDocs = await Chemical.find({}).select('productName unit packSize averageCost sellPrice').lean();
            const invByChemical = await Inventory.aggregate([
                { $group: {
                    _id: '$chemicalId',
                    totalOnHand: { $sum: '$quantityOnHand' },
                    avgOfAverageCost: { $avg: '$averageCost' },
                    latestLastCost: { $max: '$lastCost' }
                }}
            ]);
            const invMap = new Map(invByChemical.map(r => [String(r._id), r]));
            chemicals = chemicalDocs.map(c => {
                const liveInv = invMap.get(String(c._id));
                return {
                    ...c,
                    quantityOnHand: liveInv ? Number(liveInv.totalOnHand) || 0 : 0,
                    averageCost: Number(c.averageCost) || (liveInv ? Number(liveInv.avgOfAverageCost) || 0 : 0)
                };
            });
        } catch (err) {
            console.warn('[chemical-ledger] Chemical/Inventory read failed:', err.message);
        }

        // Group purchases by normalized product name
        const purchasedByProduct = {};
        purchaseRows.forEach(p => {
            const key = _normalizeProductName(p.product);
            if (!purchasedByProduct[key]) {
                purchasedByProduct[key] = {
                    productName: p.product,
                    unit: p.unit,
                    totalQty: 0,
                    totalCost: 0,
                    purchaseCount: 0,
                    suppliers: new Set(),
                    lastPurchaseDate: null
                };
            }
            const agg = purchasedByProduct[key];
            agg.totalQty += Number(p.qty) || 0;
            agg.totalCost += Number(p.totalCost) || 0;
            agg.purchaseCount += 1;
            agg.suppliers.add(p.supplier);
            if (!agg.lastPurchaseDate || (p.date && p.date > agg.lastPurchaseDate)) {
                agg.lastPurchaseDate = p.date;
            }
        });

        // Build sold-by-product map (normalized)
        const soldByProduct = {};
        invoiceAgg.forEach(row => {
            const key = _normalizeProductName(row._id.productName);
            if (!soldByProduct[key]) {
                soldByProduct[key] = {
                    productName: row._id.productName,
                    unit: row._id.unit || null,
                    totalQty: 0,
                    totalRevenue: 0,
                    invoiceCount: 0
                };
            }
            const agg = soldByProduct[key];
            agg.totalQty += Number(row.totalQty) || 0;
            agg.totalRevenue += Number(row.totalRevenue) || 0;
            agg.invoiceCount += (row.invoiceCount || []).length;
        });

        // On-hand by product (normalized)
        const onHandByProduct = {};
        chemicals.forEach(c => {
            const key = _normalizeProductName(c.productName);
            onHandByProduct[key] = {
                productName: c.productName,
                unit: c.unit || null,
                packSize: c.packSize || null,
                quantityOnHand: Number(c.quantityOnHand) || 0,
                averageCost: Number(c.averageCost) || 0,
                sellPrice: Number(c.sellPrice) || 0
            };
        });

        // Union of all products across the three sources
        const allKeys = new Set([
            ...Object.keys(purchasedByProduct),
            ...Object.keys(soldByProduct),
            ...Object.keys(onHandByProduct)
        ]);

        const products = Array.from(allKeys).map(key => {
            const p = purchasedByProduct[key] || { productName: null, unit: null, totalQty: 0, totalCost: 0, purchaseCount: 0, suppliers: new Set(), lastPurchaseDate: null };
            const s = soldByProduct[key]        || { productName: null, unit: null, totalQty: 0, totalRevenue: 0, invoiceCount: 0 };
            const h = onHandByProduct[key]      || { productName: null, unit: null, packSize: null, quantityOnHand: 0, averageCost: 0, sellPrice: 0 };
            const displayName = p.productName || s.productName || h.productName || key;
            const expectedOnHand = (p.totalQty || 0) - (s.totalQty || 0);
            const actualOnHand = h.quantityOnHand || 0;
            const delta = actualOnHand - expectedOnHand;
            return {
                key,
                productName: displayName,
                unit: p.unit || s.unit || h.unit,
                purchased: {
                    qty: Math.round((p.totalQty || 0) * 100) / 100,
                    cost: Math.round((p.totalCost || 0) * 100) / 100,
                    count: p.purchaseCount,
                    suppliers: Array.from(p.suppliers || []),
                    lastDate: p.lastPurchaseDate
                },
                sold: {
                    qty: Math.round((s.totalQty || 0) * 100) / 100,
                    revenue: Math.round((s.totalRevenue || 0) * 100) / 100,
                    invoiceCount: s.invoiceCount
                },
                onHand: {
                    actual: Math.round(actualOnHand * 100) / 100,
                    expected: Math.round(expectedOnHand * 100) / 100,
                    delta: Math.round(delta * 100) / 100,
                    averageCost: h.averageCost,
                    sellPrice: h.sellPrice
                },
                inSources: {
                    purchases: !!purchasedByProduct[key],
                    invoices: !!soldByProduct[key],
                    catalog: !!onHandByProduct[key]
                }
            };
        });

        products.sort((a, b) => (b.purchased.cost || 0) - (a.purchased.cost || 0));

        res.json({
            generatedAt: new Date().toISOString(),
            productsCount: products.length,
            totals: {
                totalPurchased: Math.round(products.reduce((s, p) => s + (p.purchased.cost || 0), 0) * 100) / 100,
                totalSoldRevenue: Math.round(products.reduce((s, p) => s + (p.sold.revenue || 0), 0) * 100) / 100,
                totalOnHandValue: Math.round(products.reduce((s, p) => s + (p.onHand.actual || 0) * (p.onHand.averageCost || 0), 0) * 100) / 100
            },
            products
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

app.get('/api/admin/chemical-ledger/product-customers', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        const { product } = req.query;
        if (!product) return res.status(400).json({ error: 'product query param required' });
        const key = _normalizeProductName(product);

        // Find all invoices containing this product (name match is normalized)
        const invoices = await Invoice.find({ status: { $ne: 'void' } })
            .select('invoiceNumber customerId customerName items paymentStatus totalAmount createdAt date')
            .lean();

        const rows = [];
        invoices.forEach(inv => {
            (inv.items || []).forEach(item => {
                if (_normalizeProductName(item.productName) === key) {
                    rows.push({
                        invoiceId: inv._id,
                        invoiceNumber: inv.invoiceNumber,
                        customerName: inv.customerName || '(unknown)',
                        date: inv.date || inv.createdAt,
                        paymentStatus: inv.paymentStatus || 'unknown',
                        qty: Number(item.quantity) || 0,
                        unit: item.unit,
                        unitPrice: Number(item.unitPrice) || 0,
                        totalPrice: Number(item.totalPrice) || 0
                    });
                }
            });
        });

        // Aggregate by customer too
        const byCustomer = {};
        rows.forEach(r => {
            if (!byCustomer[r.customerName]) {
                byCustomer[r.customerName] = { customerName: r.customerName, totalQty: 0, totalRevenue: 0, invoiceCount: 0 };
            }
            byCustomer[r.customerName].totalQty += r.qty;
            byCustomer[r.customerName].totalRevenue += r.totalPrice;
            byCustomer[r.customerName].invoiceCount += 1;
        });

        rows.sort((a, b) => new Date(b.date || 0) - new Date(a.date || 0));

        res.json({
            product,
            lines: rows,
            byCustomer: Object.values(byCustomer).sort((a, b) => b.totalQty - a.totalQty)
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ---- BUSINESS DOCUMENT UPLOADS (partner tier) ----
// Fixed-slot uploader: each slot name maps to exactly one file at a time.
// Priority slots Ty asked for: articles, pesticideDealerLicense, salesTaxLicense.
// Upload replaces the slot's file; download streams whatever's current. All
// state lives in business.json → partnerDocuments.<slot>.
const PARTNER_DOC_SLOTS = {
    'articles':                 { label: 'Articles of Incorporation / Organization' },
    'pesticideDealerLicense':   { label: 'CO Pesticide Dealer License (reselling)' },
    'salesTaxLicense':          { label: 'CO Sales Tax License (reselling)' },
    'operatingAgreement':       { label: 'Operating Agreement' },
    'operatingAgreementAmendment': { label: 'Operating Agreement — Amendments' },
    'bylaws':                   { label: 'Bylaws' },
    'einLetter':                { label: 'EIN Confirmation Letter (CP 575)' },
    'commercialApplicatorLicense': { label: 'CO Commercial Applicator License' },
    'generalLiabilityCoi':      { label: 'General Liability Insurance COI' }
};

app.get('/api/admin/business/document-slots', authMiddleware, partnerMiddleware, (req, res) => {
    try {
        const b = JSON.parse(require('fs').readFileSync(BUSINESS_JSON_PATH, 'utf8'));
        const partnerDocs = b.partnerDocuments || {};
        const slots = Object.entries(PARTNER_DOC_SLOTS).map(([key, meta]) => ({
            slot: key,
            label: meta.label,
            file: partnerDocs[key] || null
        }));
        res.json({ slots });
    } catch (err) {
        res.status(500).json({ error: 'Could not read document slots: ' + err.message });
    }
});

let uploadBusinessDoc;
if (multer) {
    uploadBusinessDoc = multer({
        storage: multer.diskStorage({
            destination: (req, file, cb) => cb(null, businessDocsPath),
            filename: (req, file, cb) => {
                const ext = require('path').extname(file.originalname).toLowerCase();
                const slot = req.params.slot;
                const ts = Date.now();
                cb(null, `${slot}-${ts}${ext}`);
            }
        }),
        limits: { fileSize: 15 * 1024 * 1024 }, // 15MB
        fileFilter: (req, file, cb) => {
            const allowed = ['application/pdf', 'image/jpeg', 'image/png', 'image/gif'];
            if (allowed.includes(file.mimetype)) cb(null, true);
            else cb(new Error('Invalid file type. Allowed: PDF, JPEG, PNG, GIF'));
        }
    });
}

app.post('/api/admin/business/documents/:slot', authMiddleware, partnerMiddleware, (req, res) => {
    const { slot } = req.params;
    if (!PARTNER_DOC_SLOTS[slot]) {
        return res.status(400).json({ error: 'Unknown document slot: ' + slot });
    }
    if (!uploadBusinessDoc) {
        return res.status(500).json({ error: 'File upload not configured on this server' });
    }
    uploadBusinessDoc.single('document')(req, res, (err) => {
        if (err) return res.status(400).json({ error: err.message });
        if (!req.file) return res.status(400).json({ error: 'No file uploaded' });
        try {
            const b = JSON.parse(require('fs').readFileSync(BUSINESS_JSON_PATH, 'utf8'));
            if (!b.partnerDocuments) b.partnerDocuments = {};
            // Delete the previous file for this slot, if any, before replacing.
            const prev = b.partnerDocuments[slot];
            if (prev && prev.storedName) {
                try {
                    const prevPath = require('path').join(businessDocsPath, prev.storedName);
                    if (require('fs').existsSync(prevPath)) require('fs').unlinkSync(prevPath);
                } catch (_) { /* best effort */ }
            }
            b.partnerDocuments[slot] = {
                originalName: req.file.originalname,
                storedName: req.file.filename,
                mimeType: req.file.mimetype,
                size: req.file.size,
                uploadedBy: req.user.name || req.user.email,
                uploadedAt: new Date().toISOString()
            };
            if (b._meta) {
                b._meta.lastUpdated = new Date().toISOString().slice(0, 10);
                b._meta.editedBy = req.user.name || req.user.email;
            }
            require('fs').writeFileSync(BUSINESS_JSON_PATH, JSON.stringify(b, null, 2));
            res.json({ ok: true, slot, file: b.partnerDocuments[slot] });
        } catch (writeErr) {
            res.status(500).json({ error: 'Saved file but could not record it: ' + writeErr.message });
        }
    });
});

app.get('/api/admin/business/documents/:slot', authMiddleware, partnerMiddleware, (req, res) => {
    const { slot } = req.params;
    if (!PARTNER_DOC_SLOTS[slot]) {
        return res.status(400).json({ error: 'Unknown document slot: ' + slot });
    }
    try {
        const b = JSON.parse(require('fs').readFileSync(BUSINESS_JSON_PATH, 'utf8'));
        const entry = b.partnerDocuments && b.partnerDocuments[slot];
        if (!entry || !entry.storedName) {
            return res.status(404).json({ error: 'No document uploaded for ' + PARTNER_DOC_SLOTS[slot].label });
        }
        // Resolve + verify the file is still inside businessDocsPath.
        const fp = require('path').join(businessDocsPath, entry.storedName);
        const resolved = require('path').resolve(fp);
        if (!resolved.startsWith(require('path').resolve(businessDocsPath))) {
            return res.status(400).json({ error: 'Invalid stored path' });
        }
        if (!require('fs').existsSync(resolved)) {
            return res.status(404).json({ error: 'File missing from disk — re-upload required' });
        }
        res.setHeader('Content-Type', entry.mimeType || 'application/octet-stream');
        res.setHeader('Content-Disposition', `inline; filename="${entry.originalName.replace(/"/g, '')}"`);
        require('fs').createReadStream(resolved).pipe(res);
    } catch (err) {
        res.status(500).json({ error: 'Could not stream document: ' + err.message });
    }
});

app.delete('/api/admin/business/documents/:slot', authMiddleware, partnerMiddleware, (req, res) => {
    const { slot } = req.params;
    if (!PARTNER_DOC_SLOTS[slot]) {
        return res.status(400).json({ error: 'Unknown document slot: ' + slot });
    }
    try {
        const b = JSON.parse(require('fs').readFileSync(BUSINESS_JSON_PATH, 'utf8'));
        const entry = b.partnerDocuments && b.partnerDocuments[slot];
        if (!entry || !entry.storedName) {
            return res.status(404).json({ error: 'Nothing to delete for this slot' });
        }
        try {
            const fp = require('path').join(businessDocsPath, entry.storedName);
            if (require('fs').existsSync(fp)) require('fs').unlinkSync(fp);
        } catch (_) { /* best effort */ }
        delete b.partnerDocuments[slot];
        if (b._meta) {
            b._meta.lastUpdated = new Date().toISOString().slice(0, 10);
            b._meta.editedBy = req.user.name || req.user.email;
        }
        require('fs').writeFileSync(BUSINESS_JSON_PATH, JSON.stringify(b, null, 2));
        res.json({ ok: true });
    } catch (err) {
        res.status(500).json({ error: 'Could not delete document: ' + err.message });
    }
});

// Get all customers (admin only) - with search support
// Create a new customer (admin only)
app.post('/api/admin/customers', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { name, email, password, phone, farm, crops, state, acres, representativeId } = req.body;

        if (!name || !email) {
            return res.status(400).json({ error: 'Name and email are required' });
        }

        const existingUser = await User.findOne({ email: email.toLowerCase() });
        if (existingUser) {
            return res.status(400).json({ error: 'Email already registered' });
        }

        // Resolve the selected pickup/distributor slug (e.g. "kyle") to that
        // distributor's actual User _id so the customer's `representative` is a
        // real foreign key the dashboard/commission rollups join on. This is the
        // attribution fix: previously `representative` was set to the creating
        // admin's id, so customers never attributed to their distributor. Fall
        // back to the creating admin only if the slug can't be resolved, so
        // customer creation never fails.
        const repSlug = representativeId || 'kyle';
        const distributor = await User.findOne({ role: { $in: ['distributor', 'partner'] }, representativeId: repSlug }).select('_id');

        // Per-user random temp password. Admin can pass a specific password
        // to override; otherwise we generate one and surface it in the response
        // so the admin UI can show it once (and only once) for the admin to
        // read to the customer. mustChangePassword=true forces rotation at
        // first login.
        const generatedTempPassword = password ? null : generateTempPassword();
        const user = new User({
            name,
            email: email.toLowerCase(),
            password: password || generatedTempPassword,
            phone,
            farm: {
                name: farm || '',
                acres: acres || 0,
                state: state || ''
            },
            crops: crops || [],
            representativeId: repSlug, // String slug - pickup location (kept, additive)
            representative: distributor ? distributor._id : req.user._id, // ObjectId FK to the distributor
            role: 'customer',
            mustChangePassword: true
        });

        await user.save();

        const savedUser = await User.findById(user._id)
            .select('-password')
            .populate('representative', 'name email');

        // Attach the generated temp password to the response ONCE — not stored
        // anywhere after this. Admin UI should display + offer copy-to-clipboard.
        const payload = savedUser.toObject();
        if (generatedTempPassword) payload._tempPassword = generatedTempPassword;
        res.status(201).json(payload);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Quick diagnostic — counts only, no payload. Returns active/archived/
// unassigned/by-rep tallies so admin can tell at a glance whether "No
// customers yet" means "DB is empty" or "they're archived" or "they're on
// a different rep". Superadmin only.
app.get('/api/admin/customers/count', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const total = await User.countDocuments({ role: 'customer' });
        const active = await User.countDocuments({ role: 'customer', isActive: { $ne: false } });
        const archived = await User.countDocuments({ role: 'customer', isActive: false });
        const unassigned = await User.countDocuments({
            role: 'customer',
            isActive: { $ne: false },
            $or: [{ representative: { $exists: false } }, { representative: null }]
        });
        const byRep = await User.aggregate([
            { $match: { role: 'customer', isActive: { $ne: false }, representative: { $ne: null } } },
            { $group: { _id: '$representative', count: { $sum: 1 } } }
        ]);
        res.json({ total, active, archived, unassigned, byRep });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

app.get('/api/admin/customers', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { search } = req.query;
        let query = { role: 'customer' };

        // Hide archived customers by default.
        // Superadmin can pass ?includeArchived=true to see them.
        if (req.query.includeArchived !== 'true' || req.user.role !== 'superadmin') {
            query.isActive = { $ne: false };
        }

        // If not superadmin, only show their own customers
        if (isDistributor(req.user)) {
            query.representative = req.user._id;
        }

        // Add search filter if provided
        if (search) {
            const searchRegex = new RegExp(search, 'i');
            query.$or = [
                { name: searchRegex },
                { email: searchRegex },
                { 'farm.name': searchRegex },
                { 'farm.state': searchRegex }
            ];
        }

        const customers = await User.find(query)
            .select('-password')
            .populate('representative', 'name email')
            .sort({ name: 1 });
        res.json(customers);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ MULTI-COLLECTION ORDER READ HELPERS ============
// Admin-created orders land in the legacy Order collection (POST /api/admin/
// orders/for-customer at line 5296 writes new Order({...})). Customer-placed
// orders land in ChemicalOrder. These helpers merge both so admin read paths
// surface a complete picture without the frontend needing to know about two
// collections. Write paths are unchanged - cleanup of the legacy write is a
// separate migration conversation.

// Normalize a doc for list views. Frontend modal card reads crop/acres/
// totalCost; ChemicalOrder uses sprayParams.crop/totalAcres/total, so we
// project onto the legacy names. Detail view already handles both shapes.
function normalizeListOrder(doc, source) {
    const o = doc && doc.toObject ? doc.toObject() : (doc || {});
    if (source === 'chemical') {
        if (o.crop === undefined || o.crop === null) {
            o.crop = o.sprayParams?.crop || o.orderType || 'General';
        }
        if (o.acres === undefined || o.acres === null) {
            o.acres = o.totalAcres || 0;
        }
        if (o.totalCost === undefined || o.totalCost === null) {
            o.totalCost = o.total || 0;
        }
    }
    // Project a unified items[] shape so my-orders.html (and any other
    // consumer of findOrdersInBothCollections) can render both collections
    // with one template. Legacy Order stores line items in `chemicals[]`;
    // ChemicalOrder already stores them in `items[]`.
    // V1 scope: chemicals[] only. seeds[] and pivotBio[] deferred — self-
    // serve calculator path doesn't populate them; add on demand.
    if (source === 'legacy' && !Array.isArray(o.items)) {
        o.items = (o.chemicals || []).map(c => ({
            productName: c.name,
            quantity: c.packagesNeeded,
            unit: c.packageUnit || 'units',
            totalPrice: c.totalPrice
        }));
    }
    // Unified total field. Fixes a latent my-orders.html bug where
    // `order.totalAmount` was read but existed on neither collection —
    // the template only worked via the items.reduce() fallback.
    if (o.totalAmount === undefined || o.totalAmount === null) {
        o.totalAmount = o.totalCost || o.total || 0;
    }
    o._sourceCollection = source;
    return o;
}

// List fetch across both collections. Merges, sorts by createdAt desc,
// returns optional slice. totalCount reflects the full union, not the slice.
async function findOrdersInBothCollections(userQuery, opts = {}) {
    const { limit = null } = opts;
    const [legacy, chem] = await Promise.all([
        Order.find(userQuery)
            .populate('userId', 'name email phone farm')
            .populate('representativeId', 'name email')
            .sort({ createdAt: -1 })
            .lean(),
        ChemicalOrder.find(userQuery)
            .populate('userId', 'name email phone farm')
            .populate('representativeId', 'name email')
            .sort({ createdAt: -1 })
            .lean()
    ]);
    const merged = [
        ...legacy.map(o => normalizeListOrder(o, 'legacy')),
        ...chem.map(o => normalizeListOrder(o, 'chemical'))
    ].sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
    const totalCount = legacy.length + chem.length;
    const orders = limit ? merged.slice(0, limit) : merged;
    return { orders, totalCount };
}

// Detail fetch: try Order first, fall back to ChemicalOrder on miss.
// No normalization - displayOrderDetail() already handles both shapes.
// Stamps _sourceCollection so future frontend code can branch if needed.
async function findOrderInEitherCollection(query) {
    const legacyDoc = await Order.findOne(query)
        .populate('userId', 'name email phone farm')
        .populate('representativeId', 'name email');
    if (legacyDoc) {
        const obj = legacyDoc.toObject();
        obj._sourceCollection = 'legacy';
        return obj;
    }
    const chemDoc = await ChemicalOrder.findOne(query)
        .populate('userId', 'name email phone farm')
        .populate('representativeId', 'name email');
    if (chemDoc) {
        const obj = chemDoc.toObject();
        obj._sourceCollection = 'chemical';
        return obj;
    }
    return null;
}

// Archive / unarchive a customer (superadmin only)
app.put('/api/admin/customers/:id/archive', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const { archive } = req.body; // true = archive, false = unarchive
        const customer = await User.findOne({ _id: req.params.id, role: 'customer' });
        if (!customer) return res.status(404).json({ error: 'Customer not found' });

        customer.isActive = archive === true ? false : true;
        await customer.save();

        res.json({
            message: archive ? 'Customer archived' : 'Customer reactivated',
            customer: { _id: customer._id, name: customer.name, isActive: customer.isActive }
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single customer details (admin only)
app.get('/api/admin/customers/:customerId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const customer = await User.findById(req.params.customerId)
            .select('-password')
            .populate('representative', 'name email phone');

        if (!customer || customer.role !== 'customer') {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Check access for non-superadmin (distributors can only see their customers)
        if (isDistributor(req.user) &&
            customer.representative?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Access denied' });
        }

        // Get order count and recent orders from both collections
        const { orders, totalCount } = await findOrdersInBothCollections(
            { userId: customer._id },
            { limit: 10 }
        );

        // Get recent invoices built for this customer (by any distributor)
        const invoices = await Invoice.find({ customerId: customer._id })
            .populate('representativeId', 'name email')
            .sort({ invoiceDate: -1, createdAt: -1 })
            .limit(10)
            .lean();
        const invoiceCount = await Invoice.countDocuments({ customerId: customer._id });

        res.json({
            ...customer.toObject(),
            orders,
            orderCount: totalCount,
            invoices,
            invoiceCount
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update customer details (admin only)
app.put('/api/admin/customers/:customerId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const customer = await User.findById(req.params.customerId);

        if (!customer || customer.role !== 'customer') {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Check access for non-superadmin (distributors can only edit their customers)
        if (isDistributor(req.user) &&
            customer.representative?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Access denied' });
        }

        const { name, email, phone, farm, state, acres, crops, privateApplicatorLicense } = req.body;

        // Update fields if provided
        if (name !== undefined) customer.name = name;
        if (email !== undefined) {
            const newEmail = email.toLowerCase();
            if (newEmail !== customer.email) {
                const existing = await User.findOne({ email: newEmail, _id: { $ne: customer._id } });
                if (existing) {
                    return res.status(400).json({ error: `Email ${newEmail} is already in use by ${existing.name}` });
                }
                customer.email = newEmail;
            }
        }
        if (phone !== undefined) customer.phone = phone;

        // Update farm as an object
        if (farm !== undefined || state !== undefined || acres !== undefined) {
            customer.farm = {
                ...customer.farm,
                name: farm !== undefined ? farm : customer.farm?.name,
                state: state !== undefined ? state : customer.farm?.state,
                acres: acres !== undefined ? acres : customer.farm?.acres
            };
        }

        if (crops !== undefined) customer.crops = crops;

        // Update private applicator license if provided
        if (privateApplicatorLicense !== undefined) {
            customer.privateApplicatorLicense = {
                ...(customer.privateApplicatorLicense?.toObject?.() || customer.privateApplicatorLicense || {}),
                ...privateApplicatorLicense,
                verifiedBy: privateApplicatorLicense.hasLicense ? req.user._id : undefined,
                verifiedAt: privateApplicatorLicense.hasLicense ? new Date() : undefined
            };
        }

        customer.updatedAt = new Date();
        await customer.save();

        // Cascade update: sync customer name/email/phone to all their invoices and orders
        const updateFields = {};
        if (name !== undefined) updateFields.customerName = name;
        if (email !== undefined) updateFields.customerEmail = email.toLowerCase();
        if (phone !== undefined) updateFields.customerPhone = phone;

        if (Object.keys(updateFields).length > 0) {
            updateFields.updatedAt = new Date();
            await Invoice.updateMany(
                { customerId: customer._id },
                { $set: updateFields }
            );
            const orderUpdateFields = {};
            if (name !== undefined) orderUpdateFields['contactInfo.name'] = name;
            if (email !== undefined) orderUpdateFields['contactInfo.email'] = email.toLowerCase();
            if (phone !== undefined) orderUpdateFields['contactInfo.phone'] = phone;
            if (Object.keys(orderUpdateFields).length > 0) {
                orderUpdateFields.updatedAt = new Date();
                await ChemicalOrder.updateMany(
                    { userId: customer._id },
                    { $set: orderUpdateFields }
                );
            }
        }

        res.json(customer);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Reassign customer to a different distributor (superadmin only)
app.put('/api/admin/customers/:customerId/assign', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const { distributorId } = req.body;
        const customer = await User.findById(req.params.customerId);

        if (!customer || customer.role !== 'customer') {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Find the distributor (includes partner tier — they can also be assigned as a rep)
        const distributor = await User.findById(distributorId);
        if (!distributor || !['admin', 'distributor', 'partner'].includes(distributor.role)) {
            return res.status(404).json({ error: 'Distributor not found' });
        }

        // Update customer's representative
        customer.representative = distributor._id;

        // Also update representativeId string based on distributor email
        const emailToRepId = {
            'office@togoag.com': 'kyle',
            'tymollohan77@gmail.com': 'ty',
            'ckbamford@yahoo.com': 'chad',
            'seth@acreprofit.com': 'seth'
        };
        customer.representativeId = emailToRepId[distributor.email] || customer.representativeId;

        await customer.save();

        const updated = await User.findById(customer._id)
            .select('-password')
            .populate('representative', 'name email');

        res.json(updated);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all orders for a specific customer (admin only)
app.get('/api/admin/customers/:customerId/orders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const customer = await User.findById(req.params.customerId);

        if (!customer || customer.role !== 'customer') {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Check access for non-superadmin (distributors can only see their customers' orders)
        if (isDistributor(req.user) &&
            customer.representative?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Access denied' });
        }

        const { orders } = await findOrdersInBothCollections({ userId: customer._id });

        res.json(orders);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create order on behalf of a customer (admin only)
app.post('/api/admin/orders/for-customer', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { customerId, crop, programId, acres, gpa, year, chemicals, seeds, pivotBio, totalPrice, status, notes, discountCode } = req.body;

        // Validate customer exists and admin has access
        const customer = await User.findById(customerId);
        if (!customer || customer.role !== 'customer') {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Check access for non-superadmin (distributors can only create orders for their customers)
        if (isDistributor(req.user) &&
            customer.representative?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Access denied - not your customer' });
        }

        // RUP COMPLIANCE CHECK - validates against the CUSTOMER's licenses, not the distributor's
        const allChemicalsForRupCheck = await Chemical.find({ isActive: true })
            .select('productName isRestrictedUse requiredCertifications').lean();
        const itemsForRupCheck = (chemicals || []).map(c => ({
            productName: c.name || c.productName
        }));
        const rupCompliance = await validateRupCompliance({
            customer,
            items: itemsForRupCheck,
            allChemicals: allChemicalsForRupCheck
        });
        if (!rupCompliance.ok) {
            await logAudit({
                action: 'rup_block',
                req,
                targetUser: customer._id,
                targetUserName: customer.name,
                entityType: 'Order',
                reason: 'RUP compliance check failed - blocked at admin order creation',
                after: { errors: rupCompliance.errors }
            });
            return res.status(403).json({
                error: 'Restricted Use Pesticide compliance check failed for this customer',
                rupErrors: rupCompliance.errors,
                userMessage: `${customer.name} does not have valid licenses for one or more products in this order.`
            });
        }

        // Validate discount code
        let discountType = null;
        let discountDescription = '';
        if (discountCode) {
            const code = discountCode.trim().toUpperCase();
            if (code === 'NODISTMARG') {
                discountType = 'no_dist_margin';
                discountDescription = 'No distributor margin (admin price)';
            } else if (code === 'ATCOSTAP') {
                discountType = 'at_cost';
                discountDescription = 'At cost (no markup)';
            }
        }

        // Look up chemical pricing for discount code application
        const allChemicals = discountType ? await Chemical.find({ isActive: true }).lean() : [];

        const costPerAcre = acres > 0 ? Number(new Decimal(totalPrice).div(acres).toFixed(2)) : 0;

        // Normalize chemicals array and apply discount code pricing.
        // C3a: totalDiscount accumulator runs in Decimal, written back as Number
        // at the order-payload boundary. Per-row totalPrice computes in Decimal,
        // stored as Number(toFixed(2)).
        let totalDiscountDec = new Decimal(0);
        const normalizedChemicals = (chemicals || []).map(c => {
            const name = c.name || c.productName;
            const qty = c.qty || c.quantity || 0;
            let pricePerUnit = c.pricePerUnit || c.price || 0;

            // Apply discount code pricing from server-side chemical data
            if (discountType && name) {
                const chem = allChemicals.find(ch =>
                    ch.productName === name || ch.productName.toLowerCase() === name.toLowerCase()
                );
                if (chem) {
                    const fullPrice = chem.sellPrice || pricePerUnit;
                    if (discountType === 'at_cost') {
                        pricePerUnit = chem.costPrice || fullPrice;
                    } else if (discountType === 'no_dist_margin') {
                        pricePerUnit = chem.adminPrice || fullPrice;
                    }
                    totalDiscountDec = totalDiscountDec.plus(
                        new Decimal(fullPrice).minus(pricePerUnit).times(qty)
                    );
                }
            }

            return {
                name,
                qty,
                unit: c.unit || 'gal',
                pricePerUnit,
                totalPrice: Number(new Decimal(qty).times(pricePerUnit).toFixed(2)),
                chemicalId: c.chemicalId,
                packSize: c.packSize,
                sourceSupplier: c.sourceSupplier
            };
        });

        // Recalculate total from adjusted line items if discount applied
        const adjustedTotal = discountType
            ? Number(normalizedChemicals.reduce((sum, c) => sum.plus(new Decimal(c.totalPrice || 0)), new Decimal(0)).toFixed(2))
            : totalPrice;
        const adjustedCostPerAcre = acres > 0 ? Number(new Decimal(adjustedTotal).div(acres).toFixed(2)) : 0;

        // Atomic transaction: order + inventory reservations must succeed together or not at all
        let order;
        const dbSession = await mongoose.startSession();
        try {
            await dbSession.withTransaction(async () => {
                order = new Order({
                    userId: customerId,
                    representativeId: req.user._id,
                    crop,
                    program: programId,
                    acres,
                    gpa,
                    year: year || new Date().getFullYear(),
                    chemicals: normalizedChemicals,
                    seeds,
                    pivotBio,
                    totalCost: adjustedTotal,
                    costPerAcre: adjustedCostPerAcre,
                    discount: Number(totalDiscountDec.toFixed(2)),
                    discountReason: discountDescription || undefined,
                    status: status || 'draft',
                    notes,
                    createdBy: req.user._id
                });

                await order.save({ session: dbSession });

                // Reserve inventory + calculate commissions atomically
                const chemicalIds = (chemicals || []).map(c => c.chemicalId).filter(Boolean);
                if (chemicalIds.length > 0) {
                    const chemicalPricing = await Chemical.find({ _id: { $in: chemicalIds } })
                        .select('productName costPrice adminPrice sellPrice marginDollars adminMarginDollars salePrice onSale')
                        .session(dbSession);

                    const pricingMap = {};
                    chemicalPricing.forEach(c => { pricingMap[c._id.toString()] = c; });

                    let totalRepCommissionDec = new Decimal(0);
                    let totalAdminRevenueDec = new Decimal(0);

                    for (const chem of normalizedChemicals) {
                        const qty = chem.qty || chem.quantity || 0;
                        if (chem.chemicalId && qty > 0) {
                            // Pick a real warehouse that has the stock, not blindly 'main'.
                            const pickedLocation = await _resolveSellLocation({
                                chemicalId: chem.chemicalId, quantity: qty,
                                hintedLocation: chem.location, session: dbSession
                            });
                            // Stamp the chosen location on the order item so later
                            // deduct/release knows where to go.
                            chem.location = pickedLocation;
                            await reserveInventory({
                                chemicalId: chem.chemicalId,
                                quantity: qty,
                                location: pickedLocation,
                                orderId: order._id,
                                orderNumber: `ORD-${order._id.toString().slice(-8).toUpperCase()}`,
                                userId: req.user._id,
                                notes: `Reserved for order - ${crop} (${pickedLocation})`,
                                session: dbSession
                            });

                            const pricing = pricingMap[chem.chemicalId.toString()];
                            if (pricing) {
                                const { repCommissionLine, adminRevenueLine } =
                                    computeSaleAwareLineCommission(pricing, qty, chem.pricePerUnit);
                                totalRepCommissionDec = totalRepCommissionDec.plus(new Decimal(repCommissionLine));
                                totalAdminRevenueDec = totalAdminRevenueDec.plus(new Decimal(adminRevenueLine));
                            }
                        }
                    }

                    if (totalRepCommissionDec.gt(0) || totalAdminRevenueDec.gt(0)) {
                        order.repCommission = Number(totalRepCommissionDec.toFixed(2));
                        order.adminRevenue = Number(totalAdminRevenueDec.toFixed(2));
                        await order.save({ session: dbSession });
                    }
                }
            });
        } catch (txErr) {
            await dbSession.endSession();
            console.error('Order transaction failed - rolled back:', txErr.message);
            return res.status(500).json({ error: 'Order could not be completed. No changes saved. Please try again.' });
        }
        await dbSession.endSession();

        // Send order confirmation email to customer
        const transporter = createEmailTransporter();
        if (transporter && customer.email) {
            try {
                // Fetch chemical details to get label URLs (already have chemicalIds from above)
                const chemicalDetails = chemicalIds.length > 0
                    ? await Chemical.find({ _id: { $in: chemicalIds } }).select('productName labelUrl sdsUrl')
                    : [];

                const chemicalLabelMap = {};
                chemicalDetails.forEach(c => {
                    chemicalLabelMap[c._id.toString()] = { labelUrl: c.labelUrl, sdsUrl: c.sdsUrl };
                });

                const chemicalsList = (chemicals || []).map(c => {
                    const details = chemicalLabelMap[c.chemicalId] || {};
                    const labelLink = details.labelUrl
                        ? `<a href="${details.labelUrl}" style="color: #4a7c59; margin-left: 8px;">View Label</a>`
                        : '';
                    return `<li>${c.productName || c.name} - ${c.qty || c.quantity} ${c.unit || 'units'}${labelLink}</li>`;
                }).join('');

                const frontendUrl = process.env.FRONTEND_URL || 'https://acreprofit.com';

                await transporter.sendMail({
                    from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                    to: customer.email,
                    subject: `Order Created - ${crop} (${acres} acres)`,
                    html: `
                        <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
                            <div style="background: #4a7c59; color: white; padding: 20px; text-align: center;">
                                <h1 style="margin: 0;">Acre Profit</h1>
                            </div>
                            <div style="padding: 20px; background: #f9f9f9;">
                                <h2>Order Created</h2>
                                <p>Hi ${customer.name},</p>
                                <p>An order has been created on your behalf by your representative.</p>

                                <div style="background: white; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                    <h3 style="margin-top: 0;">Order Details</h3>
                                    <p><strong>Crop:</strong> ${crop}</p>
                                    <p><strong>Acres:</strong> ${acres.toLocaleString()}</p>
                                    <p><strong>Year:</strong> ${year || new Date().getFullYear()}</p>
                                    <p><strong>Total:</strong> $${totalPrice.toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}</p>
                                    <p><strong>Status:</strong> ${status || 'Draft'}</p>
                                    ${chemicals && chemicals.length > 0 ? `
                                        <h4>Products:</h4>
                                        <ul>${chemicalsList}</ul>
                                    ` : ''}
                                    ${notes ? `<p><strong>Notes:</strong> ${notes}</p>` : ''}
                                </div>

                                <div style="background: #d1fae5; padding: 15px; border-radius: 5px; margin: 15px 0; border-left: 4px solid #10b981;">
                                    <h4 style="margin-top: 0; color: #065f46;">Ready to Pay?</h4>
                                    <p style="margin-bottom: 10px; color: #065f46;">Pay securely via bank transfer (ACH) - no fees, fast processing.</p>
                                    <a href="${frontendUrl}/my-orders.html" style="background: #10b981; color: white; padding: 10px 20px; text-decoration: none; border-radius: 5px; display: inline-block; font-weight: 600;">Pay with ACH Bank Transfer</a>
                                    <p style="margin-top: 10px; font-size: 12px; color: #065f46;">Or pay by check - contact your representative for details.</p>
                                </div>

                                <div style="background: #fff3cd; padding: 15px; border-radius: 5px; margin: 15px 0; border-left: 4px solid #ffc107;">
                                    <h4 style="margin-top: 0; color: #856404;">Product Labels & Safety Data Sheets</h4>
                                    <p style="margin-bottom: 10px; color: #856404;">Access EPA-approved labels and SDS documents for all products in your order:</p>
                                    <a href="${frontendUrl}/chemical-docs.html" style="background: #4a7c59; color: white; padding: 8px 16px; text-decoration: none; border-radius: 5px; display: inline-block;">View All Labels & SDS</a>
                                </div>

                                <p>Log in to your dashboard to view and manage your order:</p>
                                <p><a href="${frontendUrl}/dashboard.html" style="background: #4a7c59; color: white; padding: 10px 20px; text-decoration: none; border-radius: 5px; display: inline-block;">View Dashboard</a></p>

                                <p>If you have any questions, please contact your representative.</p>
                            </div>
                            <div style="padding: 15px; text-align: center; color: #666; font-size: 12px;">
                                <p>&copy; ${new Date().getFullYear()} Acre Profit. All rights reserved.</p>
                            </div>
                        </div>
                    `
                });
                console.log(`Order confirmation email sent to ${customer.email}`);
            } catch (emailError) {
                console.error('Failed to send order confirmation email:', emailError.message);
                // Don't fail the order creation if email fails
            }
        }

        res.status(201).json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Edit an order (admin only)
app.put('/api/admin/orders/:orderId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { crop, acres, chemicals, seeds, pivotBio, totalPrice, totalCost, status } = req.body;

        let query = { _id: req.params.orderId };

        // If not superadmin, can only edit their own customers' orders
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const order = await Order.findOne(query);
        if (!order) {
            return res.status(404).json({ error: 'Order not found or access denied' });
        }

        // Track inventory changes if chemicals are being modified
        if (chemicals !== undefined && order.status !== 'cancelled' && order.status !== 'archived') {
            // Convert Order chemicals format to the format updateOrderInventory expects
            const oldItems = (order.chemicals || []).map(c => ({
                chemicalId: c.chemicalId,
                quantity: c.packagesNeeded || c.qty || 0
            }));
            const newItems = chemicals.map(c => ({
                chemicalId: c.chemicalId,
                quantity: c.packagesNeeded || c.qty || c.quantity || 0
            }));

            try {
                await updateOrderInventory({
                    oldItems,
                    newItems,
                    orderId: order._id,
                    orderNumber: `ORD-${order._id.toString().slice(-8).toUpperCase()}`,
                    location: 'main',
                    userId: req.user._id
                });
            } catch (invError) {
                console.error('Inventory update warning:', invError.message);
                // Continue with order update even if inventory tracking fails
            }

            // Recalculate commissions when chemicals change
            try {
                const chemicalIds = chemicals.map(c => c.chemicalId).filter(Boolean);
                if (chemicalIds.length > 0) {
                    const chemicalPricing = await Chemical.find({ _id: { $in: chemicalIds } })
                        .select('productName costPrice adminPrice sellPrice marginDollars adminMarginDollars salePrice onSale');

                    const pricingMap = {};
                    chemicalPricing.forEach(c => {
                        pricingMap[c._id.toString()] = c;
                    });

                    let totalRepCommissionDec = new Decimal(0);
                    let totalAdminRevenueDec = new Decimal(0);

                    for (const chem of chemicals) {
                        const qty = chem.packagesNeeded || chem.qty || chem.quantity || 0;
                        if (chem.chemicalId && qty > 0) {
                            const pricing = pricingMap[chem.chemicalId.toString()];
                            if (pricing) {
                                const { repCommissionLine, adminRevenueLine } =
                                    computeSaleAwareLineCommission(pricing, qty, chem.pricePerPackage || chem.pricePerUnit);
                                totalRepCommissionDec = totalRepCommissionDec.plus(new Decimal(repCommissionLine));
                                totalAdminRevenueDec = totalAdminRevenueDec.plus(new Decimal(adminRevenueLine));
                            }
                        }
                    }

                    order.repCommission = Number(totalRepCommissionDec.toFixed(2));
                    order.adminRevenue = Number(totalAdminRevenueDec.toFixed(2));
                }
            } catch (commErr) {
                console.error('Commission calculation warning:', commErr.message);
            }
        }

        // Update fields
        if (crop !== undefined) order.crop = crop;
        if (acres !== undefined) order.acres = acres;
        if (chemicals !== undefined) order.chemicals = chemicals;
        if (seeds !== undefined) order.seeds = seeds;
        if (pivotBio !== undefined) order.pivotBio = pivotBio;

        // Handle both totalPrice and totalCost (schema uses totalCost)
        const newTotal = totalCost !== undefined ? totalCost : totalPrice;
        if (newTotal !== undefined) {
            order.totalCost = newTotal;
            order.costPerAcre = order.acres > 0 ? Math.round((newTotal / order.acres) * 100) / 100 : 0;
        }
        if (status !== undefined) order.status = status;

        order.updatedAt = new Date();
        order.lastEditedBy = req.user._id;

        await order.save();
        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single order by ID (admin only)
app.get('/api/admin/orders/:orderId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let query = { _id: req.params.orderId };

        // If not superadmin, can only view their own customers' orders
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const order = await findOrderInEitherCollection(query);

        if (!order) {
            return res.status(404).json({ error: 'Order not found or access denied' });
        }

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all orders (admin only)
app.get('/api/admin/orders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let query = {};

        // If not superadmin, only show orders for their customers
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const { orders } = await findOrdersInBothCollections(query);
        res.json(orders);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update order status (admin only)
app.put('/api/admin/orders/:orderId/status', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status } = req.body;
        let query = { _id: req.params.orderId };

        // If not superadmin, can only update their own customers' orders
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        // Get order first to check status and handle inventory
        const order = await Order.findOne(query);
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        const oldStatus = order.status;

        // Release inventory if order is being cancelled or archived
        if ((status === 'cancelled' || status === 'archived') &&
            oldStatus !== 'cancelled' && oldStatus !== 'archived') {
            try {
                for (const chem of order.chemicals || []) {
                    if (chem.chemicalId && (chem.packagesNeeded || chem.qty) > 0) {
                        // Release from whichever location the order was reserved
                        // against — fall back to main if the order pre-dates the
                        // location-stamping work.
                        await releaseInventory({
                            chemicalId: chem.chemicalId,
                            quantity: chem.packagesNeeded || chem.qty,
                            location: chem.location || 'main',
                            orderId: order._id,
                            orderNumber: `ORD-${order._id.toString().slice(-8).toUpperCase()}`,
                            userId: req.user._id,
                            notes: `Order ${status}: inventory released`
                        });
                    }
                }
            } catch (invError) {
                console.error('Inventory release warning:', invError.message);
            }
        }

        // Update the order
        order.status = status;
        order.updatedAt = new Date();
        await order.save();

        // Auto-create ledger entry when regular order is delivered
        if (status === 'delivered' && order.representativeId) {
            const existingEntry = await LedgerEntry.findOne({
                referenceType: 'Order',
                referenceId: order._id,
                category: 'order'
            });

            if (!existingEntry) {
                await createLedgerEntry({
                    representativeId: order.representativeId,
                    description: `Order delivered - ${order.crop} program, ${order.acres} acres`,
                    amount: order.totalCost || 0,
                    type: 'debit',
                    category: 'order',
                    referenceType: 'Order',
                    referenceId: order._id,
                    createdBy: req.user._id,
                    notes: 'Auto-created on delivery'
                });
            }
        }

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Bulk update order statuses (admin only)
app.put('/api/admin/orders/bulk-status', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { orderIds, status } = req.body;

        if (!orderIds || !Array.isArray(orderIds) || orderIds.length === 0) {
            return res.status(400).json({ error: 'No orders selected' });
        }

        if (!status) {
            return res.status(400).json({ error: 'Status is required' });
        }

        const results = { success: [], failed: [] };

        for (const orderId of orderIds) {
            try {
                let query = { _id: orderId };

                // If not superadmin, can only update their own customers' orders
                if (isDistributor(req.user)) {
                    query.representativeId = req.user._id;
                }

                const order = await Order.findOne(query);
                if (!order) {
                    results.failed.push({ orderId, error: 'Order not found' });
                    continue;
                }

                const oldStatus = order.status;

                // Release inventory if order is being cancelled or archived
                if ((status === 'cancelled' || status === 'archived') &&
                    oldStatus !== 'cancelled' && oldStatus !== 'archived') {
                    try {
                        for (const chem of order.chemicals || []) {
                            if (chem.chemicalId && (chem.packagesNeeded || chem.qty) > 0) {
                                await releaseInventory({
                                    chemicalId: chem.chemicalId,
                                    quantity: chem.packagesNeeded || chem.qty,
                                    location: chem.location || 'main',
                                    orderId: order._id,
                                    orderNumber: `ORD-${order._id.toString().slice(-8).toUpperCase()}`,
                                    userId: req.user._id,
                                    notes: `Bulk ${status}: inventory released`
                                });
                            }
                        }
                    } catch (invError) {
                        console.error('Inventory release warning:', invError.message);
                    }
                }

                // Update the order
                order.status = status;
                order.updatedAt = new Date();
                await order.save();

                // Auto-create ledger entry when regular order is delivered
                if (status === 'delivered' && order.representativeId) {
                    const existingEntry = await LedgerEntry.findOne({
                        referenceType: 'Order',
                        referenceId: order._id,
                        category: 'order'
                    });

                    if (!existingEntry) {
                        await createLedgerEntry({
                            representativeId: order.representativeId,
                            description: `Order delivered - ${order.crop} program, ${order.acres} acres`,
                            amount: order.totalCost || 0,
                            type: 'debit',
                            category: 'order',
                            referenceType: 'Order',
                            referenceId: order._id,
                            createdBy: req.user._id,
                            notes: 'Bulk update - auto-created on delivery'
                        });
                    }
                }

                results.success.push(orderId);
            } catch (err) {
                results.failed.push({ orderId, error: err.message });
            }
        }

        res.json({
            message: `Updated ${results.success.length} orders`,
            success: results.success,
            failed: results.failed
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Archive order (admin only) - soft delete for order issues
app.put('/api/admin/orders/:orderId/archive', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let query = { _id: req.params.orderId };

        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const order = await Order.findOne(query);
        if (!order) {
            return res.status(404).json({ error: 'Order not found or access denied' });
        }

        // Release inventory if not already cancelled/archived
        if (order.status !== 'cancelled' && order.status !== 'archived') {
            try {
                for (const chem of order.chemicals || []) {
                    if (chem.chemicalId && (chem.packagesNeeded || chem.qty) > 0) {
                        await releaseInventory({
                            chemicalId: chem.chemicalId,
                            quantity: chem.packagesNeeded || chem.qty,
                            location: chem.location || 'main',
                            orderId: order._id,
                            orderNumber: `ORD-${order._id.toString().slice(-8).toUpperCase()}`,
                            userId: req.user._id,
                            notes: 'Order archived: inventory released'
                        });
                    }
                }
            } catch (invError) {
                console.error('Inventory release warning:', invError.message);
            }
        }

        order.status = 'archived';
        order.updatedAt = new Date();
        order.lastEditedBy = req.user._id;
        await order.save();

        res.json({ message: 'Order archived successfully', order });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete order permanently (admin only) - only for superadmin or owner
app.delete('/api/admin/orders/:orderId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let query = { _id: req.params.orderId };

        // Distributors can only delete their own orders
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const order = await Order.findOne(query);
        if (!order) {
            return res.status(404).json({ error: 'Order not found or access denied' });
        }

        // Only allow deletion if order is in draft, archived, or cancelled state
        if (!['draft', 'archived', 'cancelled'].includes(order.status)) {
            return res.status(400).json({ error: 'Can only delete orders that are draft, archived, or cancelled. Please archive the order first.' });
        }

        await Order.deleteOne({ _id: req.params.orderId });

        res.json({ message: 'Order deleted successfully' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Send payment request email to customer for an existing order
app.post('/api/admin/orders/:orderId/send-payment-request', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Try both Order and ChemicalOrder
        let order = await Order.findById(req.params.orderId).populate('userId');
        let isChemOrder = false;
        if (!order) {
            order = await ChemicalOrder.findById(req.params.orderId).populate('userId');
            isChemOrder = true;
        }
        if (!order) return res.status(404).json({ error: 'Order not found' });

        const customer = order.userId;
        if (!customer?.email) return res.status(400).json({ error: 'Customer has no email address' });

        const transporter = createEmailTransporter();
        if (!transporter) return res.status(500).json({ error: 'Email not configured' });

        const total = order.totalCost || order.total || 0;
        const items = (order.chemicals || order.items || []).map(c =>
            `<li>${c.name || c.productName} - ${c.qty || c.quantity || 0} ${c.unit || 'units'} - $${((c.totalPrice || c.total || 0)).toFixed(2)}</li>`
        ).join('');

        const frontendUrl = process.env.FRONTEND_URL || 'https://acreprofit.com';

        await transporter.sendMail({
            from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
            to: customer.email,
            subject: `Payment Request - $${total.toLocaleString(undefined, {minimumFractionDigits: 2})} - Acre Profit`,
            html: `
                <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
                    <div style="background: #2d5a27; color: white; padding: 20px; text-align: center;">
                        <h1 style="margin: 0;">Acre Profit</h1>
                    </div>
                    <div style="padding: 20px; background: #f9f9f9;">
                        <h2>Payment Request</h2>
                        <p>Hi ${customer.name},</p>
                        <p>Your order is ready. Please review and submit payment at your convenience.</p>
                        <div style="background: white; padding: 15px; border-radius: 5px; margin: 15px 0;">
                            <h3 style="margin-top: 0;">Order Summary</h3>
                            ${items ? `<ul>${items}</ul>` : ''}
                            <p style="font-size: 1.2rem; font-weight: 700; color: #2d5a27;">Total: $${total.toLocaleString(undefined, {minimumFractionDigits: 2})}</p>
                        </div>
                        <div style="background: #d1fae5; padding: 15px; border-radius: 5px; margin: 15px 0; border-left: 4px solid #10b981;">
                            <h4 style="margin-top: 0; color: #065f46;">Payment Options</h4>
                            <p style="color: #065f46;"><strong>Option 1 - ACH Bank Transfer (Preferred)</strong><br>Pay securely online. Fast processing, low fees.</p>
                            <a href="${frontendUrl}/my-orders.html" style="background: #10b981; color: white; padding: 10px 20px; text-decoration: none; border-radius: 5px; display: inline-block; font-weight: 600;">Pay Now - ACH Bank Transfer</a>
                            <p style="margin-top: 12px; color: #065f46;"><strong>Option 2 - Check</strong><br>Make check payable to: <strong>Acre Profit LLC</strong><br>Mail to: 34549 Highway 59, Haxtun, CO 80731<br>Include your name and order number on the memo line.</p>
                        </div>
                        <p>Questions? Reply to this email or contact your representative.</p>
                    </div>
                </div>
            `
        });

        res.json({ message: `Payment request sent to ${customer.email}` });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get order stats (admin only)
// Cash position: customer payments received minus checks written to distributors
app.get('/api/admin/stats/sales-total', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const paidStatuses = ['paid', 'confirmed', 'ready', 'delivered', 'completed', 'payment_secured'];

        const chemOrderSales = await ChemicalOrder.aggregate([
            { $match: { $or: [
                { paymentStatus: 'paid' },
                { status: { $in: paidStatuses } }
            ]}},
            { $group: { _id: null, total: { $sum: '$total' } } }
        ]);

        const orderSales = await Order.aggregate([
            { $match: { status: { $in: paidStatuses } } },
            { $group: { _id: null, total: { $sum: '$totalCost' } } }
        ]);

        // Checks written to distributors (category = payment, debit type = money out of AP)
        const checksWritten = await LedgerEntry.aggregate([
            { $match: { category: 'payment', type: 'debit' } },
            { $group: { _id: null, total: { $sum: '$amount' } } }
        ]);

        // Commissions earned by distributors (marginDollars × qty on paid orders)
        const commissionsByRep = await Order.aggregate([
            { $match: { status: { $in: paidStatuses }, repCommission: { $gt: 0 } } },
            { $group: { _id: '$representativeId', total: { $sum: '$repCommission' } } }
        ]);

        // Admin margin accumulated (adminMarginDollars × qty on paid orders)
        const adminRevenue = await Order.aggregate([
            { $match: { status: { $in: paidStatuses }, adminRevenue: { $gt: 0 } } },
            { $group: { _id: null, total: { $sum: '$adminRevenue' } } }
        ]);

        // Commissions paid out (category = commission, debit type)
        const commissionsPaid = await LedgerEntry.aggregate([
            { $match: { category: 'commission', type: 'debit' } },
            { $group: { _id: '$representativeId', total: { $sum: '$amount' } } }
        ]);
        const commissionsPaidMap = {};
        commissionsPaid.forEach(c => { if (c._id) commissionsPaidMap[c._id.toString()] = c.total; });

        // Admin margin withdrawn (category = admin_withdrawal or similar)
        const adminWithdrawn = await LedgerEntry.aggregate([
            { $match: { category: 'admin_withdrawal', type: 'debit' } },
            { $group: { _id: null, total: { $sum: '$amount' } } }
        ]);

        // Build commission owed per rep
        const repIds = commissionsByRep.map(c => c._id).filter(Boolean);
        const reps = await User.find({ _id: { $in: repIds } }).select('name email');
        const repMap = {};
        reps.forEach(r => { repMap[r._id.toString()] = r.name; });

        const commissionsOwed = commissionsByRep.map(c => {
            const earned = c.total || 0;
            const paid = commissionsPaidMap[c._id?.toString()] || 0;
            return {
                repId: c._id,
                repName: repMap[c._id?.toString()] || 'Unknown',
                earned,
                paid,
                owed: earned - paid
            };
        }).filter(c => c.owed > 0);

        const totalCommissionsOwed = Number(
            commissionsOwed.reduce((sum, c) => sum.plus(new Decimal(c.owed || 0)), new Decimal(0)).toFixed(2)
        );
        const adminMarginEarned = adminRevenue[0]?.total || 0;
        const adminMarginWithdrawn = adminWithdrawn[0]?.total || 0;
        const adminMarginBanked = Number(
            new Decimal(adminMarginEarned).minus(adminMarginWithdrawn).toFixed(2)
        );

        // Cash deposits / capital contributions (category = cash_deposit, credit = money into bank)
        const cashDeposits = await LedgerEntry.aggregate([
            { $match: { category: 'cash_deposit', type: 'credit' } },
            { $group: { _id: null, total: { $sum: '$amount' } } }
        ]);

        const customerPaymentsIn = Number(
            new Decimal(chemOrderSales[0]?.total || 0).plus(orderSales[0]?.total || 0).toFixed(2)
        );
        const paidOutToDistributors = checksWritten[0]?.total || 0;
        const capitalIn = cashDeposits[0]?.total || 0;
        // C3a: cashInBank is a 5-operand chain. Decompose into named intermediates
        // for readability instead of a single long Decimal expression.
        const commissionsPaidTotal = commissionsPaid.reduce(
            (sum, c) => sum.plus(new Decimal(c.total || 0)),
            new Decimal(0)
        );
        const cashInBank = Number(
            new Decimal(capitalIn)
                .plus(customerPaymentsIn)
                .minus(paidOutToDistributors)
                .minus(commissionsPaidTotal)
                .minus(adminMarginWithdrawn)
                .toFixed(2)
        );

        res.json({
            totalSales: customerPaymentsIn,
            cashInBank,
            paidOutToDistributors,
            customerPaymentsIn,
            commissionsOwed,
            totalCommissionsOwed,
            adminMarginEarned,
            adminMarginWithdrawn,
            adminMarginBanked
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Audit log (superadmin only - shows sensitive actions)
app.get('/api/admin/audit-log', authMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Superadmin only' });
        }
        const { action, targetUser, entityType, limit = 200 } = req.query;
        const query = {};
        if (action) query.action = action;
        if (targetUser) query.targetUser = targetUser;
        if (entityType) query.entityType = entityType;

        const entries = await AuditLog.find(query)
            .populate('performedBy', 'name email role')
            .populate('targetUser', 'name email')
            .sort({ createdAt: -1 })
            .limit(parseInt(limit));
        res.json(entries);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.get('/api/admin/stats', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let query = {};
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const totalOrders = await Order.countDocuments(query);
        const submittedOrders = await Order.countDocuments({ ...query, status: 'submitted' });
        const totalAcres = await Order.aggregate([
            { $match: query },
            { $group: { _id: null, total: { $sum: '$acres' } } }
        ]);

        let customerQuery = { role: 'customer' };
        if (isDistributor(req.user)) {
            customerQuery.representative = req.user._id;
        }
        const totalCustomers = await User.countDocuments(customerQuery);

        res.json({
            totalOrders,
            submittedOrders,
            totalAcres: totalAcres[0]?.total || 0,
            totalCustomers
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Accounts Receivable: outstanding balance = sum(total - amountPaid) across
// invoices that are billed (NOT draft) and still collectible (NOT voided/
// cancelled). Drafts and voided/cancelled are excluded. Aged by days past
// dueDate and grouped by customer and by distributor. Distributors see only
// their own book (representativeId scope). Does not change the existing
// order-based "revenue" number - this is a separate invoice-based metric.
app.get('/api/admin/accounts-receivable', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const EXCLUDED = ['draft', 'voided', 'cancelled'];
        const match = { status: { $nin: EXCLUDED } };
        if (isDistributor(req.user)) {
            match.representativeId = req.user._id;
        }

        const invoices = await Invoice.find(match)
            .select('invoiceNumber customerName customerId representativeId total amountPaid status paymentStatus dueDate invoiceDate')
            .populate('customerId', 'name')
            .populate('representativeId', 'name')
            .lean();

        const now = Date.now();
        const DAY = 24 * 60 * 60 * 1000;
        const round2 = (n) => Number(new Decimal(n || 0).toFixed(2));

        let totalOutstanding = new Decimal(0);
        const aging = { current: new Decimal(0), d1_30: new Decimal(0), d31_60: new Decimal(0), d61_90: new Decimal(0), d90_plus: new Decimal(0) };
        const byCustomer = {};
        const byDistributor = {};
        const outstandingInvoices = [];

        for (const inv of invoices) {
            const owed = new Decimal(inv.total || 0).minus(inv.amountPaid || 0);
            if (owed.lte(0)) continue; // fully paid or credited - nothing receivable

            totalOutstanding = totalOutstanding.plus(owed);

            // Aging by whole days past dueDate (no dueDate -> treated as current).
            const due = inv.dueDate ? new Date(inv.dueDate).getTime() : null;
            const daysPastDue = due ? Math.floor((now - due) / DAY) : 0;
            let bucket;
            if (daysPastDue <= 0) bucket = 'current';
            else if (daysPastDue <= 30) bucket = 'd1_30';
            else if (daysPastDue <= 60) bucket = 'd31_60';
            else if (daysPastDue <= 90) bucket = 'd61_90';
            else bucket = 'd90_plus';
            aging[bucket] = aging[bucket].plus(owed);

            const custName = inv.customerName || inv.customerId?.name || 'Unknown';
            const custKey = (inv.customerId?._id || inv.customerId || custName).toString();
            if (!byCustomer[custKey]) byCustomer[custKey] = { customerId: custKey, name: custName, outstanding: new Decimal(0), invoiceCount: 0 };
            byCustomer[custKey].outstanding = byCustomer[custKey].outstanding.plus(owed);
            byCustomer[custKey].invoiceCount++;

            const repName = inv.representativeId?.name || 'Unassigned';
            const repKey = (inv.representativeId?._id || inv.representativeId || 'unassigned').toString();
            if (!byDistributor[repKey]) byDistributor[repKey] = { distributorId: repKey, name: repName, outstanding: new Decimal(0), invoiceCount: 0 };
            byDistributor[repKey].outstanding = byDistributor[repKey].outstanding.plus(owed);
            byDistributor[repKey].invoiceCount++;

            outstandingInvoices.push({
                invoiceId: inv._id,
                invoiceNumber: inv.invoiceNumber,
                customerName: custName,
                distributorName: repName,
                total: round2(inv.total),
                amountPaid: round2(inv.amountPaid),
                amountOwed: round2(owed),
                status: inv.status,
                paymentStatus: inv.paymentStatus,
                dueDate: inv.dueDate,
                daysPastDue: Math.max(0, daysPastDue),
                bucket
            });
        }

        res.json({
            totalOutstanding: round2(totalOutstanding),
            invoiceCount: outstandingInvoices.length,
            aging: {
                current: round2(aging.current),
                d1_30: round2(aging.d1_30),
                d31_60: round2(aging.d31_60),
                d61_90: round2(aging.d61_90),
                d90_plus: round2(aging.d90_plus)
            },
            byCustomer: Object.values(byCustomer)
                .map((c) => ({ ...c, outstanding: round2(c.outstanding) }))
                .sort((a, b) => b.outstanding - a.outstanding),
            byDistributor: Object.values(byDistributor)
                .map((d) => ({ ...d, outstanding: round2(d.outstanding) }))
                .sort((a, b) => b.outstanding - a.outstanding),
            invoices: outstandingInvoices.sort((a, b) => b.daysPastDue - a.daysPastDue || b.amountOwed - a.amountOwed)
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- REP APPLICATION ROUTES ----

// Submit rep application (public). Must stay unauthenticated so prospects
// can apply, but we lock down mass-assignment and rate-limit the endpoint —
// the previous `new RepApplication(req.body)` would persist any field the
// caller posted (status: 'approved', adminNotes, approvedBy, etc.).
const REP_APPLICATION_ALLOWED_FIELDS = [
    'firstName', 'lastName', 'email', 'phone',
    'companyName', 'farmName', 'operation',
    'state', 'city', 'acres', 'crops',
    'yearsExperience', 'currentDistributor',
    'whyApply', 'notes', 'referredBy',
    'website', 'bio'
];
app.post('/api/rep-applications', repApplicationLimiter, async (req, res) => {
    try {
        // Field whitelist — strip anything we didn't explicitly opt-in.
        const clean = {};
        for (const k of REP_APPLICATION_ALLOWED_FIELDS) {
            if (req.body && req.body[k] !== undefined) clean[k] = req.body[k];
        }
        // Minimum required: name + contact.
        if (!clean.firstName || !clean.lastName || !clean.email) {
            return res.status(400).json({ error: 'firstName, lastName, and email are required.' });
        }
        // Simple size caps so a submitter can't stuff a megabyte of text.
        for (const k of Object.keys(clean)) {
            if (typeof clean[k] === 'string' && clean[k].length > 4000) {
                clean[k] = clean[k].slice(0, 4000);
            }
        }
        clean.email = String(clean.email).trim().toLowerCase();
        clean.status = 'pending';   // force — never trust client-supplied status

        const application = new RepApplication(clean);
        await application.save();
        res.status(201).json({ message: 'Application submitted successfully', id: application._id });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all rep applications (superadmin only)
app.get('/api/rep-applications', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const applications = await RepApplication.find().sort({ createdAt: -1 });
        res.json(applications);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update rep application status (superadmin only)
app.put('/api/rep-applications/:id', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const { status } = req.body;
        const application = await RepApplication.findByIdAndUpdate(
            req.params.id,
            { status },
            { new: true }
        );

        if (!application) {
            return res.status(404).json({ error: 'Application not found' });
        }

        // If approved, create distributor user with a RANDOM temp password.
        // Returned ONCE in the response so the superadmin can read it to the
        // new rep (or send it via a secure channel). mustChangePassword=true
        // forces rotation at first login.
        let generatedTempPassword = null;
        if (status === 'approved') {
            const existingUser = await User.findOne({ email: application.email.toLowerCase() });
            if (!existingUser) {
                generatedTempPassword = generateTempPassword();
                await User.create({
                    name: `${application.firstName} ${application.lastName}`,
                    email: application.email,
                    password: generatedTempPassword,
                    phone: application.phone,
                    role: 'distributor',
                    mustChangePassword: true
                });
            }
        }

        const payload = application.toObject();
        if (generatedTempPassword) payload._tempPassword = generatedTempPassword;
        res.json(payload);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- MERCH ORDER ROUTES REMOVED ----
// Printify/merch integration was never completed and has been removed.
// merch.html still exists as a static page but has no backend routes.

// ---- STRIPE PAYMENT ROUTES ----

// Get representative's payment info (for check payments)
app.get('/api/representatives/:repId/payment-info', async (req, res) => {
    try {
        const { repId } = req.params;

        // Map rep IDs to emails
        const repEmails = {
            kyle: 'office@togoag.com',
            ty: 'tymollohan77@gmail.com',
            chad: 'ckbamford@yahoo.com',
            seth: 'seth@acreprofit.com'
        };

        const rep = await User.findOne({ email: repEmails[repId] });
        if (!rep) {
            return res.status(404).json({ error: 'Representative not found' });
        }

        res.json({
            name: rep.name,
            phone: rep.phone,
            checkPayableTo: rep.checkPayableTo || rep.name,
            checkMailingAddress: rep.checkMailingAddress || null,
            stripeEnabled: !!rep.stripeAccountId && rep.stripeAccountStatus === 'active'
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create Stripe Connect onboarding link for representative
app.post('/api/stripe/connect/onboard', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (!stripe) {
            return res.status(400).json({ error: 'Stripe not configured' });
        }

        // Check if rep already has a Stripe account
        if (req.user.stripeAccountId) {
            // Create login link for existing account
            const loginLink = await stripe.accounts.createLoginLink(req.user.stripeAccountId);
            return res.json({ url: loginLink.url });
        }

        // Create new Connect account
        const account = await stripe.accounts.create({
            type: 'express',
            country: 'US',
            email: req.user.email,
            capabilities: {
                card_payments: { requested: true },
                transfers: { requested: true },
                us_bank_account_ach_payments: { requested: true }
            },
            business_type: 'individual',
            business_profile: {
                name: req.user.name,
                product_description: 'Agricultural products and chemicals'
            }
        });

        // Save account ID
        req.user.stripeAccountId = account.id;
        req.user.stripeAccountStatus = 'pending';
        await req.user.save();

        // Create onboarding link
        const accountLink = await stripe.accountLinks.create({
            account: account.id,
            refresh_url: `${process.env.FRONTEND_URL || 'https://acreprofit.com'}/admin.html?stripe=refresh`,
            return_url: `${process.env.FRONTEND_URL || 'https://acreprofit.com'}/admin.html?stripe=success`,
            type: 'account_onboarding'
        });

        res.json({ url: accountLink.url });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Check Stripe Connect account status
app.get('/api/stripe/connect/status', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (!stripe || !req.user.stripeAccountId) {
            return res.json({ connected: false, status: 'not_started' });
        }

        const account = await stripe.accounts.retrieve(req.user.stripeAccountId);

        // Update status in DB
        if (account.charges_enabled && account.payouts_enabled) {
            req.user.stripeAccountStatus = 'active';
        } else {
            req.user.stripeAccountStatus = 'pending';
        }
        await req.user.save();

        res.json({
            connected: true,
            status: req.user.stripeAccountStatus,
            chargesEnabled: account.charges_enabled,
            payoutsEnabled: account.payouts_enabled,
            detailsSubmitted: account.details_submitted
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- CUSTOMER PAYMENT METHOD ROUTES ----

// Update customer's save payment preference
app.put('/api/payments/save-preference', authMiddleware, async (req, res) => {
    try {
        const { savePaymentMethod } = req.body;

        req.user.savePaymentMethod = savePaymentMethod;
        await req.user.save();

        res.json({
            message: 'Preference updated',
            savePaymentMethod: req.user.savePaymentMethod
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get customer's payment methods
app.get('/api/payments/methods', authMiddleware, async (req, res) => {
    try {
        if (!stripe) {
            return res.json({ paymentMethods: [], savePreference: req.user.savePaymentMethod });
        }

        // If no Stripe customer, return empty
        if (!req.user.stripeCustomerId) {
            return res.json({
                paymentMethods: [],
                savePreference: req.user.savePaymentMethod
            });
        }

        // Get saved payment methods
        const paymentMethods = await stripe.paymentMethods.list({
            customer: req.user.stripeCustomerId,
            type: 'us_bank_account'
        });

        res.json({
            paymentMethods: paymentMethods.data.map(pm => ({
                id: pm.id,
                last4: pm.us_bank_account.last4,
                bankName: pm.us_bank_account.bank_name,
                accountType: pm.us_bank_account.account_type
            })),
            savePreference: req.user.savePaymentMethod
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create setup intent for adding payment method
app.post('/api/payments/setup-intent', authMiddleware, async (req, res) => {
    try {
        if (!stripe) {
            return res.status(400).json({ error: 'Stripe not configured' });
        }

        // Create or get Stripe Customer
        let customerId = req.user.stripeCustomerId;

        if (!customerId) {
            const customer = await stripe.customers.create({
                email: req.user.email,
                name: req.user.name,
                metadata: {
                    userId: req.user._id.toString()
                }
            });
            customerId = customer.id;
            req.user.stripeCustomerId = customerId;
            await req.user.save();
        }

        // Create setup intent for bank account
        const setupIntent = await stripe.setupIntents.create({
            customer: customerId,
            payment_method_types: ['us_bank_account'],
            payment_method_options: {
                us_bank_account: {
                    financial_connections: {
                        permissions: ['payment_method', 'balances']
                    }
                }
            }
        });

        res.json({
            clientSecret: setupIntent.client_secret,
            customerId: customerId
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete a saved payment method
app.delete('/api/payments/methods/:paymentMethodId', authMiddleware, async (req, res) => {
    try {
        if (!stripe) {
            return res.status(400).json({ error: 'Stripe not configured' });
        }

        const { paymentMethodId } = req.params;

        // Verify the payment method belongs to this customer
        const paymentMethod = await stripe.paymentMethods.retrieve(paymentMethodId);

        if (paymentMethod.customer !== req.user.stripeCustomerId) {
            return res.status(403).json({ error: 'Not authorized' });
        }

        // Detach the payment method
        await stripe.paymentMethods.detach(paymentMethodId);

        res.json({ message: 'Payment method removed' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete all saved payment methods
app.delete('/api/payments/methods', authMiddleware, async (req, res) => {
    try {
        if (!stripe || !req.user.stripeCustomerId) {
            return res.json({ message: 'No payment methods to remove' });
        }

        // Get all payment methods
        const paymentMethods = await stripe.paymentMethods.list({
            customer: req.user.stripeCustomerId,
            type: 'us_bank_account'
        });

        // Detach all
        for (const pm of paymentMethods.data) {
            await stripe.paymentMethods.detach(pm.id);
        }

        res.json({ message: 'All payment methods removed', count: paymentMethods.data.length });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create payment intent for an order (ACH or Card)
app.post('/api/payments/create-intent', authMiddleware, async (req, res) => {
    try {
        const { orderId, paymentMethod, amount } = req.body;

        if (!stripe) {
            return res.status(400).json({ error: 'Stripe not configured' });
        }

        // Try to find the order in both Order and ChemicalOrder collections
        let order = await Order.findById(orderId).populate('representativeId');
        let isChemicalOrder = false;

        if (!order) {
            order = await ChemicalOrder.findById(orderId).populate('representativeId');
            isChemicalOrder = true;
        }

        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        if (order.userId.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Not authorized' });
        }

        // Get the order amount
        const orderAmount = amount || order.total || order.totalCost || 0;
        if (orderAmount <= 0) {
            return res.status(400).json({ error: 'Invalid order amount' });
        }

        // Get representative for Stripe Connect (optional - if not set, payment goes to platform)
        let rep = order.representativeId;
        let useStripeConnect = rep && rep.stripeAccountId && rep.stripeAccountStatus === 'active';

        // Calculate platform fee (optional - 0% for now, can add later)
        const platformFeePercent = 0;
        // Stripe API expects integer cents — leave as Number arithmetic, do not convert to Decimal.
        const applicationFee = Math.round(orderAmount * 100 * platformFeePercent);

        // Create payment intent params
        const paymentIntentParams = {
            // Stripe API expects integer cents — leave as Number arithmetic, do not convert to Decimal.
            amount: Math.round(orderAmount * 100), // Convert to cents
            currency: 'usd',
            payment_method_types: paymentMethod === 'ach' ? ['us_bank_account'] : ['card'],
            metadata: {
                orderId: order._id.toString(),
                orderType: isChemicalOrder ? 'chemical' : 'regular',
                customerId: req.user._id.toString(),
                customerName: req.user.name
            }
        };

        // If rep has Stripe Connect, use transfer (sends funds to their account)
        if (useStripeConnect) {
            paymentIntentParams.transfer_data = {
                destination: rep.stripeAccountId
            };
            paymentIntentParams.metadata.repName = rep.name;

            if (applicationFee > 0) {
                paymentIntentParams.application_fee_amount = applicationFee;
            }
        }

        // For ACH, add specific options
        if (paymentMethod === 'ach') {
            paymentIntentParams.payment_method_options = {
                us_bank_account: {
                    financial_connections: {
                        permissions: ['payment_method', 'balances']
                    }
                }
            };
        }

        const paymentIntent = await stripe.paymentIntents.create(paymentIntentParams);

        // Update order with payment intent
        order.stripePaymentIntentId = paymentIntent.id;
        order.paymentMethod = paymentMethod === 'ach' ? 'stripe_ach' : 'stripe_card';
        order.paymentStatus = 'processing';
        await order.save();

        res.json({
            clientSecret: paymentIntent.client_secret,
            paymentIntentId: paymentIntent.id
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Mark order as paid by check
app.post('/api/payments/check-received', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { orderId, checkNumber } = req.body;

        // Try ChemicalOrder first (active system), then fall back to Order
        let order = await ChemicalOrder.findById(orderId);
        if (!order) {
            order = await Order.findById(orderId);
        }
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        // Verify the rep owns this order (unless superadmin)
        if (req.user.role !== 'superadmin' &&
            order.representativeId && order.representativeId.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Not authorized' });
        }

        order.paymentMethod = 'check';
        order.paymentStatus = 'paid';
        if (order.checkNumber !== undefined) order.checkNumber = checkNumber;
        if (order.checkReceivedDate !== undefined) order.checkReceivedDate = new Date();
        order.paidAt = new Date();
        order.status = 'confirmed';
        order.updatedAt = new Date();
        await order.save();

        // Auto-generate invoice now that payment has cleared (idempotent)
        await autoGenerateInvoiceForPaidOrder(order);
        await promoteRupRecordsToCompleted(order);

        res.json({ message: 'Payment recorded', order });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// SendGrid event webhook for email delivery status (delivered/bounce/
// spamreport/dropped). Raw body is captured by the app.use at the top of
// the file (before express.json) so req.body is a Buffer here.
//
// SendGrid signs requests with ECDSA on the P-256 curve, SHA-256 digest,
// DER-encoded signature:
//   - Header "X-Twilio-Email-Event-Webhook-Signature" is base64(DER-encoded
//     ECDSA signature).
//   - Header "X-Twilio-Email-Event-Webhook-Timestamp" is a unix-seconds
//     string.
//   - Signed payload is `${timestamp}${rawBody}` (bytes concatenated).
//   - Public key comes from the SendGrid Mail Settings > Signed Event
//     Webhook page in PEM form (`-----BEGIN PUBLIC KEY-----...`).
//
// Events arrive as a JSON array: [{event, email, sg_message_id, timestamp, ...}].
// sg_message_id has the shape `<shortId>.<random>.<timestamp>`; the short id
// is what we stored as EmailLog.providerId from the x-message-id response
// header at send time, so we prefix-match to correlate.
app.post('/api/webhooks/sendgrid', async (req, res) => {
    const pubKeyEnv = process.env.SENDGRID_WEBHOOK_PUBLIC_KEY;
    if (!pubKeyEnv) {
        console.error('[SendGrid webhook] SENDGRID_WEBHOOK_PUBLIC_KEY not set - rejecting');
        return res.status(500).json({ error: 'Webhook public key not configured' });
    }

    const sigB64 = req.headers['x-twilio-email-event-webhook-signature'];
    const timestamp = req.headers['x-twilio-email-event-webhook-timestamp'];
    if (!sigB64 || !timestamp) {
        return res.status(401).json({ error: 'Missing SendGrid signature headers' });
    }

    // Reject timestamps skewed more than 10 minutes (replay defense).
    const now = Math.floor(Date.now() / 1000);
    const ts = parseInt(timestamp, 10);
    if (!ts || Math.abs(now - ts) > 600) {
        return res.status(401).json({ error: 'Timestamp outside tolerance window' });
    }

    const rawBody = Buffer.isBuffer(req.body) ? req.body : Buffer.from('');
    if (rawBody.length === 0) {
        return res.status(400).json({ error: 'Empty or non-raw body' });
    }

    // SendGrid may store the public key with literal \n instead of newlines
    // when set via some env-var UIs - normalize both forms.
    const pubKeyPem = pubKeyEnv.includes('\n') ? pubKeyEnv : pubKeyEnv.replace(/\\n/g, '\n');

    let valid = false;
    try {
        const pubKey = crypto.createPublicKey({ key: pubKeyPem, format: 'pem' });
        const signedPayload = Buffer.concat([Buffer.from(String(timestamp), 'utf8'), rawBody]);
        const sigBytes = Buffer.from(sigB64, 'base64');
        valid = crypto.verify('sha256', signedPayload, { key: pubKey, dsaEncoding: 'der' }, sigBytes);
    } catch (e) {
        console.error('[SendGrid webhook] Signature verification threw:', e.message);
        return res.status(500).json({ error: 'Signature verification error' });
    }
    if (!valid) {
        return res.status(401).json({ error: 'Invalid signature' });
    }

    let events;
    try {
        events = JSON.parse(rawBody.toString('utf8'));
    } catch (e) {
        return res.status(400).json({ error: 'Invalid JSON' });
    }
    if (!Array.isArray(events)) events = [events];

    // Event types we care about. SendGrid sends many (processed, open, click,
    // unsubscribe, deferred, etc.) - we only update EmailLog for status
    // transitions that matter for invoice delivery tracking.
    const statusMap = {
        'delivered': 'delivered',
        'bounce': 'bounced',
        'blocked': 'bounced',
        'dropped': 'failed',
        'spamreport': 'complained'
    };

    for (const ev of events) {
        const sgMessageId = String(ev?.sg_message_id || '');
        const shortId = sgMessageId.split('.')[0];
        if (!shortId) continue;

        // Open tracking. Soft engagement signal (Apple Mail Privacy Protection
        // pre-fetches pixels, so opens can be false positives). Advance EmailLog
        // to 'opened' only from sent/delivered so we never overwrite a terminal
        // bounced/complained, and stamp the correlated invoice's first open.
        if (ev?.event === 'open') {
            try {
                await EmailLog.findOneAndUpdate(
                    { providerId: shortId, status: { $in: ['sent', 'delivered'] } },
                    { status: 'opened', updatedAt: new Date() }
                );
                await Invoice.updateOne(
                    { emailMessageId: shortId, emailOpenedAt: null },
                    { $set: { emailOpenedAt: new Date() } }
                );
            } catch (e) {
                console.error('[SendGrid webhook] open tracking failed:', e.message);
            }
            continue;
        }

        const newStatus = statusMap[ev?.event];
        if (!newStatus) continue;
        try {
            await EmailLog.findOneAndUpdate(
                { providerId: shortId },
                { status: newStatus, updatedAt: new Date() }
            );
        } catch (e) {
            console.error('[SendGrid webhook] EmailLog update failed:', e.message);
        }
        if (newStatus === 'bounced' || newStatus === 'complained' || newStatus === 'failed') {
            const reason = ev.reason || ev.response || '';
            console.warn(`[SendGrid webhook] ${newStatus.toUpperCase()}: to=${ev.email} id=${shortId} reason=${reason}`);
        }
    }

    res.json({ ok: true, processed: events.length });
});

// Webhook event idempotency. Stripe may retry a webhook if our handler
// times out or returns non-2xx, which previously could double-flip an order
// to paid / double-auto-generate an invoice / double-send a receipt email.
// One row per Stripe event.id, TTL-cleaned after 30 days. Unique index gives
// us safe concurrent de-dupe even under parallel retry bursts.
const webhookEventSchema = new mongoose.Schema({
    provider: { type: String, required: true },
    eventId: { type: String, required: true },
    eventType: String,
    status: { type: String, enum: ['received', 'processed', 'failed'], default: 'received' },
    receivedAt: { type: Date, default: Date.now },
    processedAt: Date
});
webhookEventSchema.index({ provider: 1, eventId: 1 }, { unique: true });
webhookEventSchema.index({ receivedAt: 1 }, { expireAfterSeconds: 30 * 24 * 60 * 60 });
const WebhookEvent = mongoose.model('WebhookEvent', webhookEventSchema);

// ---- ADMIN: recent webhook events panel ----
// Read-only diagnostic feed over the WebhookEvent collection. Partner-tier
// gated — this is used both for debugging real payment issues and for anti-
// fraud ("did Stripe actually call me for this?" questions like the Robert
// Kuntz incident on 2026-10-30). TTL on WebhookEvent is 30 days so this
// window is always what you'll see.
app.get('/api/admin/webhooks/recent', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        const { provider, status, since, limit } = req.query;
        const cap = Math.min(parseInt(limit, 10) || 50, 500);

        const query = {};
        if (provider) query.provider = provider;
        if (status) query.status = status;
        if (since) {
            const sinceDate = new Date(since);
            if (!isNaN(sinceDate.getTime())) query.receivedAt = { $gte: sinceDate };
        }

        const events = await WebhookEvent.find(query)
            .sort({ receivedAt: -1 })
            .limit(cap)
            .lean();

        // Summary counts over the same query window (status breakdown).
        const summary = await WebhookEvent.aggregate([
            { $match: query },
            { $group: { _id: { provider: '$provider', status: '$status' }, count: { $sum: 1 } } }
        ]);

        res.json({
            count: events.length,
            cap,
            events: events.map(e => ({
                _id: e._id,
                provider: e.provider,
                eventId: e.eventId,
                eventType: e.eventType,
                status: e.status,
                receivedAt: e.receivedAt,
                processedAt: e.processedAt
            })),
            summary
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// Claim an event for processing. Returns true if we should process, false if
// the event has already been seen (handled or in-flight on another worker).
// Race-safe via the unique (provider, eventId) index.
async function claimWebhookEvent(provider, event) {
    try {
        await WebhookEvent.create({
            provider,
            eventId: event.id,
            eventType: event.type
        });
        return true;
    } catch (err) {
        if (err.code === 11000) {
            console.log(`[${provider} webhook] duplicate event ${event.id} (${event.type}) - skipping`);
            return false;
        }
        throw err;
    }
}

async function markWebhookProcessed(provider, eventId) {
    await WebhookEvent.updateOne(
        { provider, eventId },
        { $set: { status: 'processed', processedAt: new Date() } }
    );
}

async function markWebhookFailed(provider, eventId) {
    await WebhookEvent.updateOne(
        { provider, eventId },
        { $set: { status: 'failed' } }
    );
}

// Stripe webhook for payment confirmations. Raw-body parser is mounted
// path-scoped at the top of the file (alongside SendGrid) so req.body is a
// Buffer for signature verification.
app.post('/api/webhooks/stripe', async (req, res) => {
    const sig = req.headers['stripe-signature'];
    const webhookSecret = process.env.STRIPE_WEBHOOK_SECRET;

    let event;
    try {
        event = stripe.webhooks.constructEvent(req.body, sig, webhookSecret);
    } catch (err) {
        console.error('[stripe webhook] signature verification failed:', err.message);
        return res.status(400).send(`Webhook Error: ${err.message}`);
    }

    // Idempotency claim. If another delivery already processed this event.id,
    // ack 200 immediately so Stripe stops retrying.
    const claimed = await claimWebhookEvent('stripe', event);
    if (!claimed) {
        return res.json({ received: true, duplicate: true });
    }

    try {
        await dispatchStripeEvent(event);
        await markWebhookProcessed('stripe', event.id);
        res.json({ received: true });
    } catch (err) {
        await markWebhookFailed('stripe', event.id);
        console.error(`[stripe webhook] handler failed for ${event.type} (${event.id}):`, err);
        // Return 500 so Stripe retries. Next delivery will re-claim (the row
        // flipped to 'failed' does not block re-entry because we upsert on
        // claim via the unique index, but status !== 'processed' means we
        // treat it as fresh. Simplest: delete the failed claim so retry
        // succeeds.
        await WebhookEvent.deleteOne({ provider: 'stripe', eventId: event.id, status: 'failed' });
        res.status(500).json({ received: false });
    }
});

// Shared order lookup for webhook handlers. Legacy Order and ChemicalOrder
// both live in this monolith; metadata.orderType disambiguates when present.
async function findOrderForWebhook(orderId, orderType) {
    if (!orderId) return null;
    if (orderType === 'chemical') {
        return await ChemicalOrder.findById(orderId);
    }
    let order = await Order.findById(orderId);
    if (!order) {
        order = await ChemicalOrder.findById(orderId);
    }
    return order;
}

async function dispatchStripeEvent(event) {
    switch (event.type) {
        case 'payment_intent.processing':
            return await handlePaymentIntentProcessing(event);
        case 'payment_intent.succeeded':
            return await handlePaymentIntentSucceeded(event);
        case 'payment_intent.payment_failed':
            return await handlePaymentIntentFailed(event);
        case 'charge.succeeded':
            return await handleChargeSucceeded(event);
        case 'checkout.session.completed':
            return await handleCheckoutSessionCompleted(event);
        case 'charge.refunded':
            return await handleChargeRefunded(event);
        case 'charge.refund.updated':
            return await handleChargeRefundUpdated(event);
        default:
            console.log(`[stripe webhook] unhandled event type ${event.type} (${event.id})`);
    }
}

async function handlePaymentIntentProcessing(event) {
    const paymentIntent = event.data.object;
    const orderId = paymentIntent.metadata.orderId;
    const orderType = paymentIntent.metadata.orderType;
    if (!orderId) return;
    const order = await findOrderForWebhook(orderId, orderType);
    if (!order) return;
    order.paymentStatus = 'processing';
    order.paymentMethod = paymentIntent.payment_method_types?.includes('us_bank_account') ? 'stripe_ach' : order.paymentMethod;
    order.updatedAt = new Date();
    await order.save();
    console.log(`ACH payment processing for order ${orderId}`);
}

async function handlePaymentIntentSucceeded(event) {
    const paymentIntent = event.data.object;
    const orderId = paymentIntent.metadata.orderId;
    const orderType = paymentIntent.metadata.orderType;
    const isACH = paymentIntent.payment_method_types?.includes('us_bank_account');
    if (!orderId) return;

    const order = await findOrderForWebhook(orderId, orderType);
    if (!order) return;

    order.paymentStatus = 'paid';
    order.paidAt = new Date();
    order.status = 'payment_secured';
    order.paymentMethod = isACH ? 'stripe_ach' : (order.paymentMethod || 'stripe');
    order.updatedAt = new Date();
    await order.save();
    console.log(`Payment ${isACH ? '(ACH) ' : ''}confirmed for order ${orderId} - status set to payment_secured`);

    await autoGenerateInvoiceForPaidOrder(order);
    await promoteRupRecordsToCompleted(order);

    try {
        const customer = await User.findById(order.userId);
        const transporter = createEmailTransporter();
        if (transporter && customer?.email) {
            const amount = (paymentIntent.amount / 100).toFixed(2);
            const invoiceUrl = `${process.env.FRONTEND_URL || 'https://acreprofit.com'}/my-orders.html`;
            await transporter.sendMail({
                from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                to: customer.email,
                subject: `Payment Confirmed - Acre Profit`,
                html: `<div style="font-family: Arial, sans-serif; max-width: 600px;">
                    <h2 style="color: #2d5a27;">Payment Confirmed</h2>
                    <p>Hi ${customer.name || 'Farmer'},</p>
                    <p>Your payment of <strong>$${amount}</strong> has been received via ${isACH ? 'ACH bank transfer' : 'card'}.</p>
                    <p>Your order is now being processed. We'll notify you when your products are ready for pickup.</p>
                    <p style="margin-top:18px;">View your invoice and order details: <a href="${invoiceUrl}" style="color:#2d5a27; font-weight:600;">${invoiceUrl}</a></p>
                    <hr style="border: none; border-top: 1px solid #eee; margin: 20px 0;">
                    <p style="color: #888; font-size: 0.9em;">Thank you for choosing Acre Profit.<br>Questions? Contact your local representative.</p>
                </div>`
            });
            console.log(`Payment confirmation email sent to ${customer.email}`);
        }
    } catch (emailErr) {
        console.error('Failed to send payment confirmation email:', emailErr.message);
    }
}

async function handlePaymentIntentFailed(event) {
    const paymentIntent = event.data.object;
    const orderId = paymentIntent.metadata.orderId;
    const orderType = paymentIntent.metadata.orderType;
    if (!orderId) return;
    const order = await findOrderForWebhook(orderId, orderType);
    if (!order) return;
    order.paymentStatus = 'failed';
    order.status = 'payment_pending';
    order.updatedAt = new Date();
    await order.save();
    console.log(`Payment failed for order ${orderId}`);
}

async function handleChargeSucceeded(event) {
    const charge = event.data.object;
    const orderId = charge.metadata?.orderId;
    const orderType = charge.metadata?.orderType;
    const isACH = charge.payment_method_details?.type === 'us_bank_account';
    if (!orderId || !isACH) return;
    const order = await findOrderForWebhook(orderId, orderType);
    if (!order || order.paymentStatus === 'paid') return;
    order.paymentStatus = 'paid';
    order.paidAt = new Date();
    order.status = 'payment_secured';
    order.paymentMethod = 'stripe_ach';
    order.updatedAt = new Date();
    await order.save();
    console.log(`ACH charge confirmed for order ${orderId}`);
    await autoGenerateInvoiceForPaidOrder(order);
    await promoteRupRecordsToCompleted(order);
}

// Pay Now: customer pays an admin-created Invoice via Stripe Checkout. No
// underlying Order — invoice is the canonical record. metadata.invoiceId is
// what we correlate back to.
async function handleCheckoutSessionCompleted(event) {
    const session = event.data.object;
    const invoiceId = session.metadata?.invoiceId;
    if (!invoiceId) {
        console.log(`[stripe webhook] checkout.session.completed without invoiceId metadata (session ${session.id}) - ignoring`);
        return;
    }

    const invoice = await Invoice.findById(invoiceId);
    if (!invoice) {
        console.warn(`[stripe webhook] invoice ${invoiceId} not found for session ${session.id}`);
        return;
    }

    if (invoice.paymentStatus === 'paid') {
        console.log(`[stripe webhook] invoice ${invoice.invoiceNumber} already paid - skipping`);
        return;
    }

    // Void guard: a voided invoice must never accept payment even if a stale
    // Checkout Session completes (customer had the tab open when admin voided).
    if (invoice.status === 'voided') {
        console.warn(`[stripe webhook] invoice ${invoice.invoiceNumber} is voided - rejecting payment (session ${session.id}, payment_intent ${session.payment_intent || 'n/a'})`);
        return;
    }

    // Detect the actual payment method from the PaymentIntent's latest
    // charge, not from session.payment_method_types (that's the list of
    // ALLOWED methods on the session, not the one the customer used).
    let methodType = null;
    if (session.payment_intent) {
        try {
            const pi = await stripe.paymentIntents.retrieve(session.payment_intent, {
                expand: ['latest_charge.payment_method_details']
            });
            methodType = pi.latest_charge?.payment_method_details?.type || null;
        } catch (piErr) {
            console.error(`[stripe webhook] failed to retrieve PaymentIntent ${session.payment_intent}:`, piErr.message);
        }
    }
    // Fallback to the method the customer picked on the chooser page.
    if (!methodType) {
        methodType = session.metadata?.paymentMethodChoice === 'card' ? 'card' : 'us_bank_account';
    }
    const isACH = methodType === 'us_bank_account';

    const surchargeAmount = Number(session.metadata?.surchargeAmount || 0);
    const now = new Date();

    invoice.paymentStatus = 'paid';
    invoice.status = 'paid';
    invoice.amountPaid = invoice.total;
    invoice.amountDue = 0;
    invoice.surchargeAmount = surchargeAmount;
    invoice.paidAt = now;
    invoice.paymentDate = now;
    invoice.paymentMethod = isACH ? 'stripe_ach' : 'stripe';
    invoice.stripePaymentIntentId = session.payment_intent || invoice.stripePaymentIntentId;
    invoice.updatedAt = now;
    await invoice.save();
    console.log(`Invoice ${invoice.invoiceNumber} marked paid via Stripe (${isACH ? 'ACH' : 'Card'}, session ${session.id}${surchargeAmount > 0 ? `, surcharge $${surchargeAmount.toFixed(2)}` : ''})`);

    // Receipt email to customer.
    try {
        const transporter = createEmailTransporter();
        const customerEmail = invoice.customerEmail;
        if (transporter && customerEmail) {
            const invoiceAmount = Number(invoice.total || 0).toFixed(2);
            const surchargeStr = surchargeAmount.toFixed(2);
            const totalCharged = (Number(invoice.total || 0) + surchargeAmount).toFixed(2);
            const ordersUrl = `${process.env.FRONTEND_URL || 'https://acreprofit.com'}/my-orders.html`;
            const breakdownHtml = surchargeAmount > 0 ? `
                    <table style="margin: 12px 0; border-collapse: collapse;">
                        <tr><td style="padding: 4px 16px 4px 0; color: #444;">Invoice total:</td><td style="padding: 4px 0; text-align: right;">$${invoiceAmount}</td></tr>
                        <tr><td style="padding: 4px 16px 4px 0; color: #444;">Card convenience fee (3.5%):</td><td style="padding: 4px 0; text-align: right;">$${surchargeStr}</td></tr>
                        <tr><td style="padding: 8px 16px 4px 0; color: #2d5a27; font-weight: 600; border-top: 1px solid #e0e0e0;">Total charged:</td><td style="padding: 8px 0 4px 0; text-align: right; font-weight: 600; border-top: 1px solid #e0e0e0;">$${totalCharged}</td></tr>
                    </table>` : `<p>Amount received: <strong>$${invoiceAmount}</strong></p>`;
            await transporter.sendMail({
                from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                to: customerEmail,
                subject: `Payment Received - Invoice ${invoice.invoiceNumber}`,
                html: `<div style="font-family: Arial, sans-serif; max-width: 600px;">
                    <h2 style="color: #2d5a27;">Payment Received</h2>
                    <p>Hi ${invoice.customerName || 'Farmer'},</p>
                    <p>Thank you — we've received your payment for invoice <strong>${invoice.invoiceNumber}</strong> via ${isACH ? 'ACH bank transfer' : 'card'}.</p>
                    ${breakdownHtml}
                    <p style="margin-top: 18px;">Your invoice is now marked <strong>PAID</strong>. Products are being prepared and you'll be notified when they're ready for pickup.</p>
                    <p style="margin-top:18px;">View your invoices anytime: <a href="${ordersUrl}" style="color:#2d5a27; font-weight:600;">${ordersUrl}</a></p>
                    <hr style="border: none; border-top: 1px solid #eee; margin: 20px 0;">
                    <p style="color: #888; font-size: 0.9em;">Thank you for your business.<br>Questions? Contact your local representative or email contact@acreprofit.com.</p>
                </div>`
            });
            console.log(`Receipt email sent to ${customerEmail} for invoice ${invoice.invoiceNumber}`);
        }
    } catch (emailErr) {
        console.error('Failed to send invoice receipt email:', emailErr.message);
    }

    // Admin notification.
    try {
        const transporter = createEmailTransporter();
        if (transporter) {
            const invoiceAmount = Number(invoice.total || 0).toFixed(2);
            const surchargeStr = surchargeAmount.toFixed(2);
            const totalCharged = (Number(invoice.total || 0) + surchargeAmount).toFixed(2);
            const methodLabel = isACH ? 'ACH' : 'Card';
            const amountLine = surchargeAmount > 0
                ? `$${invoiceAmount} invoice + $${surchargeStr} surcharge = $${totalCharged} charged (${methodLabel})`
                : `$${invoiceAmount} (${methodLabel})`;
            await transporter.sendMail({
                from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                to: 'contact@acreprofit.com',
                subject: `[PAID] Invoice ${invoice.invoiceNumber} - $${invoiceAmount} (${methodLabel})`,
                html: `<div style="font-family: Arial, sans-serif; max-width: 600px;">
                    <h2 style="color: #2d5a27;">Invoice paid via Stripe</h2>
                    <p><strong>Invoice:</strong> ${invoice.invoiceNumber}</p>
                    <p><strong>Customer:</strong> ${invoice.customerName || '—'} (${invoice.customerEmail || '—'})</p>
                    <p><strong>Payment:</strong> ${amountLine}</p>
                    <p><strong>Stripe session:</strong> ${session.id}</p>
                    <p><strong>Stripe payment intent:</strong> ${session.payment_intent || '—'}</p>
                </div>`
            });
        }
    } catch (emailErr) {
        console.error('Failed to send admin payment notification:', emailErr.message);
    }
}

// Stripe refund webhook handlers. The refund is created synchronously when
// the admin issues a stripe-mode CreditNote (stripe.refunds.create returns
// the refund ID immediately and we store it on the CreditNote). These
// handlers flip CreditNote status as the refund settles. ACH refunds stay
// in 'refund_pending' for 5-7 business days; card refunds typically
// complete within minutes.
async function applyRefundToCreditNote(refund, fallbackAction) {
    if (!refund || !refund.id) return;
    const creditNote = await CreditNote.findOne({ stripeRefundId: refund.id });
    if (!creditNote) {
        console.log(`[stripe webhook] no CreditNote for refund ${refund.id} - ignoring`);
        return;
    }
    // Idempotency: if we already recorded terminal state, don't re-process.
    if (creditNote.status === 'refund_completed' || creditNote.status === 'refund_failed') {
        return;
    }

    creditNote.stripeRefundStatus = refund.status;

    if (refund.status === 'succeeded') {
        creditNote.status = 'refund_completed';
        creditNote.refundCompletedAt = new Date();
        await creditNote.save();
        await logAudit({
            action: 'credit_note_refund_completed',
            entityType: 'CreditNote',
            entityId: creditNote._id,
            entityRef: creditNote.creditNoteNumber,
            amount: creditNote.amount,
            after: { status: 'refund_completed', stripeRefundStatus: refund.status }
        });
    } else if (refund.status === 'failed' || refund.status === 'canceled') {
        creditNote.status = 'refund_failed';
        creditNote.stripeFailureReason = refund.failure_reason || refund.status;
        await creditNote.save();
        await logAudit({
            action: 'credit_note_refund_failed',
            entityType: 'CreditNote',
            entityId: creditNote._id,
            entityRef: creditNote.creditNoteNumber,
            amount: creditNote.amount,
            reason: refund.failure_reason || refund.status,
            after: { status: 'refund_failed', stripeRefundStatus: refund.status }
        });
        // Refund failed → roll back invoice.creditedAmount so admin can retry
        // with a different refund mode. The CreditNote record is preserved
        // for audit but its amount no longer counts against the invoice.
        try {
            await Invoice.updateOne(
                { _id: creditNote.invoiceId },
                { $inc: { creditedAmount: -creditNote.amount } }
            );
        } catch (rollbackErr) {
            console.error(`[stripe webhook] invoice creditedAmount rollback failed for CN ${creditNote.creditNoteNumber}:`, rollbackErr.message);
        }
    } else {
        // Intermediate state (pending, requires_action) — just persist latest
        // stripeRefundStatus without changing our internal status.
        await creditNote.save();
    }
}

async function handleChargeRefunded(event) {
    const charge = event.data.object;
    // charge.refunds.data is the list of refunds on this charge. The newest
    // one is typically the trigger for this event.
    const refunds = charge.refunds?.data || [];
    if (!refunds.length) {
        console.log(`[stripe webhook] charge.refunded with no refunds on charge ${charge.id} - ignoring`);
        return;
    }
    for (const refund of refunds) {
        await applyRefundToCreditNote(refund, 'charge.refunded');
    }
}

async function handleChargeRefundUpdated(event) {
    // charge.refund.updated fires as ACH refunds transition pending →
    // succeeded/failed. event.data.object is the Refund itself.
    const refund = event.data.object;
    await applyRefundToCreditNote(refund, 'charge.refund.updated');
}

// Update representative's check payment info
app.put('/api/representatives/check-info', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { checkPayableTo, checkMailingAddress } = req.body;

        req.user.checkPayableTo = checkPayableTo;
        req.user.checkMailingAddress = checkMailingAddress;
        await req.user.save();

        res.json({ message: 'Check payment info updated' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- CHEMICAL PRICING ROUTES ----

// Seed initial chemical pricing data
app.post('/api/chemicals/seed', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { secretKey } = req.body;

        // Protection to prevent accidental re-seeding
        if (secretKey !== 'acreprofit2026seed') {
            return res.status(403).json({ error: 'Invalid secret key' });
        }

        const priceVersion = '2026-03-06';

        // Actual CPD Products with real prices (costPrice = CPD price, sellPrice = TBD by admin)
        // sellPrice set to 0 initially - update in Pricing tab
        const cpdProducts = [
            // Dicamba products
            { productName: 'Dicamba 49.8% SL', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 30.25, sellPrice: 0, category: 'herbicide' },
            { productName: 'Dicamba 49.8% SL', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 28.25, sellPrice: 0, category: 'herbicide' },
            { productName: 'Dicamba HD', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 30.57, sellPrice: 0, category: 'herbicide' },

            // LV 6 (2,4-D)
            { productName: 'LV 6', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 29.90, sellPrice: 0, category: 'herbicide' },
            { productName: 'LV 6', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 27.90, sellPrice: 0, category: 'herbicide' },

            // Glyphosate - AgSaver is CPD equiv for RT3/Glystar Supreme
            { productName: 'AgSaver', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 13.32, sellPrice: 0, category: 'herbicide', equivalentProduct: 'RT3, Glystar Supreme', notes: 'Glyphosate' },

            // Glyphosate 5.4 lb - from JABCO/CPD
            { productName: 'Glyphosate 5.4', packSize: 'Tote', unit: 'gal', unitsPerPack: 265, costPrice: 13.25, adminMarginDollars: 0.07, adminPrice: 13.32, marginDollars: 0.77, sellPrice: 14.09, category: 'herbicide', notes: '5.4 lb/gal glyphosate' },

            // XSATE Glyphosate 53.8% - Xingfa USA via Jabco (EPA 89343-5) - $13.25/gal cost, $16/gal retail
            { productName: 'XSATE Glyphosate 53.8%', packSize: '265 gal', unit: 'gal', unitsPerPack: 265, costPrice: 13.25, adminMarginDollars: 1.25, adminPrice: 14.50, marginDollars: 1.50, sellPrice: 16.00, category: 'herbicide', sourceSupplier: 'Jabco', epaRegistrationNumber: '89343-5', signalWord: 'CAUTION', notes: '5.4 lb/gal glyphosate - Xingfa USA', activeIngredients: [{ name: 'XSATE Glyphosate 53.8%', percentage: 53.8, poundsPerGallon: 5.4 }] },
            { productName: 'XSATE Glyphosate 53.8%', packSize: '30 gal', unit: 'gal', unitsPerPack: 30, costPrice: 13.25, adminMarginDollars: 1.25, adminPrice: 14.50, marginDollars: 1.50, sellPrice: 16.00, category: 'herbicide', sourceSupplier: 'Jabco', epaRegistrationNumber: '89343-5', signalWord: 'CAUTION', notes: '5.4 lb/gal glyphosate - Xingfa USA', activeIngredients: [{ name: 'XSATE Glyphosate 53.8%', percentage: 53.8, poundsPerGallon: 5.4 }] },
            { productName: 'XSATE Glyphosate 53.8%', packSize: '2.5 gal', unit: 'gal', unitsPerPack: 2.5, costPrice: 13.25, adminMarginDollars: 1.25, adminPrice: 14.50, marginDollars: 1.50, sellPrice: 16.00, category: 'herbicide', sourceSupplier: 'Jabco', epaRegistrationNumber: '89343-5', signalWord: 'CAUTION', notes: '5.4 lb/gal glyphosate - Xingfa USA', activeIngredients: [{ name: 'XSATE Glyphosate 53.8%', percentage: 53.8, poundsPerGallon: 5.4 }] },

            // Atrazine
            { productName: 'Aatrex', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 13.35, sellPrice: 0, category: 'herbicide' },

            // Agri-Star is CPD equiv for Level Best Pro
            { productName: 'Agri-Star', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 39.25, sellPrice: 0, category: 'herbicide', equivalentProduct: 'Level Best Pro' },
            { productName: 'Agri-Star', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 38.13, sellPrice: 0, category: 'herbicide', equivalentProduct: 'Level Best Pro' },

            // Agri-Star Tapran is CPD equiv for Tapran
            { productName: 'Agri-Star Tapran', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 19.00, sellPrice: 0, category: 'herbicide', equivalentProduct: 'Tapran' },
            { productName: 'Agri-Star Tapran', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 18.00, sellPrice: 0, category: 'herbicide', equivalentProduct: 'Tapran' },

            // Aggrestrol
            { productName: 'Aggrestrol', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 21.00, sellPrice: 0, category: 'herbicide' },
            { productName: 'Aggrestrol', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 20.00, sellPrice: 0, category: 'herbicide' },

            // Sulfentrazone
            { productName: 'Sulfentrazone', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 70.50, sellPrice: 0, category: 'herbicide' },

            // Valor SX
            { productName: 'Valor SX', packSize: '4x5', unit: 'lb', unitsPerPack: 20, costPrice: 14.25, sellPrice: 0, category: 'herbicide' },

            // CPD-only products
            { productName: 'Glufosinate', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 16.00, sellPrice: 0, category: 'herbicide' },
            { productName: 'Paraquat', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 15.25, sellPrice: 0, category: 'herbicide', isRestrictedUse: true, requiredCertifications: ['private_applicator', 'paraquat_training'], notes: 'Restricted Use Pesticide - requires certification + Paraquat training' },
            { productName: 'Mesotrione', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 48.25, sellPrice: 0, category: 'herbicide' },
            { productName: 'Clethodim', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 33.50, sellPrice: 0, category: 'herbicide' },
            { productName: 'Clethodim', packSize: '135', unit: 'gal', unitsPerPack: 135, costPrice: 33.00, sellPrice: 0, category: 'herbicide' },

            // AMS (Ammonium Sulfate)
            { productName: 'AMS', packSize: '24 lb', unit: 'lb', unitsPerPack: 24, costPrice: 1.45, sellPrice: 0, category: 'adjuvant', notes: 'Ammonium Sulfate - water conditioner/adjuvant' },
            { productName: 'AMS x5', packSize: '24', unit: 'lb', unitsPerPack: 120, costPrice: 1.45, sellPrice: 0, category: 'adjuvant', notes: 'Ammonium Sulfate - 5 bag bundle' },

            // Hydrovant
            { productName: 'Hydrovant fA', packSize: '2x2.5', unit: 'gal', unitsPerPack: 5, costPrice: 95.00, sellPrice: 0, category: 'adjuvant', notes: 'Drift reduction/deposition aid adjuvant' },
            { productName: 'Hydrovant fA', packSize: 'Shuttle', unit: 'gal', unitsPerPack: 265, costPrice: 95.00, sellPrice: 0, category: 'adjuvant', notes: 'Drift reduction/deposition aid adjuvant' },

            // Rancor 4F (Metribuzin) - JABCO SO# 2131
            { productName: 'Rancor 4F', packSize: '2x2.5 gal', unit: 'gal', unitsPerPack: 5, costPrice: 45.50, sellPrice: 0, category: 'herbicide', notes: 'Metribuzin 4F herbicide' }
        ];

        const results = { created: [], existing: [] };

        // Insert CPD products
        for (const chem of cpdProducts) {
            const existing = await Chemical.findOne({
                productName: chem.productName,
                sourceSupplier: 'JABCO',
                packSize: chem.packSize
            });

            if (!existing) {
                // Use explicit prices if set, otherwise default to cost (no auto-margin - set on site)
                const cost = chem.costPrice || 0;
                const admin = chem.adminPrice || cost;
                const sell = chem.sellPrice || admin;

                const newChem = await Chemical.create({
                    ...chem,
                    costPrice: cost,
                    adminPrice: admin,
                    sellPrice: sell,
                    margin: sell > 0 ? Math.round(((sell - cost) / sell) * 100) : 0,
                    sourceSupplier: 'JABCO',
                    priceVersion,
                    isActive: true,
                    availableForOrder: true,
                    createdBy: req.user._id
                });
                await ChemicalPriceHistory.create({
                    chemicalId: newChem._id,
                    productName: chem.productName,
                    sourceSupplier: 'JABCO',
                    packSize: chem.packSize,
                    unit: chem.unit,
                    costPrice: chem.costPrice,
                    sellPrice: chem.sellPrice,
                    priceVersion,
                    changedBy: req.user._id
                });
                results.created.push(`${chem.productName} (${chem.packSize})`);
            } else {
                // Update existing product if prices are 0
                if (existing.costPrice === 0 || existing.sellPrice === 0) {
                    const cost = chem.costPrice || existing.costPrice || 0;
                    const admin = chem.adminPrice || cost;
                    const sell = chem.sellPrice || admin;

                    existing.costPrice = cost;
                    existing.adminPrice = admin;
                    existing.sellPrice = sell;
                    existing.margin = sell > 0 ? Math.round(((sell - cost) / sell) * 100) : 0;
                    existing.priceVersion = priceVersion;
                    await existing.save();
                    results.existing.push(`${chem.productName} (${chem.packSize}) - UPDATED`);
                } else {
                    results.existing.push(`${chem.productName} (${chem.packSize})`);
                }
            }
        }

        res.json({
            message: 'CPD products loaded/updated successfully',
            summary: {
                created: results.created.length,
                alreadyExisted: results.existing.length,
                totalProducts: cpdProducts.length
            },
            products: results.created
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all chemicals (with optional filters) - PUBLIC for customer ordering
app.get('/api/chemicals', async (req, res) => {
    try {
        const { sourceSupplier, productName, category, crop, activeOnly, availableOnly } = req.query;
        let query = {};

        if (sourceSupplier) query.sourceSupplier = new RegExp(sourceSupplier, 'i');
        if (productName) query.productName = new RegExp(productName, 'i');
        if (category) query.category = category;
        if (crop) query.crops = crop;
        if (activeOnly === 'true') query.isActive = true;
        if (availableOnly === 'true') query.availableForOrder = true;

        const chemicals = await Chemical.find(query)
            .sort({ productName: 1, packSize: 1 });

        // Get inventory levels for all chemicals
        const inventoryRecords = await Inventory.find({ location: 'main' }).lean();
        const inventoryMap = {};
        inventoryRecords.forEach(inv => {
            const chemId = inv.chemicalId?.toString();
            if (chemId) {
                inventoryMap[chemId] = {
                    quantityAvailable: inv.quantityAvailable || 0,
                    quantityOnHand: inv.quantityOnHand || 0
                };
            }
        });

        // For public view - ONLY show products with valid retail pricing
        // NEVER expose wholesale/cost pricing to public
        const publicChemicals = chemicals
            .filter(c => c.sellPrice > 0) // Only show products with retail price set
            .map(c => {
                const inv = inventoryMap[c._id.toString()] || {};
                return {
                    _id: c._id,
                    productName: c.productName,
                    category: c.category,
                    crops: c.crops,
                    packSize: c.packSize,
                    unit: c.unit,
                    unitsPerPack: c.unitsPerPack,
                    price: serializeMoney(c.sellPrice), // Only the retail price
                    sellPrice: serializeMoney(c.sellPrice),
                    defaultRate: c.defaultRate,
                    rateUnit: c.rateUnit,
                    notes: c.notes,
                    isActive: c.isActive,
                    availableForOrder: c.availableForOrder,
                    inStock: (inv.quantityAvailable || 0) > 0,
                    quantityAvailable: inv.quantityAvailable || 0
                };
            });

        res.json(publicChemicals);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get chemicals with customer's distributor pricing (authenticated customers)
app.get('/api/chemicals/for-customer', authMiddleware, async (req, res) => {
    try {
        const { category, crop } = req.query;
        let query = { isActive: true, availableForOrder: true };

        if (category) query.category = category;
        if (crop) query.crops = crop;

        const chemicals = await Chemical.find(query).sort({ productName: 1, packSize: 1 });

        // Get the customer's representative/distributor
        const repId = req.user.representative || req.user.representativeId;

        // Get distributor pricing for this rep
        let distributorPricing = [];
        if (repId) {
            distributorPricing = await DistributorPricing.find({
                distributorId: repId,
                isAvailable: true
            });
        }

        // Create a map for quick lookup
        const pricingMap = {};
        distributorPricing.forEach(dp => {
            pricingMap[dp.chemicalId.toString()] = dp.retailPrice;
        });

        // Return ONLY products that have a retail price set by distributor
        // NEVER expose wholesale/cost pricing to customers
        const customerChemicals = chemicals
            .map(c => {
                const distributorPrice = pricingMap[c._id.toString()];
                // Must have a valid retail price from distributor
                const retailPrice = distributorPrice || 0;

                if (retailPrice <= 0) {
                    return null; // Don't show products without retail pricing
                }

                return {
                    _id: c._id,
                    productName: c.productName,
                    sourceSupplier: c.sourceSupplier,
                    category: c.category,
                    crops: c.crops,
                    packSize: c.packSize,
                    unit: c.unit,
                    unitsPerPack: c.unitsPerPack,
                    sellPrice: retailPrice,
                    price: retailPrice,
                    defaultRate: c.defaultRate,
                    rateUnit: c.rateUnit,
                    equivalentProduct: c.equivalentProduct,
                    notes: c.notes
                };
            })
            .filter(c => c !== null); // Remove products without retail pricing

        res.json(customerChemicals);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Customer: Get available products with inventory status and sell price ONLY
// Only shows products we have on hand or on order - no cost/admin pricing exposed
app.get('/api/chemicals/available', async (req, res) => {
    try {
        const { category } = req.query;

        // Get all inventory with stock or on order (across ALL locations, not just 'main')
        const inventory = await Inventory.find({
            $or: [
                { quantityOnHand: { $gt: 0 } },
                { quantityAvailable: { $gt: 0 } }
            ]
        }).populate('distributorId', 'name').lean();

        // Get chemicals on pending POs (on order but not yet received)
        const pendingPOs = await PurchaseOrder.find({
            status: { $in: ['draft', 'submitted', 'confirmed', 'partial_received'] }
        }).select('items').lean();

        const onOrderChemIds = new Set();
        const onOrderQty = {};
        for (const po of pendingPOs) {
            for (const item of po.items || []) {
                if (item.chemicalId) {
                    const key = item.chemicalId.toString();
                    onOrderChemIds.add(key);
                    onOrderQty[key] = (onOrderQty[key] || 0) + (item.quantityOrdered || 0);
                }
            }
        }

        // Combine: chemicals that have inventory OR are on order
        const inStockChemIds = new Set(inventory.map(i => i.chemicalId?.toString()).filter(Boolean));
        const allAvailableIds = new Set([...inStockChemIds, ...onOrderChemIds]);

        if (allAvailableIds.size === 0) {
            return res.json([]);
        }

        // Fetch chemical details - only products with sell price set above cost (margins configured)
        const query = {
            _id: { $in: Array.from(allAvailableIds) },
            sellPrice: { $gt: 0 },
            $expr: { $gt: ['$sellPrice', '$costPrice'] }
        };
        if (category) query.category = category;

        const chemicals = await Chemical.find(query)
            .sort({ category: 1, productName: 1 })
            .lean();

        // Build inventory map: aggregate across all locations per chemical
        const invMap = {}; // chemicalId -> { totalOnHand, locations: [{name, location, qty}] }
        inventory.forEach(inv => {
            const key = inv.chemicalId?.toString();
            if (!key) return;
            if (!invMap[key]) {
                invMap[key] = { totalOnHand: 0, locations: [] };
            }
            invMap[key].totalOnHand += (inv.quantityOnHand || 0);
            // Build location info: distributor first name + location name
            const distributorName = inv.distributorId?.name?.split(' ')[0] || '';
            const locName = inv.location && inv.location !== 'main'
                ? inv.location.charAt(0).toUpperCase() + inv.location.slice(1)
                : '';
            const label = distributorName && locName
                ? `${distributorName} - ${locName}`
                : distributorName || locName || 'Main';
            if (inv.quantityOnHand > 0) {
                invMap[key].locations.push({ name: label, qty: inv.quantityOnHand });
            }
        });

        // Return ONLY customer-safe data - NO cost, NO admin price, NO margins
        const available = chemicals.map(c => {
            const invData = invMap[c._id.toString()];
            const onHand = invData?.totalOnHand || 0;
            const onOrder = onOrderQty[c._id.toString()] || 0;

            let availability;
            if (onHand > 0) {
                availability = 'in_stock';
            } else if (onOrder > 0) {
                availability = 'on_order';
            } else {
                availability = 'limited';
            }

            return {
                _id: c._id,
                productName: c.productName,
                sourceSupplier: c.sourceSupplier,
                activeIngredients: (c.activeIngredients || []).map(ai => ({
                    name: ai.name,
                    percentage: ai.percentage
                })),
                category: c.category,
                packSize: c.packSize,
                unit: c.unit,
                unitsPerPack: c.unitsPerPack,
                sellPrice: serializeMoney(c.sellPrice),
                priceIsSpeculated: c.priceIsSpeculated === true,
                defaultRate: c.defaultRate,
                rateUnit: c.rateUnit,
                signalWord: c.signalWord,
                epaRegistrationNumber: c.epaRegistrationNumber,
                labelUrl: c.labelUrl,
                sdsUrl: c.sdsUrl,
                availability,
                quantityOnHand: onHand,
                quantityOnOrder: onOrder,
                isRestrictedUse: c.isRestrictedUse,
                locations: invData?.locations || []
            };
        });

        res.json(available);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});
app.get('/api/chemicals/admin', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { sourceSupplier, productName, category } = req.query;
        let query = {};

        if (sourceSupplier) query.sourceSupplier = new RegExp(sourceSupplier, 'i');
        if (productName) query.productName = new RegExp(productName, 'i');
        if (category) query.category = category;

        const chemicals = await Chemical.find(query)
            .sort({ productName: 1, packSize: 1 });

        // Superadmin and distributors see everything including cost
        res.json(chemicals);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Search chemicals with inventory status (for calculator)
// Auth: all logged-in roles
app.get('/api/chemicals/search', authMiddleware, async (req, res) => {
    try {
        const { q, category, crop, limit = 20 } = req.query;

        // Build query
        let query = { isActive: true, availableForOrder: true };
        if (q) {
            query.productName = new RegExp(q, 'i');
        }
        if (category) {
            query.category = category;
        }
        if (crop) {
            query.crops = crop;
        }

        // Get chemicals
        const chemicals = await Chemical.find(query)
            .select('productName category crops packSize unit unitsPerPack sellPrice defaultRate rateUnit sourceSupplier')
            .limit(parseInt(limit))
            .lean();

        // Get inventory for all chemicals
        const chemicalIds = chemicals.map(c => c._id);
        const inventories = await Inventory.find({
            chemicalId: { $in: chemicalIds },
            location: 'main'
        }).lean();

        // Create inventory map
        const inventoryMap = {};
        inventories.forEach(inv => {
            inventoryMap[inv.chemicalId.toString()] = inv.quantityAvailable || 0;
        });

        // Map chemicals with inventory status
        const results = chemicals.map(c => ({
            _id: c._id,
            productName: c.productName,
            category: c.category,
            crops: c.crops,
            packSize: c.packSize,
            unit: c.unit,
            unitsPerPack: c.unitsPerPack,
            sellPrice: serializeMoney(c.sellPrice),
            defaultRate: c.defaultRate,
            rateUnit: c.rateUnit,
            supplier: c.sourceSupplier,
            onHandQuantity: inventoryMap[c._id.toString()] || 0,
            inStock: (inventoryMap[c._id.toString()] || 0) > 0
        }));

        // Sort by in-stock first, then by name
        results.sort((a, b) => {
            if (a.inStock && !b.inStock) return -1;
            if (!a.inStock && b.inStock) return 1;
            return a.productName.localeCompare(b.productName);
        });

        res.json(results);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Distributor: Update distributor margin on a product (any distributor can do this, changes for all)
app.put('/api/chemicals/:id/distributor-margin', authMiddleware, async (req, res) => {
    try {
        // Any distributor, admin, or superadmin can set distributor margin
        if (!['distributor', 'admin', 'superadmin'].includes(req.user.role)) {
            return res.status(403).json({ error: 'Only distributors and admins can set distributor margin' });
        }

        const { marginDollars } = req.body;
        if (marginDollars === undefined || marginDollars < 0) {
            return res.status(400).json({ error: 'marginDollars is required and must be >= 0' });
        }

        const chemical = await Chemical.findById(req.params.id);
        if (!chemical) return res.status(404).json({ error: 'Product not found' });

        // MAINCHEM imports land with status='pending' and no pricing. This
        // endpoint is outside the rejectPendingChemicalOrders middleware
        // barrier, so without this guard undefined + marginDollars would
        // silently save sellPrice as literal NaN.
        if (chemical.adminPrice == null) {
            return res.status(400).json({
                ok: false,
                error: 'product_missing_admin_price',
                message: 'Cannot set distributor margin — product has no admin price. Admin must set cost and admin margin first.',
                chemicalId: chemical._id,
                productName: chemical.productName,
            });
        }

        chemical.marginDollars = marginDollars;
        chemical.sellPrice = Math.round((chemical.adminPrice + marginDollars) * 100) / 100;
        chemical.margin = chemical.sellPrice > 0 ? Math.round(((chemical.sellPrice - chemical.costPrice) / chemical.sellPrice) * 10000) / 100 : 0;
        chemical.updatedAt = new Date();
        await chemical.save();

        // Sync inventory record
        const inv = await Inventory.findOne({ chemicalId: chemical._id, location: 'main' });
        if (inv) { inv.productName = chemical.productName; inv.updatedAt = new Date(); await inv.save(); }

        res.json({
            _id: chemical._id,
            productName: chemical.productName,
            adminPrice: chemical.adminPrice,
            marginDollars: chemical.marginDollars,
            sellPrice: chemical.sellPrice,
            margin: chemical.margin
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Superadmin: Update admin margin on a product (recalculates admin price and sell price)
app.put('/api/chemicals/:id/admin-margin', authMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can set admin margin' });
        }

        const { adminMarginDollars, costPrice } = req.body;
        const chemical = await Chemical.findById(req.params.id);
        if (!chemical) return res.status(404).json({ error: 'Product not found' });

        if (costPrice !== undefined) chemical.costPrice = costPrice;
        if (adminMarginDollars !== undefined) chemical.adminMarginDollars = adminMarginDollars;

        // Same NaN gate as distributor-margin — costPrice is optional on the
        // schema now, but this endpoint must have it to compute adminPrice.
        // Admin can pass costPrice in the body to set it for the first time.
        if (chemical.costPrice == null) {
            return res.status(400).json({
                ok: false,
                error: 'product_missing_cost_price',
                message: 'Cost price required — cannot calculate admin price without it. Pass costPrice in the request body or set it on the product first.',
                chemicalId: chemical._id,
                productName: chemical.productName,
            });
        }

        // Recalculate prices
        chemical.adminPrice = Math.round((chemical.costPrice + chemical.adminMarginDollars) * 100) / 100;
        chemical.sellPrice = Math.round((chemical.adminPrice + (chemical.marginDollars || 0)) * 100) / 100;
        chemical.margin = chemical.sellPrice > 0 ? Math.round(((chemical.sellPrice - chemical.costPrice) / chemical.sellPrice) * 10000) / 100 : 0;
        chemical.updatedAt = new Date();

        await chemical.save();

        res.json(chemical);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get unique suppliers list
app.get('/api/chemicals/suppliers', async (req, res) => {
    try {
        const suppliers = await Chemical.distinct('sourceSupplier');
        res.json(suppliers.sort());
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get unique product names list
app.get('/api/chemicals/products', async (req, res) => {
    try {
        const products = await Chemical.distinct('productName');
        res.json(products.sort());
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get chemicals by category
app.get('/api/chemicals/category/:category', async (req, res) => {
    try {
        const chemicals = await Chemical.find({
            category: req.params.category,
            isActive: true,
            availableForOrder: true
        }).sort({ productName: 1 });

        res.json(chemicals.map(c => ({
            _id: c._id,
            productName: c.productName,
            packSize: c.packSize,
            unit: c.unit,
            price: serializeMoney(c.sellPrice),
            defaultRate: c.defaultRate,
            rateUnit: c.rateUnit
        })));
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get margin report (admin only)
app.get('/api/chemicals/report/margins', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const chemicals = await Chemical.find({ isActive: true }).sort({ margin: -1 });

        const report = chemicals.map(c => ({
            productName: c.productName,
            packSize: c.packSize,
            costPrice: serializeMoney(c.costPrice),
            sellPrice: serializeMoney(c.sellPrice),
            margin: c.margin,
            profitPerUnit: serializeMoney(new Decimal(c.sellPrice || 0).minus(c.costPrice || 0)),
        }));

        res.json(report);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get price history for a chemical
app.get('/api/chemicals/:id/history', async (req, res) => {
    try {
        const history = await ChemicalPriceHistory.find({ chemicalId: req.params.id })
            .sort({ priceDate: -1 })
            .populate('changedBy', 'name email');

        res.json(history);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Add new chemical (admin only)
app.post('/api/chemicals', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { productName, sourceSupplier, packSize, unit, unitsPerPack, costPrice, sellPrice,
                category, crops, defaultRate, rateUnit, priceVersion, equivalentProduct, notes } = req.body;

        const chemical = new Chemical({
            productName,
            sourceSupplier,
            packSize,
            unit,
            unitsPerPack,
            costPrice,
            sellPrice,
            category: category || 'herbicide',
            crops: crops || [],
            defaultRate,
            rateUnit,
            priceVersion: priceVersion || new Date().toISOString().slice(0, 10),
            equivalentProduct,
            notes,
            createdBy: req.user._id
        });

        await chemical.save();

        // Add to price history
        await ChemicalPriceHistory.create({
            chemicalId: chemical._id,
            productName,
            sourceSupplier,
            packSize,
            unit,
            costPrice,
            sellPrice,
            priceVersion: chemical.priceVersion,
            changedBy: req.user._id
        });

        // Auto-create inventory record for new product
        const existingInv = await Inventory.findOne({ chemicalId: chemical._id, location: 'main' });
        if (!existingInv) {
            await new Inventory({
                chemicalId: chemical._id,
                productName: chemical.productName,
                packSize: chemical.packSize,
                unit: chemical.unit,
                location: 'main',
                quantityOnHand: 0, quantityReserved: 0, quantityAvailable: 0,
                averageCost: chemical.costPrice || 0,
                lastCost: chemical.costPrice || 0
            }).save();
        }

        res.status(201).json(chemical);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update chemical price (admin only)
app.put('/api/chemicals/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { productName, sourceSupplier, manufacturer, costPrice, adminPrice, sellPrice, adminMarginDollars, marginDollars, priceVersion, notes, equivalentProduct, isActive, availableForOrder,
                category, crops, defaultRate, rateUnit, unitsPerPack, packSize, unit, epaRegistrationNumber, signalWord, priceIsSpeculated } = req.body;

        const chemical = await Chemical.findById(req.params.id);
        if (!chemical) {
            return res.status(404).json({ error: 'Chemical not found' });
        }

        // If price changed, save to history
        if ((costPrice !== undefined && costPrice !== chemical.costPrice) ||
            (adminPrice !== undefined && adminPrice !== chemical.adminPrice) ||
            (sellPrice !== undefined && sellPrice !== chemical.sellPrice)) {
            await ChemicalPriceHistory.create({
                chemicalId: chemical._id,
                productName: chemical.productName,
                sourceSupplier: chemical.sourceSupplier,
                packSize: chemical.packSize,
                unit: chemical.unit,
                costPrice: costPrice || chemical.costPrice,
                sellPrice: sellPrice || chemical.sellPrice,
                priceVersion: priceVersion || new Date().toISOString().slice(0, 10),
                changedBy: req.user._id
            });

            if (costPrice !== undefined) chemical.costPrice = costPrice;
            if (adminPrice !== undefined) chemical.adminPrice = adminPrice;
            if (sellPrice !== undefined) chemical.sellPrice = sellPrice;
            chemical.priceDate = new Date();
        }

        // Handle margin dollar amounts (these recalculate prices)
        if (adminMarginDollars !== undefined) {
            chemical.adminMarginDollars = adminMarginDollars;
            // Recalculate admin price from cost + admin margin
            chemical.adminPrice = Math.round((chemical.costPrice + adminMarginDollars) * 100) / 100;
        }
        if (marginDollars !== undefined) {
            chemical.marginDollars = marginDollars;
            // Recalculate sell price from admin price + margin
            chemical.sellPrice = Math.round((chemical.adminPrice + marginDollars) * 100) / 100;
        }

        if (priceVersion !== undefined) chemical.priceVersion = priceVersion;
        if (notes !== undefined) chemical.notes = notes;
        if (equivalentProduct !== undefined) chemical.equivalentProduct = equivalentProduct;
        if (isActive !== undefined) chemical.isActive = isActive;
        if (availableForOrder !== undefined) chemical.availableForOrder = availableForOrder;
        if (productName !== undefined) chemical.productName = productName;
        if (sourceSupplier !== undefined) chemical.sourceSupplier = sourceSupplier;
        if (manufacturer !== undefined) chemical.manufacturer = manufacturer;
        if (category !== undefined) chemical.category = category;
        if (crops !== undefined) chemical.crops = crops;
        if (defaultRate !== undefined) chemical.defaultRate = defaultRate;
        if (rateUnit !== undefined) chemical.rateUnit = rateUnit;
        if (unitsPerPack !== undefined) chemical.unitsPerPack = unitsPerPack;
        if (packSize !== undefined) chemical.packSize = packSize;
        if (unit !== undefined) chemical.unit = unit;
        if (epaRegistrationNumber !== undefined) chemical.epaRegistrationNumber = epaRegistrationNumber;
        if (signalWord !== undefined) chemical.signalWord = signalWord;
        if (priceIsSpeculated !== undefined) chemical.priceIsSpeculated = priceIsSpeculated;

        chemical.updatedAt = new Date();
        await chemical.save();

        // Keep inventory record in sync with product catalog
        const inv = await Inventory.findOne({ chemicalId: chemical._id, location: 'main' });
        if (inv) {
            inv.productName = chemical.productName;
            inv.packSize = chemical.packSize;
            inv.unit = chemical.unit;
            inv.updatedAt = new Date();
            await inv.save();
        } else {
            // Create inventory record if missing
            await new Inventory({
                chemicalId: chemical._id,
                productName: chemical.productName,
                packSize: chemical.packSize,
                unit: chemical.unit,
                location: 'main',
                quantityOnHand: 0, quantityReserved: 0, quantityAvailable: 0,
                averageCost: chemical.costPrice || 0,
                lastCost: chemical.costPrice || 0
            }).save().catch(() => {}); // Ignore duplicate errors
        }

        res.json(chemical);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============================================================================
// FLASH SALE — admin-controlled sale mode with 95% price floor (HARD RULE)
// ============================================================================
// Kyle policy (2026-11-11): never discount more than 5% off retail. The floor
// is enforced in the Chemical.pre('validate') hook on the model itself, so it
// applies on every save path. These endpoints apply the floor explicitly too
// for better error messages, and so a bulk update that would violate the floor
// fails fast with a list of offenders instead of saving some and rejecting
// others mid-stream.

// Global sale-mode toggle. When true, the public storefront (retail-prices,
// catalog pages) shows salePrice as the active price for any item with
// onSale=true. When false, the storefront ignores salePrice entirely.
let _saleModeCache = null;
async function getSaleMode() {
    if (_saleModeCache !== null) return _saleModeCache;
    // Settings is a KV-ish doc stored in business.json. For simplicity we
    // store the sale-mode flag in a dedicated small collection keyed by
    // name='saleMode'. Falls back to false if nothing is set.
    try {
        const SaleSetting = mongoose.models.SaleSetting || mongoose.model('SaleSetting', new mongoose.Schema({
            key: { type: String, required: true, unique: true },
            value: mongoose.Schema.Types.Mixed,
            updatedAt: { type: Date, default: Date.now },
            updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
        }));
        const doc = await SaleSetting.findOne({ key: 'saleMode' });
        _saleModeCache = doc ? !!doc.value?.active : false;
        return _saleModeCache;
    } catch (e) {
        return false;
    }
}
function _invalidateSaleModeCache() { _saleModeCache = null; }

// GET /api/admin/sale/mode — read current sale mode
app.get('/api/admin/sale/mode', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const SaleSetting = mongoose.models.SaleSetting || mongoose.model('SaleSetting', new mongoose.Schema({
            key: { type: String, required: true, unique: true },
            value: mongoose.Schema.Types.Mixed,
            updatedAt: { type: Date, default: Date.now },
            updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
        }));
        const doc = await SaleSetting.findOne({ key: 'saleMode' });
        const onSaleCount = await Chemical.countDocuments({ onSale: true, isActive: true });
        res.json({
            active: doc ? !!doc.value?.active : false,
            label: doc?.value?.label || null,
            startsAt: doc?.value?.startsAt || null,
            endsAt: doc?.value?.endsAt || null,
            updatedAt: doc?.updatedAt || null,
            onSaleCount
        });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// PUT /api/admin/sale/mode — toggle sale mode on/off
app.put('/api/admin/sale/mode', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { active, label, startsAt, endsAt } = req.body;
        if (typeof active !== 'boolean') {
            return res.status(400).json({ error: 'active (boolean) is required' });
        }
        const SaleSetting = mongoose.models.SaleSetting || mongoose.model('SaleSetting', new mongoose.Schema({
            key: { type: String, required: true, unique: true },
            value: mongoose.Schema.Types.Mixed,
            updatedAt: { type: Date, default: Date.now },
            updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
        }));
        const doc = await SaleSetting.findOneAndUpdate(
            { key: 'saleMode' },
            {
                key: 'saleMode',
                value: { active, label: label || null, startsAt: startsAt || null, endsAt: endsAt || null },
                updatedAt: new Date(),
                updatedBy: req.user._id
            },
            { upsert: true, new: true }
        );
        _invalidateSaleModeCache();
        res.json({ ok: true, active, label: doc.value?.label, startsAt: doc.value?.startsAt, endsAt: doc.value?.endsAt });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// PUT /api/admin/chemicals/:id/sale-price — set/clear sale price for one chemical
// Request body: { salePrice: number|null, onSale: boolean, note: string }
// Sending salePrice=null OR onSale=false clears the sale.
// Floor rule: salePrice must be >= 0.95 * sellPrice (enforced here AND in model).
app.put('/api/admin/chemicals/:id/sale-price', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { salePrice, onSale, note } = req.body;
        const chemical = await Chemical.findById(req.params.id);
        if (!chemical) return res.status(404).json({ error: 'Chemical not found' });

        // Clear sale
        if (salePrice === null || salePrice === undefined || onSale === false || Number(salePrice) <= 0) {
            chemical.salePrice = null;
            chemical.onSale = false;
            chemical.saleStartedAt = null;
            chemical.saleEndsAt = null;
            chemical.saleNote = null;
            await chemical.save();
            return res.json({ ok: true, cleared: true, chemical });
        }

        // Set sale — enforce floor explicitly for a clear error before save
        const retail = Number(chemical.sellPrice);
        const sale = Number(salePrice);
        if (!retail || retail <= 0) {
            return res.status(400).json({
                error: 'Cannot set a sale price before the regular retail price (sellPrice) is set on this product.'
            });
        }
        const floor = Math.round(retail * 0.95 * 100) / 100;
        if (sale < floor) {
            return res.status(400).json({
                error: `Sale price $${sale.toFixed(2)} is below the 95% floor of $${floor.toFixed(2)} (retail $${retail.toFixed(2)}). Maximum discount is 5% of retail.`,
                floor,
                retail,
                attempted: sale
            });
        }

        chemical.salePrice = sale;
        chemical.onSale = true;
        if (!chemical.saleStartedAt) chemical.saleStartedAt = new Date();
        if (note !== undefined) chemical.saleNote = note || null;
        await chemical.save();
        res.json({ ok: true, chemical });
    } catch (e) {
        res.status(400).json({ error: e.message });
    }
});

// POST /api/admin/sale/bulk-apply — apply a sale across many products at once
// Request body: { items: [{chemicalId, salePrice}], note }
// Validates the entire batch first. If any item violates the 95% floor, the
// whole batch is rejected with the list of offenders — no partial saves.
app.post('/api/admin/sale/bulk-apply', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { items, note } = req.body;
        if (!Array.isArray(items) || !items.length) {
            return res.status(400).json({ error: 'items must be a non-empty array of {chemicalId, salePrice}' });
        }

        // Validate the whole batch up front
        const ids = items.map(i => i.chemicalId).filter(Boolean);
        const chemicals = await Chemical.find({ _id: { $in: ids } });
        const byId = new Map(chemicals.map(c => [String(c._id), c]));
        const violations = [];

        for (const item of items) {
            const c = byId.get(String(item.chemicalId));
            if (!c) {
                violations.push({ chemicalId: item.chemicalId, reason: 'not found' });
                continue;
            }
            const retail = Number(c.sellPrice);
            const sale = Number(item.salePrice);
            if (!retail || retail <= 0) {
                violations.push({ chemicalId: item.chemicalId, productName: c.productName, reason: 'retail price not set' });
                continue;
            }
            if (!sale || sale <= 0) {
                violations.push({ chemicalId: item.chemicalId, productName: c.productName, reason: 'sale price must be > 0' });
                continue;
            }
            const floor = Math.round(retail * 0.95 * 100) / 100;
            if (sale < floor) {
                violations.push({
                    chemicalId: item.chemicalId,
                    productName: c.productName,
                    retail,
                    floor,
                    attempted: sale,
                    reason: `below 95% floor of $${floor.toFixed(2)}`
                });
            }
        }

        if (violations.length) {
            return res.status(400).json({
                error: `Batch rejected — ${violations.length} item(s) violate the 95% floor or are otherwise invalid. No prices were changed.`,
                violations
            });
        }

        // All clean — apply
        const now = new Date();
        let applied = 0;
        for (const item of items) {
            const c = byId.get(String(item.chemicalId));
            c.salePrice = Number(item.salePrice);
            c.onSale = true;
            if (!c.saleStartedAt) c.saleStartedAt = now;
            if (note) c.saleNote = note;
            await c.save();
            applied++;
        }
        res.json({ ok: true, applied, note: note || null });
    } catch (e) {
        res.status(400).json({ error: e.message });
    }
});

// POST /api/admin/sale/clear-all — clear sale pricing on every chemical.
// Use this at the end of a sale to wipe salePrice back to null everywhere.
app.post('/api/admin/sale/clear-all', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const result = await Chemical.updateMany(
            { onSale: true },
            { $set: { salePrice: null, onSale: false, saleEndsAt: new Date(), saleNote: null } }
        );
        res.json({ ok: true, cleared: result.modifiedCount || 0 });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/sale/active — PUBLIC endpoint. Lists all products currently on sale.
// Shape matches what the public /sale page needs: id, productName, packSize,
// unit, sellPrice (crossed out), salePrice, discount %, inventory available.
app.get('/api/sale/active', async (req, res) => {
    try {
        const saleMode = await getSaleMode();
        if (!saleMode) return res.json({ active: false, items: [] });
        const items = await Chemical.find({
            onSale: true,
            isActive: true,
            availableForOrder: true,
            status: 'approved'
        }).select('productName tradeName manufacturer packSize unit sellPrice salePrice saleNote category').lean();

        // Audit finding H fix (2026-11-29): include live quantityAvailable so the
        // storefront can hide out-of-stock items (or label them backorder) rather
        // than letting customers add infinite qty to cart and getting a surprise
        // at Kyle's end. Aggregate across all warehouse locations.
        const chemIds = items.map(i => i._id);
        const availByChemical = await Inventory.aggregate([
            { $match: { chemicalId: { $in: chemIds } } },
            { $group: {
                _id: '$chemicalId',
                totalOnHand: { $sum: '$quantityOnHand' },
                totalReserved: { $sum: '$quantityReserved' }
            }}
        ]);
        const availMap = new Map(availByChemical.map(a => [
            String(a._id),
            Math.max(0, (Number(a.totalOnHand) || 0) - (Number(a.totalReserved) || 0))
        ]));

        const formatted = items.map(i => {
            const quantityAvailable = availMap.get(String(i._id)) || 0;
            return {
                id: i._id,
                productName: i.productName,
                tradeName: i.tradeName,
                manufacturer: i.manufacturer,
                packSize: i.packSize,
                unit: i.unit,
                retailPrice: i.sellPrice,
                salePrice: i.salePrice,
                discountPercent: i.sellPrice ? Math.round(((i.sellPrice - i.salePrice) / i.sellPrice) * 100 * 10) / 10 : 0,
                savings: i.sellPrice && i.salePrice ? Math.round((i.sellPrice - i.salePrice) * 100) / 100 : 0,
                category: i.category,
                saleNote: i.saleNote,
                quantityAvailable,
                inStock: quantityAvailable > 0
            };
        });
        res.json({ active: true, count: formatted.length, items: formatted });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// ============================================================================
// PUBLIC SALE PREORDER — the "click → purchase → pay → pickup" intake
// ============================================================================
// Visitors arrive from the email blast CTA, browse /sale.html, add items to
// a cart, fill out contact info + pickup preference, and submit. We create
// a QuoteRequest tagged source='sale-preorder' so Kyle sees it in the
// existing Preorders admin tab. Kyle reviews, confirms availability, issues
// an invoice (existing flow), customer pays, customer picks up.
//
// Hardening:
//   - rate limited (5/10min/IP) to stop bot floods
//   - server re-reads salePrice from DB for each item; client-posted price
//     is a hint only, never trusted
//   - server also re-enforces the 95% floor: if a client somehow posts a
//     price below the floor, the submission is rejected
//   - items must actually be onSale AND sale mode must be ON; otherwise
//     the preorder is rejected (no stealth orders at sale prices after a
//     sale ends)

app.post('/api/sale/preorder', salePreorderLimiter, async (req, res) => {
    try {
        const saleActive = await getSaleMode();
        if (!saleActive) {
            return res.status(400).json({ error: 'The sale is not currently active. Please check back soon.' });
        }

        const { customerName, customerEmail, customerPhone, farmName, pickupLocation, notes, items } = req.body || {};
        if (!customerName || !customerEmail) {
            return res.status(400).json({ error: 'Name and email are required.' });
        }
        if (!Array.isArray(items) || !items.length) {
            return res.status(400).json({ error: 'Your cart is empty.' });
        }
        // Size caps — stop a bot from submitting { items: [...100000] } or
        // { quantity: 99999999 } per line. Caps are generous for real buyers.
        const MAX_PREORDER_ITEMS = 50;
        const MAX_QTY_PER_ITEM = 10000;
        if (items.length > MAX_PREORDER_ITEMS) {
            return res.status(400).json({ error: `Preorder has too many line items (max ${MAX_PREORDER_ITEMS}). Split into multiple orders or call your sales rep.` });
        }
        // Simple string size caps on the user-supplied notes/name fields.
        const trimIfString = (v, maxLen) => (typeof v === 'string' ? v.slice(0, maxLen) : v);
        const safeCustomerName = trimIfString(customerName, 200);
        const safeCustomerEmail = trimIfString(customerEmail, 200);
        const safeCustomerPhone = trimIfString(customerPhone, 50);
        const safeFarmName = trimIfString(farmName, 200);
        const safePickupLocation = trimIfString(pickupLocation, 200);
        const safeNotes = trimIfString(notes, 2000);

        // Server-authoritative pricing — ignore client-posted prices, pull from DB
        const ids = items.map(i => i.chemicalId).filter(Boolean);
        const chemicals = await Chemical.find({ _id: { $in: ids } });
        const byId = new Map(chemicals.map(c => [String(c._id), c]));

        // Availability per chemical — audit finding H fix: validate the customer
        // isn't ordering more than we actually have on shelves (summed across
        // all warehouse locations). Prevents the Flash Sale from being oversold
        // silently and surfacing only when Kyle tries to invoice.
        const availByChemical = await Inventory.aggregate([
            { $match: { chemicalId: { $in: ids.map(id => (typeof id === 'string' ? new mongoose.Types.ObjectId(id) : id)) } } },
            { $group: {
                _id: '$chemicalId',
                totalOnHand: { $sum: '$quantityOnHand' },
                totalReserved: { $sum: '$quantityReserved' }
            }}
        ]);
        const availMap = new Map(availByChemical.map(a => [
            String(a._id),
            Math.max(0, (Number(a.totalOnHand) || 0) - (Number(a.totalReserved) || 0))
        ]));

        const resolvedItems = [];
        let total = 0;
        const errors = [];

        for (const i of items) {
            const c = byId.get(String(i.chemicalId));
            if (!c) { errors.push({ item: i, reason: 'not found' }); continue; }
            if (!c.onSale || !c.salePrice || c.salePrice <= 0) {
                errors.push({ item: i, productName: c.productName, reason: 'no longer on sale' });
                continue;
            }
            const retail = Number(c.sellPrice) || 0;
            const sale = Number(c.salePrice);
            const floor = Math.round(retail * 0.95 * 100) / 100;
            if (sale < floor) {
                // Shouldn't happen — model hook enforces it — but double-check
                errors.push({ item: i, productName: c.productName, reason: 'price below floor (admin fix needed)' });
                continue;
            }
            const qty = Math.min(MAX_QTY_PER_ITEM, Math.max(1, parseInt(i.quantity) || 1));
            if (qty !== (parseInt(i.quantity) || 1) && (parseInt(i.quantity) || 1) > MAX_QTY_PER_ITEM) {
                errors.push({ item: i, productName: c.productName, reason: `quantity capped at ${MAX_QTY_PER_ITEM} per item` });
                continue;
            }
            const available = availMap.get(String(c._id)) || 0;
            if (qty > available) {
                errors.push({
                    item: i, productName: c.productName,
                    reason: `requested ${qty} but only ${available} ${c.unit || ''} available right now`,
                    requested: qty, available
                });
                continue;
            }
            const lineTotal = Math.round(sale * qty * 100) / 100;
            total += lineTotal;
            resolvedItems.push({
                chemicalId: c._id,
                productName: c.productName,
                category: c.category,
                packSize: c.packSize,
                unit: c.unit,
                quantityNeeded: qty,
                sellPrice: sale,       // frozen at sale price
                totalPrice: lineTotal,
                isPriced: true
            });
        }

        if (!resolvedItems.length) {
            return res.status(400).json({
                error: 'None of the items in your cart are available at a sale price right now. The sale may have just ended.',
                errors
            });
        }

        // Create the QuoteRequest (reuse the existing admin Preorders tab).
        // customerId is omitted — anonymous public visitors don't have accounts.
        // The schema makes customerId optional when source='sale-preorder'.
        const quoteRequest = new QuoteRequest({
            customerName: safeCustomerName,
            customerEmail: String(safeCustomerEmail).trim().toLowerCase(),
            customerPhone: safeCustomerPhone || '',
            items: resolvedItems,
            customerNotes: [
                safeFarmName ? `Farm: ${safeFarmName}` : null,
                safePickupLocation ? `Pickup: ${safePickupLocation}` : null,
                safeNotes ? `Notes: ${safeNotes}` : null
            ].filter(Boolean).join('\n'),
            deliveryLocation: safePickupLocation || 'Pickup — location TBD',
            estimatedTotal: Math.round(total * 100) / 100,
            status: 'submitted',
            // Tag it so admin can filter sale preorders from regular quotes
            source: 'sale-preorder'
        });
        await quoteRequest.save();

        // Fire-and-forget confirmation emails (customer + admin). We don't
        // block the response on email delivery — the preorder is already saved.
        (async () => {
            try {
                const transporter = createEmailTransporter();
                if (!transporter) return;
                const from = process.env.FROM_EMAIL || 'no-reply@acreprofit.com';
                const siteUrl = process.env.FRONTEND_URL || 'https://acreprofit.com';
                const itemsHtml = resolvedItems.map(it => `
                    <tr>
                        <td style="padding:8px;border-bottom:1px solid #e5e7eb;">${_escapeHtml(it.productName)}<br><span style="color:#6b7280;font-size:12px;">${_escapeHtml(it.packSize)} ${_escapeHtml(it.unit || '')}</span></td>
                        <td style="padding:8px;border-bottom:1px solid #e5e7eb;text-align:right;">${it.quantityNeeded}</td>
                        <td style="padding:8px;border-bottom:1px solid #e5e7eb;text-align:right;">$${it.sellPrice.toFixed(2)}</td>
                        <td style="padding:8px;border-bottom:1px solid #e5e7eb;text-align:right;">$${it.totalPrice.toFixed(2)}</td>
                    </tr>
                `).join('');
                const summary = `
                    <table style="width:100%;border-collapse:collapse;">
                        <thead><tr style="background:#f9fafb;">
                            <th style="padding:8px;text-align:left;">Product</th>
                            <th style="padding:8px;text-align:right;">Qty</th>
                            <th style="padding:8px;text-align:right;">Sale Price</th>
                            <th style="padding:8px;text-align:right;">Line Total</th>
                        </tr></thead>
                        <tbody>${itemsHtml}</tbody>
                        <tfoot><tr><td colspan="3" style="padding:8px;text-align:right;font-weight:700;">Total:</td><td style="padding:8px;text-align:right;font-weight:700;">$${(Math.round(total * 100) / 100).toFixed(2)}</td></tr></tfoot>
                    </table>
                `;

                // Customer confirmation
                await transporter.sendMail({
                    from,
                    to: safeCustomerEmail,
                    subject: `Preorder received — ${quoteRequest.quoteNumber}`,
                    html: `
                        <div style="font-family:system-ui,-apple-system,sans-serif;max-width:640px;margin:0 auto;padding:24px;">
                            <h2 style="color:#059669;">Thanks — we've got your preorder.</h2>
                            <p>Hi ${_escapeHtml(safeCustomerName)},</p>
                            <p>We received your flash sale preorder <strong>${_escapeHtml(quoteRequest.quoteNumber)}</strong>. Kyle will confirm availability and send an invoice. Once paid, your products will be ready for pickup.</p>
                            ${summary}
                            <p style="margin-top:20px;">Questions? Just reply to this email, or call your sales rep.</p>
                            <p style="color:#6b7280;font-size:12px;margin-top:24px;">AcreProfit LLC</p>
                        </div>
                    `
                });

                // Admin notification — only sent if an env var names a recipient.
                // We intentionally do NOT hardcode a fallback address: the admin
                // can set SALE_PREORDER_NOTIFY_EMAIL (or ADMIN_NOTIFY_EMAIL) in
                // Render env, or wire a superadmin lookup here later. Without
                // one, the preorder is saved and the customer confirmation
                // still goes out; we just skip the internal notification.
                const adminTo = process.env.SALE_PREORDER_NOTIFY_EMAIL || process.env.ADMIN_NOTIFY_EMAIL;
                if (adminTo) await transporter.sendMail({
                    from,
                    to: adminTo,
                    subject: `New sale preorder — ${quoteRequest.quoteNumber} — ${safeCustomerName}`,
                    html: `
                        <div style="font-family:system-ui,-apple-system,sans-serif;max-width:640px;margin:0 auto;padding:24px;">
                            <h2>New flash sale preorder</h2>
                            <p><strong>${_escapeHtml(safeCustomerName)}</strong> &lt;${_escapeHtml(safeCustomerEmail)}&gt;${safeCustomerPhone ? ' · ' + _escapeHtml(safeCustomerPhone) : ''}</p>
                            ${safeFarmName ? `<p>Farm: ${_escapeHtml(safeFarmName)}</p>` : ''}
                            ${safePickupLocation ? `<p>Pickup: ${_escapeHtml(safePickupLocation)}</p>` : ''}
                            ${safeNotes ? `<p>Notes: ${_escapeHtml(safeNotes)}</p>` : ''}
                            ${summary}
                            <p><a href="${siteUrl}/admin.html#quote-requests" style="color:#059669;">Open in admin →</a></p>
                        </div>
                    `
                });
            } catch (e) {
                console.error('[sale preorder] confirmation email failed:', e.message);
            }
        })();

        res.json({
            ok: true,
            quoteNumber: quoteRequest.quoteNumber,
            preorderId: quoteRequest._id,
            total: Math.round(total * 100) / 100,
            itemCount: resolvedItems.length,
            rejected: errors
        });
    } catch (e) {
        console.error('[sale preorder] error:', e);
        res.status(500).json({ error: e.message });
    }
});

// ============================================================================
// TY'S FLASH SALE INVENTORY IMPORT
// ============================================================================
// Ty Mollohan (M5 Ag) handed off his inventory for the end-of-year flash
// sale. These are bulk chemicals he already paid for; AcreProfit is now
// selling them. Price in ty-inventory.json is the acquisition cost from
// Ty to AcreProfit. Admin picks a catalog match + confirms retail in the
// import UI (admin-ty-sale-import.html). The 95% floor still applies on
// apply.
const TY_INVENTORY_JSON_PATH = require('path').join(__dirname, 'ty-inventory.json');

// Fuzzy-match a Ty product name to a Chemical doc. Returns the best match
// candidates ranked by score. Matching is intentionally lenient — Ty's PDF
// uses shorthand ("Glypex" for Glyphosate, "Flumi" for Flumioxazin), so we
// need the UI to show 2-3 candidates and let Kyle pick.
function _tyProductMatches(tyName, allChemicals) {
    const norm = s => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const nTy = norm(tyName);
    // Hardcoded aliases for Ty's shorthand → canonical name tokens
    const aliases = {
        'lv6': ['lv6', 'lv 6', 'defylv6', '24dester', '24-dester'],
        'dicamba': ['dicamba'],
        'glypex': ['glyphosate', 'xsate', 'glypex'],
        'atrazine': ['atrazine', 'aatrex'],
        'flumi': ['flumioxazin', 'valor', 'flumi'],
        'sulfen': ['sulfentrazone', 'sulfen'],
        'metrybuzin': ['metribuzin', 'rancor', 'tricor'],
        'mesulfuron': ['metsulfuron', 'escort', 'ally'],
        'hydrovant': ['hydrovant'],
        'parapex': ['paraquat', 'parapex', 'gramoxone'],
        'status': ['status', 'diflufenzopyr'],
        'meso': ['mesotrione', 'meso', 'callisto'],
        'peak': ['prosulfuron', 'peak'],
        'anthemnxt': ['anthemnxt', 'anthem'],
        'clethodim': ['clethodim', 'select'],
        'flagstafffluroxipure': ['fluroxypyr', 'fluroxipure', 'starane', 'flagstaff'],
        '24damine': ['24damine', '24-damine', 'amine4']
    };
    const tokens = aliases[nTy] || [nTy];
    const candidates = [];
    for (const c of allChemicals) {
        const nName = norm(c.productName);
        const nTrade = norm(c.tradeName);
        let score = 0;
        for (const t of tokens) {
            if (nName.includes(t) || nTrade.includes(t)) score += 10;
            if (nName === t || nTrade === t) score += 20;
        }
        // Also consider substring match against raw ty name
        if (nTy && (nName.includes(nTy) || nTrade.includes(nTy))) score += 5;
        if (score > 0) candidates.push({ id: c._id, productName: c.productName, tradeName: c.tradeName, packSize: c.packSize, unit: c.unit, costPrice: c.costPrice, adminPrice: c.adminPrice, sellPrice: c.sellPrice, score });
    }
    return candidates.sort((a, b) => b.score - a.score).slice(0, 4);
}

// GET /api/admin/sale/ty-inventory/invoice-match
// Returns the pre-built reconciliation of Ty's 19 handoff items back to the
// specific supplier invoices they came from. See ty-inventory-invoice-match.json
// for the full analysis. Each row is tagged with ownership (M5 Ag vs AP vs
// ToGo AG LLC) and a confidence rating (exact / high).
app.get('/api/admin/sale/ty-inventory/invoice-match', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const fs = require('fs');
        const path = require('path');
        const raw = fs.readFileSync(path.join(__dirname, 'ty-inventory-invoice-match.json'), 'utf8');
        res.json(JSON.parse(raw));
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/admin/reconciliation/invoice-payment-match
// Every supplier invoice cross-referenced against actual bank withdrawals
// in banking.json. Kyle flagged 2026-11-11 that ownership must follow the
// CASH TRAIL (which account paid), not the Sims billing label. This endpoint
// surfaces which invoices are confirmed by a withdrawal and which aren't.
app.get('/api/admin/reconciliation/invoice-payment-match', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const fs = require('fs');
        const path = require('path');
        const raw = fs.readFileSync(path.join(__dirname, 'supplier-invoice-payment-match.json'), 'utf8');
        res.json(JSON.parse(raw));
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/admin/sale/ty-inventory/loan-impact
// Returns the ledger math for transferring Kyle-funded items (the 9 "ownership
// mismatch" rows) from the M77 Ag loan ledger to the M5 Ag loan ledger.
// Per Kyle's direction 2026-11-11: "if kyle bought them, they need to
// transferred to Ty, so there needs to be a reductions from Kyle's loan and
// added to Ty's loan."
app.get('/api/admin/sale/ty-inventory/loan-impact', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const fs = require('fs');
        const path = require('path');
        const raw = fs.readFileSync(path.join(__dirname, 'ty-handoff-loan-impact.json'), 'utf8');
        res.json(JSON.parse(raw));
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/admin/sale/ty-inventory/preview
// Returns Ty's inventory with best-guess catalog matches for each row.
app.get('/api/admin/sale/ty-inventory/preview', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const fs = require('fs');
        const raw = fs.readFileSync(TY_INVENTORY_JSON_PATH, 'utf8');
        const ty = JSON.parse(raw);

        // Pull every active chemical name to run fuzzy matches against
        const allChems = await Chemical.find({ isActive: true })
            .select('productName tradeName packSize unit costPrice adminPrice sellPrice salePrice onSale')
            .lean();

        const rows = ty.items.map((item, idx) => {
            const candidates = _tyProductMatches(item.productName, allChems);
            return {
                index: idx,
                date: item.date,
                tyProductName: item.productName,
                quantity: item.quantity,
                unit: item.unit,
                tyPrice: item.tyPrice,
                lineTotal: item.lineTotal,
                notes: item.notes || null,
                candidates,
                suggestedMatchId: candidates[0]?.id || null
            };
        });

        res.json({
            meta: ty._meta,
            rows,
            totalValueAtTyPricing: ty._meta?.totalValueAtTyPricing || null
        });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// POST /api/admin/sale/ty-inventory/finalize
// Body: { dryRun: boolean, markupPercent?: number }
// One-click finalize for all 19 of Ty's items. For each row:
//   - COGS = invoice unit cost from ty-inventory.json (locked at the actual
//     supplier invoice price — Kyle's 3-tier rule: cost is invariant)
//   - Finds best catalog match by fuzzy name alias
//   - If match exists AND has a non-zero sellPrice: use existing retail;
//     salePrice = retail * 0.95 (max 5% off)
//   - If match exists but no retail set: compute retail = COGS * (1 + markup);
//     split: admin margin = COGS * 0.15, distributor margin = COGS * 0.20
//   - If no match: create new Chemical with the computed 3-tier pricing
//   - Adds Ty's quantity to Inventory at location 'otis' (Ty's warehouse)
// Returns a per-row report. With dryRun=true, nothing is saved.
app.post('/api/admin/sale/ty-inventory/finalize', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const fs = require('fs');
        const path = require('path');
        const { dryRun = false, markupPercent = 35, force = false } = req.body || {};
        const ty = JSON.parse(fs.readFileSync(path.join(__dirname, 'ty-inventory.json'), 'utf8'));

        // Idempotency guard — Kyle hits the button, network times out, Kyle hits
        // again: without this we double-apply all 19 line items (20 gal becomes
        // 40 gal at Otis). The marker is persisted in the SaleSetting KV we
        // already use for sale-mode state. force=true (from a "Re-run anyway"
        // UI control) bypasses the check.
        const SaleSetting = mongoose.models.SaleSetting || mongoose.model('SaleSetting', new mongoose.Schema({
            key: { type: String, required: true, unique: true },
            value: mongoose.Schema.Types.Mixed,
            updatedAt: { type: Date, default: Date.now },
            updatedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' }
        }));
        if (!dryRun && !force) {
            const existing = await SaleSetting.findOne({ key: 'ty-finalize-applied' });
            if (existing && existing.value?.at) {
                return res.status(409).json({
                    error: 'Ty import was already finalized.',
                    alreadyFinalized: true,
                    at: existing.value.at,
                    by: existing.value.by,
                    appliedCount: existing.value.appliedCount,
                    hint: 'Pass { force: true } to re-apply. Doing so WILL re-add Ty\'s quantities on top of what is already in Otis — only use force after rolling back the prior run.'
                });
            }
        }

        // Pull every active chemical name to match against
        const allChems = await Chemical.find({ isActive: true })
            .select('productName tradeName packSize unit costPrice adminPrice sellPrice salePrice onSale unitsPerPack category')
            .lean();

        const results = [];
        const Inventory = mongoose.models.Inventory;
        // Category guesses by product name — helps when creating new Chemicals
        const categoryGuess = (name) => {
            const n = String(name || '').toLowerCase();
            if (/glyph|gly|dicamba|24d|2,4|lv6|atrazine|sulfen|flumi|parapex|paraquat|clethodim|flagstaff|fluroxy|starane|metrybuzin|metribuz|mesulf|metsulf|meso|mesotri|peak|anthem|status|valor|chem/.test(n)) return 'herbicide';
            if (/flumi|fungi/.test(n)) return 'fungicide';
            if (/insect/.test(n)) return 'insecticide';
            if (/ams|hydrovant|adjuvant|surfactant/.test(n)) return 'adjuvant';
            return 'herbicide';
        };

        for (const [idx, item] of ty.items.entries()) {
            try {
                const cogs = Number(item.cogs) || Number(item.tyPrice) || 0;
                if (!cogs) {
                    results.push({ index: idx, ok: false, product: item.productName, reason: 'no COGS available' });
                    continue;
                }

                // Find best match (reuse the alias table)
                const candidates = _tyProductMatches(item.productName, allChems);
                const match = candidates[0];

                let chemical;
                let createdNew = false;
                let retail;
                let adminPrice;

                if (match && Number(match.sellPrice) > 0) {
                    // Matched with existing retail — keep it
                    chemical = await Chemical.findById(match.id);
                    retail = Number(chemical.sellPrice);
                    adminPrice = Number(chemical.adminPrice) || Math.round((cogs + (retail - cogs) * 0.4) * 100) / 100;
                } else {
                    // Compute retail from COGS using 3-tier markup
                    // Admin margin: 15% of cost; Distributor margin: 20% of cost; total markup ~35%
                    const adminMarginDollars = Math.round(cogs * 0.15 * 100) / 100;
                    const distMarginDollars = Math.round(cogs * 0.20 * 100) / 100;
                    adminPrice = Math.round((cogs + adminMarginDollars) * 100) / 100;
                    retail = Math.round((adminPrice + distMarginDollars) * 100) / 100;
                }

                const salePrice = Math.round(retail * 0.95 * 100) / 100;

                if (dryRun) {
                    results.push({
                        index: idx,
                        ok: true,
                        dryRun: true,
                        product: item.productName,
                        tyQty: item.quantity,
                        unit: item.unit,
                        cogs,
                        cogsSource: item.cogsSource,
                        matched: !!match,
                        existingProduct: match?.productName || null,
                        createdNew: !match,
                        retail,
                        adminPrice,
                        salePrice,
                        margin: {
                            adminMarginDollars: Math.round((adminPrice - cogs) * 100) / 100,
                            distributorMarginDollars: Math.round((retail - adminPrice) * 100) / 100
                        }
                    });
                    continue;
                }

                // Apply for real
                if (match) {
                    chemical = await Chemical.findById(match.id);
                    chemical.costPrice = cogs;
                    chemical.adminPrice = adminPrice;
                    chemical.sellPrice = retail;
                    chemical.adminMarginDollars = Math.round((adminPrice - cogs) * 100) / 100;
                    chemical.marginDollars = Math.round((retail - adminPrice) * 100) / 100;
                } else {
                    chemical = new Chemical({
                        productName: item.productName,
                        packSize: item.unit === 'gal' ? '1 gal' : item.unit === 'lbs' ? '1 lb' : '1 oz',
                        unit: item.unit,
                        costPrice: cogs,
                        adminPrice,
                        sellPrice: retail,
                        adminMarginDollars: Math.round((adminPrice - cogs) * 100) / 100,
                        marginDollars: Math.round((retail - adminPrice) * 100) / 100,
                        category: categoryGuess(item.productName),
                        isActive: true,
                        availableForOrder: true,
                        status: 'approved',
                        addedBy: `TyFinalize:${req.user.name}`,
                        sourceSupplier: 'M5 Ag (Ty handoff)',
                        notes: `Added via Ty flash-sale finalize. COGS from ${item.cogsSource || 'Ty PDF'}.`
                    });
                    createdNew = true;
                }

                // Set sale price (pre('validate') hook will enforce 95% floor)
                chemical.salePrice = salePrice;
                chemical.onSale = true;
                if (!chemical.saleStartedAt) chemical.saleStartedAt = new Date();
                chemical.saleNote = 'End-of-year flash sale (Ty inventory)';

                await chemical.save();

                // Add Ty's qty to Inventory at Otis location + write an
                // InventoryBatch so the lifecycle UI has FIFO trace for Ty's
                // stock. Audit finding K fix (2026-11-29): without a batch the
                // "which PO did this come from" column is blank for Ty's
                // $208k; set `poNumber: TY-HANDOFF-2026-11` as a synthetic
                // marker so it's obvious in reports. Also set distributorId
                // to Ty's user id so "Held By" shows Ty instead of Unassigned.
                if (Inventory) {
                    // Resolve Ty's distributor user id (best-effort; null if not found).
                    let tyDistributorId = null;
                    try {
                        const tyUser = await User.findOne({
                            role: { $in: ['distributor', 'partner'] },
                            $or: [
                                { representativeId: 'ty' },
                                { email: /mollohan/i }
                            ]
                        }).select('_id').lean();
                        if (tyUser) tyDistributorId = tyUser._id;
                    } catch (_) { /* best effort */ }

                    let inv = await Inventory.findOne({ chemicalId: chemical._id, location: 'otis' });
                    if (!inv) {
                        inv = new Inventory({
                            chemicalId: chemical._id,
                            productName: chemical.productName,
                            packSize: chemical.packSize,
                            unit: chemical.unit,
                            location: 'otis',
                            quantityOnHand: 0,
                            quantityReserved: 0,
                            quantityAvailable: 0,
                            averageCost: 0,
                            lastCost: 0,
                            distributorId: tyDistributorId
                        });
                    } else if (!inv.distributorId && tyDistributorId) {
                        inv.distributorId = tyDistributorId;
                    }
                    const addQty = Number(item.quantity) || 0;
                    const prevQty = Number(inv.quantityOnHand) || 0;
                    const prevAvg = Number(inv.averageCost) || 0;
                    const newQty = prevQty + addQty;
                    inv.quantityOnHand = newQty;
                    inv.quantityAvailable = (Number(inv.quantityAvailable) || 0) + addQty;
                    inv.averageCost = newQty > 0 ? Math.round(((prevQty * prevAvg) + (addQty * cogs)) / newQty * 10000) / 10000 : cogs;
                    inv.lastCost = cogs;
                    inv.updatedAt = new Date();
                    await inv.save();

                    // Synthetic batch row for Ty's handoff — gives the lifecycle
                    // and expiring-batch dashboards something to trace.
                    try {
                        const batch = new InventoryBatch({
                            inventoryId: inv._id,
                            chemicalId: chemical._id,
                            productName: chemical.productName,
                            quantityReceived: addQty,
                            quantityRemaining: addQty,
                            unit: chemical.unit,
                            costPerUnit: cogs,
                            totalCost: Math.round(cogs * addQty * 100) / 100,
                            location: 'otis',
                            supplierName: 'M5 Ag (Ty handoff)',
                            purchaseOrderNumber: 'TY-HANDOFF-2026-11',
                            status: 'active',
                            receivedDate: new Date(),
                            notes: `Ty's 2026-11-06 inventory handoff — ${item.cogsSource || 'COGS per invoice'}`
                        });
                        await batch.save();
                    } catch (be) {
                        console.warn('[ty finalize] batch write failed for', chemical.productName, ':', be.message);
                    }
                }

                results.push({
                    index: idx,
                    ok: true,
                    product: chemical.productName,
                    tyQty: item.quantity,
                    unit: item.unit,
                    cogs,
                    retail,
                    adminPrice,
                    salePrice,
                    onSale: true,
                    location: 'otis',
                    createdNew
                });
            } catch (e) {
                results.push({ index: idx, ok: false, product: item.productName, reason: e.message });
            }
        }

        const okCount = results.filter(r => r.ok).length;
        const failedCount = results.filter(r => !r.ok).length;
        const createdCount = results.filter(r => r.ok && r.createdNew).length;

        // Also flip the global sale-mode ON so the storefront picks up these items immediately,
        // and record the idempotency marker so a retry can't double-apply.
        if (!dryRun) {
            try {
                await SaleSetting.findOneAndUpdate(
                    { key: 'saleMode' },
                    { key: 'saleMode', value: { active: true, label: 'End-of-year flash sale' }, updatedAt: new Date(), updatedBy: req.user._id },
                    { upsert: true }
                );
                _invalidateSaleModeCache();
                await SaleSetting.findOneAndUpdate(
                    { key: 'ty-finalize-applied' },
                    {
                        key: 'ty-finalize-applied',
                        value: {
                            at: new Date().toISOString(),
                            by: req.user.name || req.user.email || String(req.user._id),
                            appliedCount: okCount,
                            createdCount
                        },
                        updatedAt: new Date(),
                        updatedBy: req.user._id
                    },
                    { upsert: true }
                );
            } catch (e) {
                console.warn('[ty finalize] could not persist post-run state:', e.message);
            }
        }

        res.json({
            ok: failedCount === 0,
            dryRun,
            applied: okCount,
            failed: failedCount,
            createdNewProducts: createdCount,
            totals: {
                cogsBasis: results.reduce((s, r) => s + (r.ok ? (Number(r.cogs) || 0) * (Number(r.tyQty) || 0) : 0), 0),
                retailBasis: results.reduce((s, r) => s + (r.ok ? (Number(r.retail) || 0) * (Number(r.tyQty) || 0) : 0), 0),
                saleBasis: results.reduce((s, r) => s + (r.ok ? (Number(r.salePrice) || 0) * (Number(r.tyQty) || 0) : 0), 0)
            },
            results
        });
    } catch (e) {
        console.error('[ty finalize] fatal:', e);
        res.status(500).json({ error: e.message });
    }
});

// POST /api/admin/sale/ty-inventory/apply — DEPRECATED
// This was the older per-row review flow that wrote inventory to
// location='main' instead of 'otis' (Ty's warehouse), and had no
// idempotency guard. The audit flagged it as ship-stopper C-2:
// retrying the call would double-apply, and succeeding on 'main' would
// mix Ty's stock with Kyle's Haxtun stock. Redirect callers to the
// finalize endpoint, which writes to 'otis' and is idempotent.
app.post('/api/admin/sale/ty-inventory/apply', authMiddleware, adminMiddleware, (req, res) => {
    return res.status(410).json({
        error: 'This endpoint has been retired.',
        hint: 'Use POST /api/admin/sale/ty-inventory/finalize — it writes Ty\'s stock to the correct Otis warehouse location, is idempotent, and sets 3-tier pricing from COGS.',
        replacement: '/api/admin/sale/ty-inventory/finalize'
    });
});
app.post('/api/admin/sale/ty-inventory/apply__legacy_impl_disabled', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const fs = require('fs');
        const raw = fs.readFileSync(TY_INVENTORY_JSON_PATH, 'utf8');
        const ty = JSON.parse(raw);

        const results = [];
        const { rows = [] } = req.body || {};

        for (const row of rows) {
            const tyItem = ty.items[row.index];
            if (!tyItem) {
                results.push({ index: row.index, ok: false, reason: 'ty item not found by index' });
                continue;
            }
            if (row.skip) {
                results.push({ index: row.index, ok: true, skipped: true });
                continue;
            }

            try {
                let chemical = null;

                if (row.createNew) {
                    // Create a new Chemical entry from Kyle's inputs
                    const { productName, packSize, unit, retailPrice, adminPrice, costPrice } = row.createNew;
                    if (!productName || !packSize || !unit) {
                        throw new Error('createNew requires productName, packSize, unit');
                    }
                    if (!retailPrice || retailPrice <= 0) {
                        throw new Error('retailPrice is required for new product');
                    }
                    const cost = Number(costPrice) || Number(tyItem.tyPrice) || 0;
                    const admin = Number(adminPrice) || Math.round((cost + (retailPrice - cost) * 0.5) * 100) / 100;
                    chemical = new Chemical({
                        productName,
                        packSize,
                        unit,
                        costPrice: cost,
                        adminPrice: admin,
                        sellPrice: Number(retailPrice),
                        adminMarginDollars: Math.round((admin - cost) * 100) / 100,
                        marginDollars: Math.round((retailPrice - admin) * 100) / 100,
                        category: 'herbicide',
                        isActive: true,
                        availableForOrder: true,
                        status: 'approved',
                        addedBy: `Ty-import:${req.user.name}`,
                        sourceSupplier: 'M5 Ag (Ty)',
                        notes: `Added via Ty flash-sale import. Acquisition cost from Ty: $${tyItem.tyPrice}/${tyItem.unit}.`
                    });
                    await chemical.save();
                } else if (row.chemicalId) {
                    chemical = await Chemical.findById(row.chemicalId);
                    if (!chemical) throw new Error('chemicalId not found');
                    // Allow Kyle to override retail price (e.g. he wants to raise it before the sale)
                    if (row.retailPrice && Number(row.retailPrice) > 0) {
                        chemical.sellPrice = Number(row.retailPrice);
                    }
                } else {
                    throw new Error('either chemicalId or createNew must be provided');
                }

                // Set sale price — 95% floor enforced in Chemical.pre('validate')
                if (row.salePrice && Number(row.salePrice) > 0) {
                    chemical.salePrice = Number(row.salePrice);
                    chemical.onSale = true;
                    if (!chemical.saleStartedAt) chemical.saleStartedAt = new Date();
                    chemical.saleNote = chemical.saleNote || 'End-of-year flash sale (Ty inventory)';
                }
                await chemical.save();

                // Add Ty's physical quantity to inventory
                // Inventory doc is keyed by chemicalId+location. Add Ty's qty to quantityOnHand and quantityAvailable.
                const Inventory = mongoose.models.Inventory;
                if (Inventory) {
                    let inv = await Inventory.findOne({ chemicalId: chemical._id, location: 'main' });
                    if (!inv) {
                        inv = new Inventory({
                            chemicalId: chemical._id,
                            productName: chemical.productName,
                            packSize: chemical.packSize,
                            unit: chemical.unit,
                            location: 'main',
                            quantityOnHand: 0,
                            quantityReserved: 0,
                            quantityAvailable: 0,
                            averageCost: 0,
                            lastCost: 0
                        });
                    }
                    const addQty = Number(tyItem.quantity) || 0;
                    const addCost = Number(tyItem.tyPrice) || 0;
                    // Weighted-average cost
                    const prevQty = Number(inv.quantityOnHand) || 0;
                    const prevAvgCost = Number(inv.averageCost) || 0;
                    const newQty = prevQty + addQty;
                    inv.quantityOnHand = newQty;
                    inv.quantityAvailable = (Number(inv.quantityAvailable) || 0) + addQty;
                    inv.averageCost = newQty > 0 ? Math.round(((prevQty * prevAvgCost) + (addQty * addCost)) / newQty * 10000) / 10000 : addCost;
                    inv.lastCost = addCost;
                    inv.updatedAt = new Date();
                    await inv.save();
                }

                results.push({
                    index: row.index,
                    ok: true,
                    chemicalId: chemical._id,
                    productName: chemical.productName,
                    retailPrice: chemical.sellPrice,
                    salePrice: chemical.salePrice,
                    onSale: chemical.onSale,
                    quantityAdded: tyItem.quantity,
                    created: !!row.createNew
                });
            } catch (e) {
                results.push({ index: row.index, ok: false, reason: e.message });
            }
        }

        const okCount = results.filter(r => r.ok && !r.skipped).length;
        const skipped = results.filter(r => r.skipped).length;
        const failed = results.filter(r => !r.ok).length;

        res.json({ ok: failed === 0, applied: okCount, skipped, failed, results });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// ============================================================================
// PUBLIC RECIPE BUILDER — 2027 pre-order planning tool
// ============================================================================
// Customer picks crop + acres, we return a per-acre recipe with sale pricing
// and a cart-ready shopping list. Feeds /recipe-builder.html — the "savings,
// savings, savings" long-form funnel Kyle described.

// GET /api/sale/recipe-builder/crops — distinct crop list from public programs
app.get('/api/sale/recipe-builder/crops', async (req, res) => {
    try {
        const crops = await SprayProgram.distinct('crop', { isPublic: true });
        res.json({ crops: crops.filter(Boolean).sort() });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/sale/recipe-builder/programs?crop=xxx — public programs for a crop
app.get('/api/sale/recipe-builder/programs', async (req, res) => {
    try {
        const { crop } = req.query;
        const query = { isPublic: true };
        if (crop) query.crop = crop;
        const programs = await SprayProgram.find(query)
            .select('name crop tier roundNumber description passes applications disclaimer')
            .sort({ crop: 1, tier: 1, name: 1 })
            .lean();
        res.json({ programs });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// POST /api/sale/recipe-builder/calculate
// Body: { programId, acres, gallonsPerAcre? }
// Returns a shopping list with per-product quantities, sale prices (if the
// item is on sale AND sale mode is on), and totals. No auth required.
app.post('/api/sale/recipe-builder/calculate', async (req, res) => {
    try {
        const { programId, acres, gallonsPerAcre = 15 } = req.body || {};
        if (!programId) return res.status(400).json({ error: 'programId is required' });
        const acresN = Math.max(1, parseFloat(acres) || 0);
        if (!acresN) return res.status(400).json({ error: 'acres must be > 0' });

        const program = await SprayProgram.findById(programId).lean();
        if (!program) return res.status(404).json({ error: 'Program not found' });

        // Flatten all chemicals across passes[] and applications[]
        const rows = [];
        const addRow = (c, passName) => {
            const rate = Number(c.rate || c.suggestedRate) || 0;
            if (!rate || !c.chemicalId) return;
            rows.push({
                chemicalId: String(c.chemicalId),
                productName: c.productName,
                rate,
                rateUnit: c.rateUnit || 'oz/acre',
                passName: passName || c.notes || '',
                optional: !!c.optional,
                defaultOn: c.defaultOn !== false
            });
        };
        (program.passes || []).forEach(p => (p.chemicals || []).forEach(c => addRow(c, p.name || `Pass ${p.passNumber}`)));
        (program.applications || []).forEach(a => (a.chemicals || []).forEach(c => addRow(c, a.name || a.timing)));

        // Pull sale-aware pricing from Chemical
        const saleActive = await getSaleMode();
        const ids = [...new Set(rows.map(r => r.chemicalId))];
        const chems = await Chemical.find({ _id: { $in: ids } })
            .select('productName packSize unit unitsPerPack sellPrice salePrice onSale isActive availableForOrder status')
            .lean();
        const byId = new Map(chems.map(c => [String(c._id), c]));

        // Build the shopping list — combine duplicate products across passes
        const lineMap = new Map(); // chemicalId → { line }
        for (const row of rows) {
            if (!row.defaultOn) continue;
            const c = byId.get(row.chemicalId);
            if (!c || !c.isActive) continue;

            // Convert rate to total volume for this acreage
            // Simple model: rate is per acre in rateUnit. Total = rate × acres.
            // This matches how the existing calculator math is used elsewhere.
            const totalNeeded = row.rate * acresN;
            // Convert to packages — unitsPerPack holds the gal/lb per package
            const unitsPerPack = Number(c.unitsPerPack) || 1;
            // Rate unit heuristic: 'oz/acre' → divide by 128 to get gallons
            let totalInUnit = totalNeeded;
            if (/oz/i.test(row.rateUnit) && /gal/i.test(c.unit || '')) {
                totalInUnit = totalNeeded / 128;
            } else if (/pt/i.test(row.rateUnit) && /gal/i.test(c.unit || '')) {
                totalInUnit = totalNeeded / 8;
            } else if (/qt/i.test(row.rateUnit) && /gal/i.test(c.unit || '')) {
                totalInUnit = totalNeeded / 4;
            }
            const packages = Math.ceil(totalInUnit / unitsPerPack);

            // Pricing
            const retail = Number(c.sellPrice) || 0;
            const salePx = saleActive && c.onSale && Number(c.salePrice) > 0 ? Number(c.salePrice) : null;
            const activePrice = salePx || retail;
            const lineTotal = Math.round(packages * activePrice * 100) / 100;
            const lineSavings = salePx ? Math.round(packages * (retail - salePx) * 100) / 100 : 0;

            // Merge if the same product appears in multiple passes
            if (lineMap.has(row.chemicalId)) {
                const prev = lineMap.get(row.chemicalId);
                prev.packages += packages;
                prev.totalInUnit += totalInUnit;
                prev.lineTotal = Math.round(prev.packages * activePrice * 100) / 100;
                prev.savings = salePx ? Math.round(prev.packages * (retail - salePx) * 100) / 100 : 0;
                prev.passes.push(row.passName);
            } else {
                lineMap.set(row.chemicalId, {
                    chemicalId: row.chemicalId,
                    productName: c.productName,
                    packSize: c.packSize,
                    unit: c.unit,
                    unitsPerPack,
                    rate: row.rate,
                    rateUnit: row.rateUnit,
                    totalInUnit: Math.round(totalInUnit * 100) / 100,
                    packages,
                    retailPrice: retail,
                    salePrice: salePx,
                    activePrice,
                    onSale: !!salePx,
                    lineTotal,
                    savings: lineSavings,
                    passes: [row.passName]
                });
            }
        }

        const lines = Array.from(lineMap.values()).sort((a, b) => a.productName.localeCompare(b.productName));
        const totalRetail = lines.reduce((s, l) => s + l.packages * l.retailPrice, 0);
        const totalSale = lines.reduce((s, l) => s + l.lineTotal, 0);
        const totalSavings = Math.round((totalRetail - totalSale) * 100) / 100;

        res.json({
            programId,
            programName: program.name,
            crop: program.crop,
            tier: program.tier,
            acres: acresN,
            saleActive,
            lines,
            totals: {
                retailTotal: Math.round(totalRetail * 100) / 100,
                saleTotal: Math.round(totalSale * 100) / 100,
                savings: totalSavings,
                costPerAcre: Math.round((totalSale / acresN) * 100) / 100
            },
            disclaimer: program.disclaimer
        });
    } catch (e) {
        console.error('[recipe-builder calculate]', e);
        res.status(500).json({ error: e.message });
    }
});

// ============================================================================
// EMAIL CAMPAIGNS — sale blasts, announcements, newsletter-style sends
// ============================================================================
// Admin composes a message, picks an audience (customers / distributors /
// all / explicit list), optionally auto-appends the current sale inventory
// table, and fires. Delivery goes through the same createEmailTransporter()
// used by every other send on the site, so SendGrid is the default transport,
// test mode is honored, and every per-recipient delivery is written to the
// EmailLog audit trail. The EmailCampaign row carries the single source of
// truth for the blast: subject, body, audience, counts, status.

// Helper: resolve an audience spec to a de-duped list of {email, name}
async function _resolveAudience(audience = {}) {
    const recipients = new Map(); // email → {email, name}

    // 1) Role-based pull from User collection
    if (Array.isArray(audience.roles) && audience.roles.length) {
        const query = { role: { $in: audience.roles }, email: { $exists: true, $ne: null, $ne: '' } };
        if (!audience.includeArchived) query.isActive = { $ne: false };
        // Honor opt-out flags if present
        query.$or = [{ emailOptOut: { $ne: true } }, { emailOptOut: { $exists: false } }];
        const users = await User.find(query).select('email name firstName lastName').lean();
        for (const u of users) {
            const email = (u.email || '').trim().toLowerCase();
            if (!email) continue;
            if (!recipients.has(email)) {
                recipients.set(email, { email, name: u.name || [u.firstName, u.lastName].filter(Boolean).join(' ') || '' });
            }
        }
    }

    // 2) Explicit user IDs
    if (Array.isArray(audience.userIds) && audience.userIds.length) {
        const users = await User.find({ _id: { $in: audience.userIds }, email: { $exists: true, $ne: null, $ne: '' } })
            .select('email name firstName lastName').lean();
        for (const u of users) {
            const email = (u.email || '').trim().toLowerCase();
            if (!email) continue;
            if (!recipients.has(email)) {
                recipients.set(email, { email, name: u.name || [u.firstName, u.lastName].filter(Boolean).join(' ') || '' });
            }
        }
    }

    // 3) Extra raw emails — admin-pasted addresses not in the User table
    if (Array.isArray(audience.extraEmails)) {
        for (const raw of audience.extraEmails) {
            const email = String(raw || '').trim().toLowerCase();
            if (!email || !email.includes('@')) continue;
            if (!recipients.has(email)) recipients.set(email, { email, name: '' });
        }
    }

    return Array.from(recipients.values());
}

// Helper: build the sale snapshot HTML table that gets appended to blasts
async function _buildSaleHtmlSnapshot() {
    const items = await Chemical.find({
        onSale: true, isActive: true, availableForOrder: true, status: 'approved'
    }).select('productName packSize unit sellPrice salePrice manufacturer').lean();

    if (!items.length) return { html: '', text: '', items: [] };

    const rows = items.map(i => {
        const retail = Number(i.sellPrice) || 0;
        const sale = Number(i.salePrice) || 0;
        const savings = Math.max(0, retail - sale);
        return { productName: i.productName, packSize: i.packSize, unit: i.unit, manufacturer: i.manufacturer, retailPrice: retail, salePrice: sale, savings };
    });

    const htmlRows = rows.map(r => `
        <tr>
            <td style="padding:10px 12px;border-bottom:1px solid #e5e7eb;">
                <strong>${_escapeHtml(r.productName)}</strong>
                ${r.manufacturer ? `<br><span style="color:#6b7280;font-size:13px;">${_escapeHtml(r.manufacturer)}</span>` : ''}
                <br><span style="color:#6b7280;font-size:13px;">${_escapeHtml(r.packSize)} ${_escapeHtml(r.unit || '')}</span>
            </td>
            <td style="padding:10px 12px;border-bottom:1px solid #e5e7eb;text-align:right;color:#9ca3af;text-decoration:line-through;">$${r.retailPrice.toFixed(2)}</td>
            <td style="padding:10px 12px;border-bottom:1px solid #e5e7eb;text-align:right;color:#059669;font-weight:700;font-size:16px;">$${r.salePrice.toFixed(2)}</td>
            <td style="padding:10px 12px;border-bottom:1px solid #e5e7eb;text-align:right;color:#059669;">You save $${r.savings.toFixed(2)}</td>
        </tr>
    `).join('');

    const html = `
        <h3 style="margin:24px 0 12px;font-size:18px;color:#111827;">Current Sale Inventory</h3>
        <table style="width:100%;border-collapse:collapse;border:1px solid #e5e7eb;border-radius:6px;overflow:hidden;">
            <thead><tr style="background:#f9fafb;">
                <th style="padding:10px 12px;text-align:left;font-size:13px;color:#374151;">Product</th>
                <th style="padding:10px 12px;text-align:right;font-size:13px;color:#374151;">Retail</th>
                <th style="padding:10px 12px;text-align:right;font-size:13px;color:#374151;">Sale</th>
                <th style="padding:10px 12px;text-align:right;font-size:13px;color:#374151;">Savings</th>
            </tr></thead>
            <tbody>${htmlRows}</tbody>
        </table>
    `;

    const text = rows.map(r => `${r.productName} (${r.packSize} ${r.unit || ''}) — Retail $${r.retailPrice.toFixed(2)} → Sale $${r.salePrice.toFixed(2)} (save $${r.savings.toFixed(2)})`).join('\n');

    return { html, text, items: rows };
}

function _escapeHtml(s) {
    return String(s || '')
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// POST /api/admin/campaigns/preview-recipients — how many would we send to?
app.post('/api/admin/campaigns/preview-recipients', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const recipients = await _resolveAudience(req.body?.audience || {});
        res.json({ count: recipients.length, sample: recipients.slice(0, 10) });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// POST /api/admin/campaigns/send — compose and send a blast
// Body: {
//   name, subject, bodyHtml, [bodyText], audience: {roles, userIds, extraEmails, includeArchived},
//   appendSaleInventory: boolean, ctaUrl: string, ctaLabel: string
// }
app.post('/api/admin/campaigns/send', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { name, subject, bodyHtml, bodyText, audience, appendSaleInventory, ctaUrl, ctaLabel } = req.body || {};
        if (!subject) return res.status(400).json({ error: 'subject is required' });
        if (!bodyHtml) return res.status(400).json({ error: 'bodyHtml is required' });

        const recipients = await _resolveAudience(audience || {});
        if (!recipients.length) {
            return res.status(400).json({ error: 'No recipients matched the audience filter. Refusing to send.' });
        }

        // Build sale snapshot if requested
        let saleSnapshot = [];
        let saleHtml = '';
        if (appendSaleInventory) {
            const snap = await _buildSaleHtmlSnapshot();
            saleSnapshot = snap.items;
            saleHtml = snap.html;
        }

        const siteUrl = process.env.FRONTEND_URL || 'https://acreprofit.com';
        const saleUrl = ctaUrl || `${siteUrl}/sale.html`;
        const label = ctaLabel || 'Browse Sale Inventory';
        const ctaButton = `
            <div style="margin:28px 0;text-align:center;">
                <a href="${_escapeHtml(saleUrl)}" style="display:inline-block;background:#059669;color:#fff;padding:14px 28px;border-radius:6px;text-decoration:none;font-weight:600;font-size:16px;">${_escapeHtml(label)} →</a>
            </div>
        `;

        const fullHtml = `
            <div style="font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;max-width:640px;margin:0 auto;padding:24px;color:#111827;">
                ${bodyHtml}
                ${saleHtml}
                ${ctaButton}
                <hr style="margin:32px 0;border:none;border-top:1px solid #e5e7eb;">
                <p style="font-size:12px;color:#6b7280;line-height:1.5;">
                    You're receiving this because you're a customer of AcreProfit LLC.
                    Questions? Reply to this email or call your sales rep.
                </p>
            </div>
        `;

        // Create the campaign record up front so we have an audit trail even if send partially fails
        const campaign = await EmailCampaign.create({
            name: name || subject,
            subject,
            bodyHtml: fullHtml,
            bodyText: bodyText || '',
            audience: audience || {},
            saleSnapshot,
            stats: { totalRecipients: recipients.length, sent: 0, failed: 0 },
            status: 'sending',
            sentBy: req.user._id,
            sentByName: req.user.name,
            sentAt: new Date(),
            createdAt: new Date(),
            updatedAt: new Date()
        });

        const transporter = createEmailTransporter();
        if (!transporter) {
            campaign.status = 'failed';
            await campaign.save();
            return res.status(500).json({ error: 'No email transport configured (SENDGRID_API_KEY, SMTP, or Gmail).' });
        }

        const from = process.env.FROM_EMAIL || 'no-reply@acreprofit.com';
        let sent = 0, failed = 0;
        // Send one-by-one so SendGrid keeps per-recipient tracking + the EmailLog
        // transactional audit works (the transporter wraps each sendMail into
        // its own EmailLog row).
        for (const r of recipients) {
            try {
                await transporter.sendMail({
                    from,
                    to: r.email,
                    subject,
                    html: fullHtml,
                    text: bodyText || undefined
                });
                sent++;
            } catch (e) {
                failed++;
                console.error(`[Campaign ${campaign._id}] send failed to ${r.email}:`, e.message);
            }
        }

        campaign.stats.sent = sent;
        campaign.stats.failed = failed;
        campaign.status = failed === recipients.length ? 'failed' : 'sent';
        campaign.updatedAt = new Date();
        await campaign.save();

        res.json({
            ok: true,
            campaignId: campaign._id,
            totalRecipients: recipients.length,
            sent,
            failed,
            status: campaign.status
        });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/admin/campaigns — list past campaigns
app.get('/api/admin/campaigns', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const limit = Math.min(Number(req.query.limit) || 25, 100);
        const campaigns = await EmailCampaign.find({})
            .sort({ sentAt: -1, createdAt: -1 })
            .limit(limit)
            .select('-bodyHtml -saleSnapshot')  // keep list payload small
            .lean();
        res.json({ campaigns });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// GET /api/admin/campaigns/:id — full campaign including rendered body + snapshot
app.get('/api/admin/campaigns/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const campaign = await EmailCampaign.findById(req.params.id).lean();
        if (!campaign) return res.status(404).json({ error: 'Campaign not found' });
        res.json({ campaign });
    } catch (e) {
        res.status(500).json({ error: e.message });
    }
});

// Bulk import chemicals (admin only)
app.post('/api/chemicals/bulk', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { chemicals, sourceSupplier, priceVersion, adminMargin = 10, retailMargin = 15 } = req.body;

        if (!Array.isArray(chemicals)) {
            return res.status(400).json({ error: 'chemicals must be an array' });
        }

        const results = [];
        const version = priceVersion || new Date().toISOString().slice(0, 10);

        for (const chem of chemicals) {
            // Calculate 3-tier pricing
            const costPrice = chem.costPrice || 0;
            const adminPrice = chem.adminPrice || costPrice * (1 + adminMargin / 100);
            const sellPrice = chem.sellPrice && chem.sellPrice !== costPrice
                ? chem.sellPrice
                : adminPrice * (1 + retailMargin / 100);

            let existing = await Chemical.findOne({
                productName: chem.productName,
                sourceSupplier: sourceSupplier || chem.sourceSupplier,
                packSize: chem.packSize
            });

            if (existing) {
                // Always update if costPrice changed OR if adminPrice is missing
                const needsUpdate = existing.costPrice !== costPrice ||
                                   !existing.adminPrice ||
                                   existing.adminPrice === 0;

                if (needsUpdate) {
                    await ChemicalPriceHistory.create({
                        chemicalId: existing._id,
                        productName: existing.productName,
                        sourceSupplier: existing.sourceSupplier,
                        packSize: existing.packSize,
                        unit: existing.unit,
                        costPrice: costPrice,
                        sellPrice: sellPrice,
                        priceVersion: version,
                        changedBy: req.user._id
                    });

                    existing.costPrice = costPrice;
                    existing.adminPrice = adminPrice;
                    existing.sellPrice = sellPrice;
                    existing.priceDate = new Date();
                    existing.priceVersion = version;
                    existing.updatedAt = new Date();
                    await existing.save();

                    results.push({ action: 'updated', chemical: existing });
                } else {
                    results.push({ action: 'unchanged', chemical: existing });
                }
            } else {
                const newChemical = new Chemical({
                    productName: chem.productName,
                    sourceSupplier: sourceSupplier || chem.sourceSupplier,
                    packSize: chem.packSize,
                    unit: chem.unit,
                    unitsPerPack: chem.unitsPerPack,
                    costPrice: costPrice,
                    adminPrice: adminPrice,
                    sellPrice: sellPrice,
                    category: chem.category || 'herbicide',
                    priceVersion: version,
                    equivalentProduct: chem.equivalentProduct,
                    notes: chem.notes,
                    createdBy: req.user._id
                });

                await newChemical.save();

                await ChemicalPriceHistory.create({
                    chemicalId: newChemical._id,
                    productName: newChemical.productName,
                    sourceSupplier: newChemical.sourceSupplier,
                    packSize: newChemical.packSize,
                    unit: newChemical.unit,
                    costPrice: newChemical.costPrice,
                    sellPrice: newChemical.sellPrice,
                    priceVersion: version,
                    changedBy: req.user._id
                });

                results.push({ action: 'created', chemical: newChemical });
            }
        }

        const summary = {
            total: results.length,
            created: results.filter(r => r.action === 'created').length,
            updated: results.filter(r => r.action === 'updated').length,
            unchanged: results.filter(r => r.action === 'unchanged').length
        };

        res.json({ summary, results });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete chemical (admin only)
app.delete('/api/chemicals/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Guard: must be archived (isActive=false) before hard delete. This
        // enforces the archive->delete two-step from the admin UI, so a single
        // misclick on a live product can't nuke it. Admin archives first,
        // confirms the product is actually dead, THEN hard-deletes.
        const existing = await Chemical.findById(req.params.id);
        if (!existing) {
            return res.status(404).json({ error: 'Chemical not found' });
        }
        if (existing.isActive !== false) {
            return res.status(400).json({
                error: 'Product must be archived before it can be deleted. Archive it first (isActive=false), then retry the delete.'
            });
        }
        await Chemical.findByIdAndDelete(req.params.id);
        res.json({ message: 'Chemical deleted', chemical: existing });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Archive (soft-delete) a product - hides it from customer views but keeps all
// order/invoice/inventory references intact. Reversible via /unarchive.
app.post('/api/chemicals/:id/archive', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const chemical = await Chemical.findById(req.params.id);
        if (!chemical) return res.status(404).json({ error: 'Chemical not found' });
        chemical.isActive = false;
        chemical.updatedAt = new Date();
        await chemical.save();
        res.json({ message: 'Chemical archived', chemical });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

app.post('/api/chemicals/:id/unarchive', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const chemical = await Chemical.findById(req.params.id);
        if (!chemical) return res.status(404).json({ error: 'Chemical not found' });
        chemical.isActive = true;
        chemical.updatedAt = new Date();
        await chemical.save();
        res.json({ message: 'Chemical unarchived', chemical });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Diagnostic: find every Chemical doc matching a productName and return the
// signals Kyle needs to decide which one is real vs duplicate. Case-insensitive
// substring match by default. Non-cancelled/non-draft order count per doc.
// Aggregate inventory across all locations per doc.
app.get('/api/admin/chemicals/duplicates-audit', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { productName } = req.query;
        if (!productName) {
            return res.status(400).json({ error: 'productName query parameter is required' });
        }

        const chemicals = await Chemical.find({
            productName: { $regex: productName, $options: 'i' }
        })
            .sort({ productName: 1, packSize: 1 })
            .lean();

        if (chemicals.length === 0) {
            return res.json({ query: productName, count: 0, matches: [] });
        }

        // Aggregate inventory totals per chemicalId across every location
        const chemIds = chemicals.map(c => c._id);
        const invAgg = await Inventory.aggregate([
            { $match: { chemicalId: { $in: chemIds } } },
            { $group: {
                _id: '$chemicalId',
                quantityOnHand: { $sum: { $ifNull: ['$quantityOnHand', 0] } },
                quantityReserved: { $sum: { $ifNull: ['$quantityReserved', 0] } },
                locationCount: { $sum: 1 }
            }}
        ]);
        const invMap = {};
        invAgg.forEach(r => { invMap[r._id.toString()] = r; });

        // Order count - orders that actually matter (not draft/cancelled)
        const matches = [];
        for (const chem of chemicals) {
            const inv = invMap[chem._id.toString()] || { quantityOnHand: 0, quantityReserved: 0, locationCount: 0 };
            const orderCount = await ChemicalOrder.countDocuments({
                'items.chemicalId': chem._id,
                status: { $nin: ['cancelled', 'draft'] }
            });
            // Also check if any SprayProgram references this chemicalId (so Kyle
            // knows the one linked to the milo program, etc.)
            const programRefCount = await SprayProgram.countDocuments({
                'applications.chemicals.chemicalId': chem._id
            });

            matches.push({
                _id: chem._id,
                productName: chem.productName,
                packSize: chem.packSize,
                unit: chem.unit,
                sourceSupplier: chem.sourceSupplier,
                isActive: chem.isActive !== false,
                isRestrictedUse: chem.isRestrictedUse === true,
                costPrice: serializeMoney(chem.costPrice || 0),
                sellPrice: serializeMoney(chem.sellPrice || 0),
                priceDate: chem.priceDate || null,
                quantityOnHand: inv.quantityOnHand,
                quantityReserved: inv.quantityReserved,
                inventoryLocations: inv.locationCount,
                orderCount,
                programRefCount,
                // Human-readable verdict hint
                recommendation: (inv.quantityOnHand > 0 || orderCount > 0 || programRefCount > 0)
                    ? 'KEEP - has inventory, orders, or program linkage'
                    : 'SAFE TO ARCHIVE - no inventory, no orders, no program refs'
            });
        }

        // Sort: active+linked first, dead rows last
        matches.sort((a, b) => {
            const score = m => (m.isActive ? 1 : 0) * 8 + (m.quantityOnHand > 0 ? 4 : 0) + (m.orderCount > 0 ? 2 : 0) + (m.programRefCount > 0 ? 1 : 0);
            return score(b) - score(a);
        });

        res.json({ query: productName, count: matches.length, matches });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ============ CHEMICAL QUOTE / PRICE COMPARISON API ROUTES ============

// Get all quotes with optional filters
app.get('/api/quotes', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { productName, supplier, isActive, sortBy } = req.query;
        const filter = {};

        if (productName) {
            filter.productName = { $regex: productName, $options: 'i' };
        }
        if (supplier) {
            filter.supplier = { $regex: supplier, $options: 'i' };
        }
        if (isActive !== undefined) {
            filter.isActive = isActive === 'true';
        }

        let sort = { quoteDate: -1 }; // Default: newest first
        if (sortBy === 'price') sort = { pricePerUnit: 1 };
        if (sortBy === 'product') sort = { productName: 1 };
        if (sortBy === 'supplier') sort = { supplier: 1 };

        const quotes = await ChemicalQuote.find(filter).sort(sort);
        res.json(quotes);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get unique product names for dropdown
app.get('/api/quotes/products', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const products = await ChemicalQuote.distinct('productName');
        res.json(products.sort());
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get unique suppliers for dropdown
app.get('/api/quotes/suppliers', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const suppliers = await ChemicalQuote.distinct('supplier');
        res.json(suppliers.sort());
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Compare prices for a specific product across all suppliers
app.get('/api/quotes/compare/:productName', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const productName = decodeURIComponent(req.params.productName);

        // Get all active quotes for this product
        const quotes = await ChemicalQuote.find({
            productName: { $regex: `^${productName}$`, $options: 'i' },
            isActive: true
        }).sort({ pricePerUnit: 1 });

        if (quotes.length === 0) {
            return res.json({
                productName,
                quotes: [],
                bestDeal: null,
                comparison: null
            });
        }

        const bestDeal = quotes[0]; // Lowest price
        const highestPrice = quotes[quotes.length - 1];

        const comparison = {
            lowestPrice: bestDeal.pricePerUnit,
            highestPrice: highestPrice.pricePerUnit,
            priceDifference: Math.round((highestPrice.pricePerUnit - bestDeal.pricePerUnit) * 100) / 100,
            savingsPercent: Math.round(((highestPrice.pricePerUnit - bestDeal.pricePerUnit) / highestPrice.pricePerUnit) * 100 * 10) / 10,
            totalQuotes: quotes.length
        };

        res.json({
            productName,
            quotes,
            bestDeal,
            comparison
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get best deals across all products (lowest price per product)
app.get('/api/quotes/best-deals', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Aggregate to find best price for each product
        const bestDeals = await ChemicalQuote.aggregate([
            { $match: { isActive: true } },
            { $sort: { pricePerUnit: 1 } },
            {
                $group: {
                    _id: '$productName',
                    bestQuote: { $first: '$$ROOT' },
                    allPrices: { $push: { supplier: '$supplier', price: '$pricePerUnit', packSize: '$packSize' } },
                    count: { $sum: 1 }
                }
            },
            { $sort: { '_id': 1 } }
        ]);

        // Format results
        const results = bestDeals.map(item => ({
            productName: item._id,
            bestPrice: item.bestQuote.pricePerUnit,
            bestSupplier: item.bestQuote.supplier,
            packSize: item.bestQuote.packSize,
            unit: item.bestQuote.unit,
            quoteDate: item.bestQuote.quoteDate,
            notes: item.bestQuote.notes,
            alternativeCount: item.count - 1,
            alternatives: item.allPrices.slice(1) // Other options
        }));

        res.json(results);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Create a new quote
app.post('/api/quotes', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const quote = new ChemicalQuote({
            ...req.body,
            createdBy: req.user._id
        });

        // Calculate pack price if units provided
        if (quote.pricePerUnit && quote.unitsPerPack) {
            quote.packPrice = Number(new Decimal(quote.pricePerUnit).times(quote.unitsPerPack).toFixed(2));
        }

        await quote.save();
        res.status(201).json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Bulk import quotes (for entering multiple quotes at once)
app.post('/api/quotes/bulk', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { quotes } = req.body;
        if (!Array.isArray(quotes) || quotes.length === 0) {
            return res.status(400).json({ error: 'Quotes array is required' });
        }

        const results = {
            created: [],
            errors: []
        };

        for (const quoteData of quotes) {
            try {
                const quote = new ChemicalQuote({
                    ...quoteData,
                    createdBy: req.user._id
                });

                // Calculate pack price if units provided
                if (quote.pricePerUnit && quote.unitsPerPack) {
                    quote.packPrice = Number(new Decimal(quote.pricePerUnit).times(quote.unitsPerPack).toFixed(2));
                }

                await quote.save();
                results.created.push(quote);
            } catch (err) {
                results.errors.push({
                    data: quoteData,
                    error: err.message
                });
            }
        }

        res.status(201).json({
            message: `Created ${results.created.length} quotes, ${results.errors.length} errors`,
            ...results
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update a quote
app.put('/api/quotes/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const quote = await ChemicalQuote.findByIdAndUpdate(
            req.params.id,
            { ...req.body, updatedAt: new Date() },
            { new: true, runValidators: true }
        );

        if (!quote) {
            return res.status(404).json({ error: 'Quote not found' });
        }

        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete a quote
app.delete('/api/quotes/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const quote = await ChemicalQuote.findByIdAndDelete(req.params.id);
        if (!quote) {
            return res.status(404).json({ error: 'Quote not found' });
        }
        res.json({ message: 'Quote deleted', quote });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Mark quote as purchased
app.put('/api/quotes/:id/purchased', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { purchaseOrderId } = req.body;
        const quote = await ChemicalQuote.findByIdAndUpdate(
            req.params.id,
            {
                isPurchased: true,
                purchaseDate: new Date(),
                purchaseOrderId,
                updatedAt: new Date()
            },
            { new: true }
        );

        if (!quote) {
            return res.status(404).json({ error: 'Quote not found' });
        }

        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Deactivate old quotes (utility endpoint)
app.put('/api/quotes/deactivate-expired', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const result = await ChemicalQuote.updateMany(
            {
                expirationDate: { $lt: new Date() },
                isActive: true
            },
            {
                isActive: false,
                updatedAt: new Date()
            }
        );

        res.json({
            message: `Deactivated ${result.modifiedCount} expired quotes`
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ============ COMPLIANCE API ROUTES ============

// Get all RUP (Restricted Use Pesticide) products
app.get('/api/compliance/rup-products', authMiddleware, async (req, res) => {
    try {
        const rupProducts = await Chemical.find({ isRestrictedUse: true, isActive: true })
            .select('productName epaRegistrationNumber signalWord requiredCertifications category')
            .sort({ productName: 1 });
        res.json(rupProducts);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get products requiring special certifications
app.get('/api/compliance/products-by-certification/:certType', authMiddleware, async (req, res) => {
    try {
        const products = await Chemical.find({
            requiredCertifications: req.params.certType,
            isActive: true
        }).sort({ productName: 1 });
        res.json(products);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Check if user can purchase RUP products
app.get('/api/compliance/check-rup-eligibility/:userId', authMiddleware, async (req, res) => {
    try {
        const user = await User.findById(req.params.userId);
        if (!user) {
            return res.status(404).json({ error: 'User not found' });
        }

        const eligibility = {
            canPurchaseRUP: false,
            hasPrivateLicense: false,
            hasCommercialLicense: false,
            hasParaquatCert: false,
            hasDicambaCert: false,
            issues: []
        };

        const now = new Date();
        const currentYear = now.getFullYear();

        // Check private applicator license
        if (user.privateApplicatorLicense?.hasLicense) {
            if (user.privateApplicatorLicense.verificationStatus === 'verified') {
                if (user.privateApplicatorLicense.expirationDate > now) {
                    eligibility.hasPrivateLicense = true;
                } else {
                    eligibility.issues.push('Private applicator license is expired');
                }
            } else {
                eligibility.issues.push('Private applicator license pending verification');
            }
        }

        // Check commercial applicator license
        if (user.commercialApplicatorLicense?.hasLicense) {
            if (user.commercialApplicatorLicense.verificationStatus === 'verified') {
                if (user.commercialApplicatorLicense.expirationDate > now) {
                    eligibility.hasCommercialLicense = true;
                } else {
                    eligibility.issues.push('Commercial applicator license is expired');
                }
            } else {
                eligibility.issues.push('Commercial applicator license pending verification');
            }
        }

        // Check Paraquat certification (valid for 3 years)
        if (user.paraquatCertification?.completed) {
            if (user.paraquatCertification.expirationDate > now) {
                eligibility.hasParaquatCert = true;
            } else {
                eligibility.issues.push('Paraquat certification has expired');
            }
        }

        // Check Dicamba certification (must be current year)
        if (user.dicambaCertification?.completed) {
            if (user.dicambaCertification.trainingYear === currentYear) {
                eligibility.hasDicambaCert = true;
            } else {
                eligibility.issues.push(`Dicamba training is from ${user.dicambaCertification.trainingYear}, needs ${currentYear} training`);
            }
        }

        // User can purchase RUP if they have either a valid private or commercial license
        eligibility.canPurchaseRUP = eligibility.hasPrivateLicense || eligibility.hasCommercialLicense;

        res.json(eligibility);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Update user compliance/license info (admin or user themselves)
app.put('/api/compliance/user/:userId/license', authMiddleware, async (req, res) => {
    try {
        const { userId } = req.params;
        const updateData = req.body;

        // Only admin/distributor or the user themselves can update
        if (!isAdminLevel(req.user) && req.user._id.toString() !== userId) {
            return res.status(403).json({ error: 'Not authorized' });
        }

        const user = await User.findById(userId);
        if (!user) {
            return res.status(404).json({ error: 'User not found' });
        }

        // Update license fields
        if (updateData.privateApplicatorLicense) {
            user.privateApplicatorLicense = { ...user.privateApplicatorLicense?.toObject(), ...updateData.privateApplicatorLicense };
            if (isAdminLevel(req.user)) {
                user.privateApplicatorLicense.verifiedBy = req.user._id;
                user.privateApplicatorLicense.verifiedAt = new Date();
            }
        }

        if (updateData.commercialApplicatorLicense) {
            user.commercialApplicatorLicense = { ...user.commercialApplicatorLicense?.toObject(), ...updateData.commercialApplicatorLicense };
            if (isAdminLevel(req.user)) {
                user.commercialApplicatorLicense.verifiedBy = req.user._id;
                user.commercialApplicatorLicense.verifiedAt = new Date();
            }
        }

        if (updateData.paraquatCertification) {
            user.paraquatCertification = { ...user.paraquatCertification?.toObject(), ...updateData.paraquatCertification };
            if (isAdminLevel(req.user)) {
                user.paraquatCertification.verifiedBy = req.user._id;
                user.paraquatCertification.verifiedAt = new Date();
            }
        }

        if (updateData.dicambaCertification) {
            user.dicambaCertification = { ...user.dicambaCertification?.toObject(), ...updateData.dicambaCertification };
            if (isAdminLevel(req.user)) {
                user.dicambaCertification.verifiedBy = req.user._id;
                user.dicambaCertification.verifiedAt = new Date();
            }
        }

        // Recalculate RUP eligibility
        const now = new Date();
        user.canPurchaseRUP = (
            (user.privateApplicatorLicense?.verificationStatus === 'verified' && user.privateApplicatorLicense?.expirationDate > now) ||
            (user.commercialApplicatorLicense?.verificationStatus === 'verified' && user.commercialApplicatorLicense?.expirationDate > now)
        );

        await user.save();
        res.json({ message: 'Compliance info updated', user });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Verify user license (admin only)
app.post('/api/compliance/verify-license/:userId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { userId } = req.params;
        const { licenseType, status, notes } = req.body;

        const user = await User.findById(userId);
        if (!user) {
            return res.status(404).json({ error: 'User not found' });
        }

        if (licenseType === 'private' && user.privateApplicatorLicense) {
            user.privateApplicatorLicense.verificationStatus = status;
            user.privateApplicatorLicense.verifiedBy = req.user._id;
            user.privateApplicatorLicense.verifiedAt = new Date();
        } else if (licenseType === 'commercial' && user.commercialApplicatorLicense) {
            user.commercialApplicatorLicense.verificationStatus = status;
            user.commercialApplicatorLicense.verifiedBy = req.user._id;
            user.commercialApplicatorLicense.verifiedAt = new Date();
        }

        if (notes) {
            user.rupEligibilityNotes = notes;
        }

        // Recalculate RUP eligibility
        const now = new Date();
        user.canPurchaseRUP = (
            (user.privateApplicatorLicense?.verificationStatus === 'verified' && user.privateApplicatorLicense?.expirationDate > now) ||
            (user.commercialApplicatorLicense?.verificationStatus === 'verified' && user.commercialApplicatorLicense?.expirationDate > now)
        );

        await user.save();
        res.json({ message: 'License verified', user });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Create RUP Sale Record (called during checkout for RUP products)
app.post('/api/compliance/rup-sale-record', authMiddleware, async (req, res) => {
    try {
        const recordData = req.body;

        // Get user compliance info
        const user = await User.findById(recordData.purchaserId);
        if (!user) {
            return res.status(404).json({ error: 'User not found' });
        }

        // Verify user can purchase RUP
        if (!user.canPurchaseRUP) {
            return res.status(403).json({ error: 'User is not eligible to purchase Restricted Use Pesticides' });
        }

        // Get chemical info
        const chemical = await Chemical.findById(recordData.chemicalId);

        // Build the record
        const record = new RupSaleRecord({
            ...recordData,
            sellerId: req.user._id,
            sellerName: req.user.name,
            purchaserName: user.name,
            purchaserAddress: {
                street: user.farm?.address || '',
                city: '',
                state: user.farm?.state || '',
                zip: user.farm?.zip || ''
            },
            purchaserPhone: user.phone,
            purchaserEmail: user.email,
            applicatorLicenseType: user.privateApplicatorLicense?.hasLicense ? 'private' : 'commercial',
            applicatorLicenseNumber: user.privateApplicatorLicense?.licenseNumber || user.commercialApplicatorLicense?.licenseNumber,
            applicatorLicenseState: user.privateApplicatorLicense?.state || user.commercialApplicatorLicense?.state,
            applicatorLicenseExpiration: user.privateApplicatorLicense?.expirationDate || user.commercialApplicatorLicense?.expirationDate,
            licenseVerificationMethod: 'document_on_file',
            licenseVerifiedBy: user.privateApplicatorLicense?.verifiedBy || user.commercialApplicatorLicense?.verifiedBy,
            licenseVerifiedAt: user.privateApplicatorLicense?.verifiedAt || user.commercialApplicatorLicense?.verifiedAt,
            epaRegistrationNumber: chemical?.epaRegistrationNumber || recordData.epaRegistrationNumber,
            signalWord: chemical?.signalWord,
            paraquatCertRequired: chemical?.requiredCertifications?.includes('paraquat_training'),
            paraquatCertVerified: user.paraquatCertification?.completed,
            paraquatCertNumber: user.paraquatCertification?.certificateNumber,
            paraquatCertDate: user.paraquatCertification?.completionDate,
            dicambaCertRequired: chemical?.requiredCertifications?.includes('dicamba_training'),
            dicambaCertVerified: user.dicambaCertification?.completed,
            dicambaCertYear: user.dicambaCertification?.trainingYear,
            createdBy: req.user._id
        });

        await record.save();
        res.status(201).json({ message: 'RUP sale record created', record });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get RUP Sale Records (admin - for compliance reporting)
app.get('/api/compliance/rup-sale-records', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { startDate, endDate, productName, purchaserId, limit = 100 } = req.query;

        const query = {};
        if (startDate || endDate) {
            query.saleDate = {};
            if (startDate) query.saleDate.$gte = new Date(startDate);
            if (endDate) query.saleDate.$lte = new Date(endDate);
        }
        if (productName) query.productName = new RegExp(productName, 'i');
        if (purchaserId) query.purchaserId = purchaserId;

        const records = await RupSaleRecord.find(query)
            .populate('purchaserId', 'name email')
            .populate('sellerId', 'name')
            .sort({ saleDate: -1 })
            .limit(parseInt(limit));

        res.json(records);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get compliance summary/dashboard (admin)
app.get('/api/compliance/dashboard', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const now = new Date();
        const currentYear = now.getFullYear();
        const thirtyDaysAgo = new Date(now - 30 * 24 * 60 * 60 * 1000);

        // Count RUP products
        const rupProductCount = await Chemical.countDocuments({ isRestrictedUse: true, isActive: true });

        // Count users with valid licenses
        const usersWithPrivateLicense = await User.countDocuments({
            'privateApplicatorLicense.verificationStatus': 'verified',
            'privateApplicatorLicense.expirationDate': { $gt: now }
        });

        const usersWithCommercialLicense = await User.countDocuments({
            'commercialApplicatorLicense.verificationStatus': 'verified',
            'commercialApplicatorLicense.expirationDate': { $gt: now }
        });

        // Count users pending verification
        const pendingVerification = await User.countDocuments({
            $or: [
                { 'privateApplicatorLicense.verificationStatus': 'pending' },
                { 'commercialApplicatorLicense.verificationStatus': 'pending' }
            ]
        });

        // Count users with expiring licenses (within 30 days)
        const expiringLicenses = await User.countDocuments({
            $or: [
                {
                    'privateApplicatorLicense.verificationStatus': 'verified',
                    'privateApplicatorLicense.expirationDate': { $gt: now, $lt: new Date(now.getTime() + 30 * 24 * 60 * 60 * 1000) }
                },
                {
                    'commercialApplicatorLicense.verificationStatus': 'verified',
                    'commercialApplicatorLicense.expirationDate': { $gt: now, $lt: new Date(now.getTime() + 30 * 24 * 60 * 60 * 1000) }
                }
            ]
        });

        // RUP sales in last 30 days
        const recentRupSales = await RupSaleRecord.countDocuments({
            saleDate: { $gte: thirtyDaysAgo }
        });

        // Products missing EPA registration
        const productsMissingEPA = await Chemical.countDocuments({
            isActive: true,
            category: { $in: ['herbicide', 'fungicide', 'insecticide'] },
            $or: [
                { epaRegistrationNumber: { $exists: false } },
                { epaRegistrationNumber: '' },
                { epaRegistrationNumber: null }
            ]
        });

        res.json({
            rupProductCount,
            usersWithPrivateLicense,
            usersWithCommercialLicense,
            totalLicensedUsers: usersWithPrivateLicense + usersWithCommercialLicense,
            pendingVerification,
            expiringLicenses,
            recentRupSales,
            productsMissingEPA,
            currentYear
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get users pending license verification (admin)
app.get('/api/compliance/pending-verification', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const users = await User.find({
            $or: [
                { 'privateApplicatorLicense.verificationStatus': 'pending', 'privateApplicatorLicense.hasLicense': true },
                { 'commercialApplicatorLicense.verificationStatus': 'pending', 'commercialApplicatorLicense.hasLicense': true }
            ]
        }).select('name email phone farm privateApplicatorLicense commercialApplicatorLicense createdAt');

        res.json(users);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get users with expiring licenses (admin)
app.get('/api/compliance/expiring-licenses', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const now = new Date();
        const sixtyDaysFromNow = new Date(now.getTime() + 60 * 24 * 60 * 60 * 1000);

        const users = await User.find({
            $or: [
                {
                    'privateApplicatorLicense.verificationStatus': 'verified',
                    'privateApplicatorLicense.expirationDate': { $gt: now, $lt: sixtyDaysFromNow }
                },
                {
                    'commercialApplicatorLicense.verificationStatus': 'verified',
                    'commercialApplicatorLicense.expirationDate': { $gt: now, $lt: sixtyDaysFromNow }
                }
            ]
        }).select('name email phone farm privateApplicatorLicense commercialApplicatorLicense');

        res.json(users);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ============ COMPANY SETTINGS ROUTES ============

// Get public company settings (license info for invoices/distributors)
app.get('/api/company/license', async (req, res) => {
    try {
        let settings = await CompanySettings.findOne();

        if (!settings) {
            // Return default if no settings exist
            return res.json({
                companyName: 'AcreProfit, LLC',
                pesticideDealerLicense: null
            });
        }

        // Only return public license information
        const publicInfo = {
            companyName: settings.companyName,
            pesticideDealerLicense: settings.pesticideDealerLicense?.displayOnInvoices ? {
                licenseNumber: settings.pesticideDealerLicense.licenseNumber,
                state: settings.pesticideDealerLicense.state,
                status: settings.pesticideDealerLicense.status
            } : null
        };

        res.json(publicInfo);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get full company settings (partner tier — superadmin + admin + partner).
// Includes confidential license credentials (AgLicense ID/PIN/portal URL) which
// are member-level info: partners (members of the LLC) can see them, same as
// Articles and the reseller licenses themselves.
app.get('/api/admin/company-settings', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        let settings = await CompanySettings.findOne();

        if (!settings) {
            // Create default settings if none exist
            settings = new CompanySettings({
                companyName: 'AcreProfit, LLC',
                pesticideDealerLicense: {
                    licenseNumber: '90575',
                    state: 'CO',
                    expirationDate: new Date('2026-12-31'),
                    status: 'active',
                    displayOnInvoices: true,
                    displayToDistributors: true
                },
                confidentialLicenseInfo: {
                    agLicenseId: '0050BD',
                    pin: '110081',
                    portalUrl: 'https://www.ag.state.co.us/elicense/SecurityLogin.aspx'
                },
                reminders: [{
                    title: 'Pesticide Dealer License Renewal',
                    description: 'Renew Colorado Pesticide Dealer License before December 31',
                    dueDate: new Date('2026-12-01'),
                    reminderType: 'license_renewal',
                    status: 'pending'
                }]
            });
            await settings.save();
        }

        res.json(settings);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Update company settings (partner tier — see GET above for rationale).
app.put('/api/admin/company-settings', authMiddleware, partnerMiddleware, async (req, res) => {
    try {
        const updates = req.body;

        let settings = await CompanySettings.findOne();

        if (!settings) {
            settings = new CompanySettings(updates);
        } else {
            // Update allowed fields
            if (updates.companyName) settings.companyName = updates.companyName;
            if (updates.companyAddress) settings.companyAddress = updates.companyAddress;
            if (updates.companyPhone) settings.companyPhone = updates.companyPhone;
            if (updates.companyEmail) settings.companyEmail = updates.companyEmail;
            if (updates.pesticideDealerLicense) {
                settings.pesticideDealerLicense = {
                    ...settings.pesticideDealerLicense,
                    ...updates.pesticideDealerLicense
                };
            }
            if (updates.confidentialLicenseInfo) {
                settings.confidentialLicenseInfo = {
                    ...settings.confidentialLicenseInfo,
                    ...updates.confidentialLicenseInfo
                };
            }
        }

        settings.updatedAt = new Date();
        settings.updatedBy = req.user._id;

        await settings.save();
        res.json({ message: 'Settings updated successfully', settings });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Add reminder (admin/superadmin)
app.post('/api/admin/company-settings/reminders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { title, description, dueDate, reminderType } = req.body;

        let settings = await CompanySettings.findOne();
        if (!settings) {
            settings = new CompanySettings();
        }

        settings.reminders.push({
            title,
            description,
            dueDate: new Date(dueDate),
            reminderType: reminderType || 'other',
            status: 'pending'
        });

        settings.updatedAt = new Date();
        await settings.save();

        res.json({ message: 'Reminder added', reminders: settings.reminders });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Update reminder status (admin/superadmin)
app.put('/api/admin/company-settings/reminders/:reminderId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { reminderId } = req.params;
        const { status } = req.body;

        const settings = await CompanySettings.findOne();
        if (!settings) {
            return res.status(404).json({ error: 'Settings not found' });
        }

        const reminder = settings.reminders.id(reminderId);
        if (!reminder) {
            return res.status(404).json({ error: 'Reminder not found' });
        }

        reminder.status = status;
        if (status === 'completed') {
            reminder.completedAt = new Date();
            reminder.completedBy = req.user._id;
        }

        settings.updatedAt = new Date();
        await settings.save();

        res.json({ message: 'Reminder updated', reminder });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get active reminders (for admin dashboard)
app.get('/api/admin/reminders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const settings = await CompanySettings.findOne();
        if (!settings) {
            return res.json({ reminders: [] });
        }

        const activeReminders = settings.reminders.filter(r =>
            r.status === 'pending' && new Date(r.dueDate) >= new Date()
        ).sort((a, b) => new Date(a.dueDate) - new Date(b.dueDate));

        res.json({ reminders: activeReminders });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ---- SUPPLIER ROUTES ----

// Get supplier profile
app.get('/api/supplier/profile', authMiddleware, supplierMiddleware, async (req, res) => {
    try {
        res.json({
            id: req.user._id,
            name: req.user.name,
            email: req.user.email,
            companyName: req.user.companyName,
            supplierCode: req.user.supplierCode,
            phone: req.user.phone
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Update supplier profile
app.put('/api/supplier/profile', authMiddleware, supplierMiddleware, async (req, res) => {
    try {
        const { companyName, phone, address } = req.body;

        if (companyName) req.user.companyName = companyName;
        if (phone) req.user.phone = phone;
        if (address) req.user.address = address;

        await req.user.save();

        res.json({
            message: 'Profile updated successfully',
            user: {
                id: req.user._id,
                name: req.user.name,
                email: req.user.email,
                companyName: req.user.companyName,
                supplierCode: req.user.supplierCode
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get supplier's products (chemicals linked to this supplier)
app.get('/api/supplier/products', authMiddleware, supplierMiddleware, async (req, res) => {
    try {
        // Find chemicals by supplierId OR by sourceSupplier matching supplierCode
        const chemicals = await Chemical.find({
            $or: [
                { supplierId: req.user._id },
                { sourceSupplier: req.user.supplierCode }
            ],
            isActive: true
        }).sort({ productName: 1 });

        res.json(chemicals);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Update product cost price (supplier sets their price)
app.put('/api/supplier/products/:id/price', authMiddleware, supplierMiddleware, async (req, res) => {
    try {
        const { costPrice } = req.body;

        if (costPrice === undefined || costPrice < 0) {
            return res.status(400).json({ error: 'Valid cost price is required' });
        }

        const chemical = await Chemical.findOne({
            _id: req.params.id,
            $or: [
                { supplierId: req.user._id },
                { sourceSupplier: req.user.supplierCode }
            ]
        });

        if (!chemical) {
            return res.status(404).json({ error: 'Product not found or not authorized' });
        }

        const oldCostPrice = chemical.costPrice;
        chemical.costPrice = costPrice;
        chemical.updatedAt = new Date();
        await chemical.save();

        // Record price history
        await ChemicalPriceHistory.create({
            chemicalId: chemical._id,
            productName: chemical.productName,
            sourceSupplier: chemical.sourceSupplier,
            packSize: chemical.packSize,
            unit: chemical.unit,
            costPrice: costPrice,
            sellPrice: chemical.sellPrice,
            priceVersion: `supplier-update-${new Date().toISOString().split('T')[0]}`,
            changedBy: req.user._id
        });

        res.json({
            message: 'Price updated successfully',
            product: {
                id: chemical._id,
                productName: chemical.productName,
                packSize: chemical.packSize,
                oldCostPrice,
                newCostPrice: costPrice
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Bulk update product prices (supplier)
app.put('/api/supplier/products/bulk-price', authMiddleware, supplierMiddleware, async (req, res) => {
    try {
        const { updates } = req.body; // Array of { productId, costPrice }

        if (!Array.isArray(updates) || updates.length === 0) {
            return res.status(400).json({ error: 'Updates array is required' });
        }

        const results = [];

        for (const update of updates) {
            const chemical = await Chemical.findOne({
                _id: update.productId,
                $or: [
                    { supplierId: req.user._id },
                    { sourceSupplier: req.user.supplierCode }
                ]
            });

            if (chemical && update.costPrice >= 0) {
                const oldCostPrice = chemical.costPrice;
                chemical.costPrice = update.costPrice;
                chemical.updatedAt = new Date();
                await chemical.save();

                await ChemicalPriceHistory.create({
                    chemicalId: chemical._id,
                    productName: chemical.productName,
                    sourceSupplier: chemical.sourceSupplier,
                    packSize: chemical.packSize,
                    unit: chemical.unit,
                    costPrice: update.costPrice,
                    sellPrice: chemical.sellPrice,
                    priceVersion: `supplier-bulk-${new Date().toISOString().split('T')[0]}`,
                    changedBy: req.user._id
                });

                results.push({
                    productId: chemical._id,
                    productName: chemical.productName,
                    oldCostPrice,
                    newCostPrice: update.costPrice,
                    status: 'updated'
                });
            } else {
                results.push({
                    productId: update.productId,
                    status: 'skipped',
                    reason: chemical ? 'Invalid price' : 'Not found or not authorized'
                });
            }
        }

        res.json({
            message: 'Bulk price update completed',
            results
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get supplier's order history (orders containing their products)
app.get('/api/supplier/orders', authMiddleware, supplierMiddleware, async (req, res) => {
    try {
        // Get all chemicals for this supplier
        const supplierChemicals = await Chemical.find({
            $or: [
                { supplierId: req.user._id },
                { sourceSupplier: req.user.supplierCode }
            ]
        }).select('productName');

        const chemicalNames = supplierChemicals.map(c => c.productName);

        // Find chemical orders that include products from this supplier
        const orders = await ChemicalOrder.find({
            'items.productName': { $in: chemicalNames },
            status: { $nin: ['draft', 'cancelled'] }
        })
        .populate('userId', 'name farm')
        .sort({ createdAt: -1 })
        .limit(100);

        // Filter items to only show this supplier's products
        const ordersWithSupplierItems = orders.map(order => {
            const supplierItems = order.items.filter(item =>
                chemicalNames.includes(item.productName)
            );
            return {
                _id: order._id,
                orderNumber: order.orderNumber,
                status: order.status,
                createdAt: order.createdAt,
                customer: order.userId ? {
                    name: order.userId.name,
                    farm: order.userId.farm?.name
                } : null,
                items: supplierItems,
                supplierTotal: Number(supplierItems.reduce((sum, item) => sum.plus(new Decimal(item.quantity || 0).times(item.unitPrice || 0)), new Decimal(0)).toFixed(2))
            };
        });

        res.json(ordersWithSupplierItems);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Admin: Create supplier account
app.post('/api/admin/suppliers', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const { name, email, password, companyName, supplierCode, phone } = req.body;

        if (!name || !email || !password || !companyName || !supplierCode) {
            return res.status(400).json({
                error: 'Name, email, password, company name, and supplier code are required'
            });
        }

        const existingUser = await User.findOne({ email: email.toLowerCase() });
        if (existingUser) {
            return res.status(400).json({ error: 'Email already registered' });
        }

        const existingCode = await User.findOne({ supplierCode: supplierCode.toUpperCase() });
        if (existingCode) {
            return res.status(400).json({ error: 'Supplier code already in use' });
        }

        const supplier = new User({
            name,
            email: email.toLowerCase(),
            password,
            role: 'supplier',
            companyName,
            supplierCode: supplierCode.toUpperCase(),
            phone
        });

        await supplier.save();

        // Link existing chemicals with this supplier code to the new supplier account
        await Chemical.updateMany(
            { sourceSupplier: supplierCode.toUpperCase(), supplierId: { $exists: false } },
            { supplierId: supplier._id }
        );

        res.status(201).json({
            message: 'Supplier created successfully',
            supplier: {
                id: supplier._id,
                name: supplier.name,
                email: supplier.email,
                companyName: supplier.companyName,
                supplierCode: supplier.supplierCode
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Admin: Get all suppliers (read is available to any admin tier so distributors can
// populate the bid-sheet supplier checkbox list; writes below stay on superadmin).
app.get('/api/admin/suppliers', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Optional ?bidEligible=true filter for the Price Mining selection modal
        const query = { role: 'supplier' };
        if (req.query.bidEligible === 'true') query.bidEligible = true;
        if (req.query.bidEligible === 'false') query.bidEligible = false;

        const suppliers = await User.find(query)
            .select('name email companyName supplierCode phone bidEligible createdAt')
            .sort({ companyName: 1 });

        // Get product count for each supplier
        const suppliersWithCounts = await Promise.all(suppliers.map(async (supplier) => {
            const productCount = await Chemical.countDocuments({
                $or: [
                    { supplierId: supplier._id },
                    { sourceSupplier: supplier.supplierCode }
                ],
                isActive: true
            });
            return {
                ...supplier.toObject(),
                productCount
            };
        }));

        res.json(suppliersWithCounts);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Admin: Update supplier
app.put('/api/admin/suppliers/:id', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const { name, companyName, phone, email, address, notes, bidEligible } = req.body;

        const supplier = await User.findOne({ _id: req.params.id, role: 'supplier' });
        if (!supplier) {
            return res.status(404).json({ error: 'Supplier not found' });
        }

        if (name !== undefined) supplier.name = name;
        if (companyName !== undefined) supplier.companyName = companyName;
        if (phone !== undefined) supplier.phone = phone;
        if (email !== undefined) supplier.email = email.toLowerCase();
        if (address !== undefined) supplier.address = address;
        if (notes !== undefined) supplier.notes = notes;
        if (bidEligible !== undefined) {
            supplier.bidEligible = bidEligible;
            supplier.markModified('bidEligible');
        }

        await supplier.save();

        res.json({
            message: 'Supplier updated successfully',
            supplier: {
                id: supplier._id,
                name: supplier.name,
                email: supplier.email,
                companyName: supplier.companyName,
                supplierCode: supplier.supplierCode,
                phone: supplier.phone,
                address: supplier.address,
                notes: supplier.notes,
                bidEligible: supplier.bidEligible
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Admin: Delete a supplier (superadmin only, scorched-earth - unlinks chemicals)
app.delete('/api/admin/suppliers/:id', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const supplier = await User.findOne({ _id: req.params.id, role: 'supplier' });
        if (!supplier) {
            return res.status(404).json({ error: 'Supplier not found' });
        }

        // Unlink any Chemical docs pointing at this supplier - don't orphan
        // the reference, just clear it. sourceSupplier string stays for history.
        const unlinkResult = await Chemical.updateMany(
            { supplierId: supplier._id },
            { $unset: { supplierId: '' } }
        );

        const snapshot = {
            id: supplier._id,
            email: supplier.email,
            supplierCode: supplier.supplierCode,
            companyName: supplier.companyName
        };

        await User.deleteOne({ _id: supplier._id });

        await logAudit({
            action: 'supplier_delete',
            req,
            entityType: 'User',
            entityId: snapshot.id,
            entityRef: snapshot.supplierCode || snapshot.email,
            before: snapshot,
            reason: req.body?.reason || `Supplier deleted by ${req.user.name}; ${unlinkResult.modifiedCount} chemicals unlinked`
        });

        res.json({
            message: `Supplier ${snapshot.supplierCode || snapshot.email} deleted`,
            chemicalsUnlinked: unlinkResult.modifiedCount
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Admin: Link chemical to supplier
app.put('/api/admin/chemicals/:chemicalId/link-supplier/:supplierId', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const chemical = await Chemical.findById(req.params.chemicalId);
        if (!chemical) {
            return res.status(404).json({ error: 'Chemical not found' });
        }

        const supplier = await User.findOne({ _id: req.params.supplierId, role: 'supplier' });
        if (!supplier) {
            return res.status(404).json({ error: 'Supplier not found' });
        }

        chemical.supplierId = supplier._id;
        chemical.sourceSupplier = supplier.supplierCode;
        await chemical.save();

        res.json({
            message: 'Chemical linked to supplier successfully',
            chemical: {
                id: chemical._id,
                productName: chemical.productName,
                supplierId: supplier._id,
                sourceSupplier: supplier.supplierCode
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ---- CHEMICAL ORDER ROUTES ----

// Create chemical order (customer)
// PR-124: allowed rate units for program/order items. Anything not in this
// set hits the 400 guard inside the route. Mirrors chemicals.html
// calculateAmount accepted inputs. Add new units here + in
// computeCanonicalAmount together.
const ALLOWED_RATE_UNITS = new Set([
    'fl oz/acre', 'oz/acre', 'pt/acre', 'qt/acre', 'lb/acre', 'gal/acre',
    '% v/v', '%v/v', '%', 'lb/100gal'
]);

// PR-124: server-side volume calculator. Authoritative copy of the
// chemicals.html calculateAmount math. Used to recompute order quantities
// from rate/unit/acres/sprayVolume so stale-JS replay, tampered payloads,
// and silent fall-through rateUnits can't push wrong volumes into
// inventory reserve (the bug that made Hydrovant reserve 39 jugs for a
// 1,926-acre order — see PR-124 / A-03).
function computeCanonicalAmount(rate, rateUnit, acres, targetUnit, sprayVolume) {
    const target = (targetUnit || 'gal').toLowerCase();
    const unitNorm = (rateUnit || '').toLowerCase().replace(/\s+/g, '');
    const gpa = sprayVolume || 10;

    if (unitNorm === '%v/v' || unitNorm === '%') {
        return acres * gpa * (rate / 100);
    }
    if (unitNorm === 'lb/100gal') {
        return (acres * gpa / 100) * rate;
    }

    let totalNeeded = rate * acres;
    if (target === 'gal' || target === 'gl') {
        if (unitNorm.includes('floz') || unitNorm.startsWith('oz')) {
            totalNeeded = totalNeeded / 128;
        } else if (unitNorm.includes('pt')) {
            totalNeeded = totalNeeded / 8;
        } else if (unitNorm.includes('qt')) {
            totalNeeded = totalNeeded / 4;
        } else if (unitNorm === 'lb/acre') {
            totalNeeded = totalNeeded / 10;
        }
        // gal/acre: no conversion
    } else if (target === 'lb') {
        if (unitNorm.startsWith('oz')) totalNeeded = totalNeeded / 16;
    } else if (target === 'oz') {
        if (unitNorm.includes('lb')) totalNeeded = totalNeeded * 16;
    }
    return totalNeeded;
}

app.post('/api/chemical-orders', authMiddleware, rejectPendingChemicalOrders, async (req, res) => {
    try {
        const {
            items,
            programId,
            programName,
            totalAcres,
            customerNotes,
            sprayParams,
            actingAsCustomerId,
            discountCode,
            marginAdjustment,
            marginAdjustmentReason
        } = req.body;

        // Only admin/distributor/superadmin can adjust margins - re-check on server
        const isAdminOrDistributor = ['admin', 'superadmin', 'distributor'].includes(req.user.role);
        const applyMarginAdjust = isAdminOrDistributor && marginAdjustment ? parseFloat(marginAdjustment) : 0;

        // Validate & normalize discount code
        let discountType = null;
        let discountDescription = '';
        if (isAdminOrDistributor && discountCode) {
            const code = String(discountCode).trim().toUpperCase();
            if (code === 'NODISTMARG') {
                discountType = 'no_dist_margin';
                discountDescription = 'No distributor margin (admin price)';
            } else if (code === 'ATCOSTAP') {
                discountType = 'at_cost';
                discountDescription = 'At cost (no markup)';
            }
        }

        // If distributor/admin is acting on behalf of a customer, the order userId = customer
        let orderUserId = req.user._id;
        let orderRepId = req.user.representative;
        if (actingAsCustomerId && isAdminOrDistributor) {
            const customer = await User.findById(actingAsCustomerId);
            if (customer && customer.role === 'customer') {
                orderUserId = customer._id;
                // Rep is the acting user (if they are a distributor or partner) or the customer's assigned rep
                orderRepId = (req.user.role === 'distributor' || req.user.role === 'partner') ? req.user._id : (customer.representative || customer.representativeId || req.user._id);
            }
        }

        // RUP COMPLIANCE CHECK
        const allChemicalsForCheck = await Chemical.find({ isActive: true }).select('productName isRestrictedUse requiredCertifications').lean();
        const customerForCompliance = (orderUserId.toString() !== req.user._id.toString())
            ? await User.findById(orderUserId).lean()
            : req.user;
        const itemsForCheck = items.map(i => {
            const chem = allChemicalsForCheck.find(c => c._id.toString() === (i.chemicalId || '').toString());
            return { productName: chem?.productName || i.productName };
        });
        const compliance = await validateRupCompliance({
            customer: customerForCompliance,
            items: itemsForCheck,
            allChemicals: allChemicalsForCheck
        });
        if (!compliance.ok) {
            await logAudit({
                action: 'rup_block',
                req,
                targetUser: customerForCompliance?._id,
                targetUserName: customerForCompliance?.name,
                entityType: 'ChemicalOrder',
                reason: 'RUP compliance check failed',
                after: { errors: compliance.errors }
            });
            return res.status(403).json({
                error: 'Restricted Use Pesticide compliance check failed',
                rupErrors: compliance.errors,
                userMessage: 'One or more products require a valid applicator license.'
            });
        }

        // Calculate totals with discount / margin adjustment applied server-side
        let subtotal = 0;
        let totalDiscount = 0;
        const orderItems = [];

        for (const item of items) {
            const chemical = await Chemical.findById(item.chemicalId);
            if (!chemical) continue;

            // PR-124: reject unknown rateUnits up front. Prevents silent
            // fall-through (the '% v/v' / 'lb/100gal' bug family).
            if (item.rateUnit && !ALLOWED_RATE_UNITS.has(item.rateUnit)) {
                return res.status(400).json({
                    error: `Unknown rateUnit "${item.rateUnit}" for product "${item.productName || chemical.productName}". ` +
                           `Allowed: ${[...ALLOWED_RATE_UNITS].join(', ')}.`
                });
            }

            // PR-124: recompute volume + quantity from authoritative inputs.
            // Mirror of chemicals.html calculateAmount — never trust client
            // values for inventory or charges.
            const pkgSize = chemical.unitsPerPack || 1;
            const itemAcres = item.acres || totalAcres || sprayParams?.acres || 0;
            const serverAmount = item.rate && item.rateUnit && itemAcres
                ? computeCanonicalAmount(
                      item.rate, item.rateUnit, itemAcres,
                      chemical.unit, sprayParams?.gallonsPerAcre
                  )
                : null;
            const serverQuantity = serverAmount !== null
                ? Math.ceil(serverAmount / pkgSize)
                : item.quantity;

            if (serverAmount !== null && item.calculatedAmount != null) {
                const delta = Math.abs(serverAmount - item.calculatedAmount);
                const deltaPct = item.calculatedAmount > 0
                    ? (delta / item.calculatedAmount) * 100
                    : 0;
                if (deltaPct >= 5) {
                    console.warn('[chemical-orders] volume mismatch', {
                        userId: req.user._id.toString(),
                        productName: chemical.productName,
                        clientAmount: item.calculatedAmount,
                        serverAmount: Math.round(serverAmount * 1000) / 1000,
                        clientQuantity: item.quantity,
                        serverQuantity,
                        deltaPercent: Math.round(deltaPct * 100) / 100,
                        rateUnit: item.rateUnit,
                        rate: item.rate,
                        acres: itemAcres,
                        sprayVolume: sprayParams?.gallonsPerAcre || 10
                    });
                }
            }

            // Determine base unit price from discount code
            let unitPrice = chemical.sellPrice;
            if (discountType === 'at_cost') {
                unitPrice = chemical.costPrice || chemical.sellPrice;
            } else if (discountType === 'no_dist_margin') {
                unitPrice = chemical.adminPrice || chemical.sellPrice;
            }

            // Apply manual per-unit margin adjustment (floor at cost)
            if (applyMarginAdjust !== 0) {
                unitPrice = Math.max(chemical.costPrice || 0, unitPrice + applyMarginAdjust);
            }

            const totalPrice = Number(new Decimal(serverQuantity).times(unitPrice).toFixed(2));
            subtotal = Number(new Decimal(subtotal).plus(totalPrice).toFixed(2));

            if (chemical.sellPrice) {
                totalDiscount = Number(new Decimal(totalDiscount).plus(
                    new Decimal(chemical.sellPrice).minus(unitPrice).times(serverQuantity)
                ).toFixed(2));
            }

            orderItems.push({
                chemicalId: chemical._id,
                productName: chemical.productName,
                packSize: chemical.packSize,
                unit: chemical.unit,
                quantity: serverQuantity,
                unitPrice,
                totalPrice,
                acres: itemAcres,
                rate: item.rate,
                rateUnit: item.rateUnit,
                calculatedAmount: serverAmount !== null
                    ? Math.round(serverAmount * 1000) / 1000
                    : item.calculatedAmount
            });
        }

        subtotal = Number(new Decimal(subtotal).toFixed(2));
        totalDiscount = Number(new Decimal(totalDiscount).toFixed(2));

        // Build reason string for audit + order record
        let discountReasonFull = discountDescription;
        if (applyMarginAdjust !== 0) {
            const sign = applyMarginAdjust < 0 ? 'off' : 'added';
            discountReasonFull = (discountReasonFull ? discountReasonFull + ' | ' : '') +
                `$${Math.abs(applyMarginAdjust).toFixed(2)}/unit ${sign} by ${req.user.name}` +
                (marginAdjustmentReason ? ` - ${marginAdjustmentReason}` : '');
        }

        const order = new ChemicalOrder({
            userId: orderUserId,
            representativeId: orderRepId,
            createdBy: req.user._id,
            orderType: programId ? 'program' : 'direct',
            items: orderItems,
            programId,
            programName,
            totalAcres: totalAcres || sprayParams?.acres,
            subtotal,
            total: subtotal,
            customerNotes,
            sprayParams,
            discount: totalDiscount,
            discountReason: discountReasonFull || undefined,
            marginAdjustment: applyMarginAdjust || 0,
            marginAdjustmentReason: marginAdjustmentReason || '',
            marginAdjustedBy: applyMarginAdjust !== 0 ? req.user._id : undefined,
            status: 'draft'
        });

        await order.save();

        // Audit log margin adjustments or discount code usage
        if (applyMarginAdjust !== 0 || discountType) {
            await logAudit({
                action: 'margin_change',
                req,
                entityType: 'ChemicalOrder',
                entityId: order._id,
                entityRef: order.orderNumber,
                amount: totalDiscount,
                reason: discountReasonFull,
                before: { totalDiscount: 0 },
                after: {
                    totalDiscount,
                    marginAdjustment: applyMarginAdjust,
                    discountCode: discountCode || null,
                    programName: programName || null
                }
            });
        }

        // I5: create pending_verification RupSaleRecords for any RUP items on this order
        await autoCreateRupRecordsForOrder(order, { status: 'pending_verification' });

        res.status(201).json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ CHECKOUT ENDPOINT ============
// Full checkout flow - creates order with payment info
app.post('/api/chemical-orders/checkout', authMiddleware, async (req, res) => {
    try {
        const {
            year,
            location,
            items,
            subtotal,
            processingFee,
            total,
            paymentMethod,
            customerName,
            customerEmail,
            customerPhone,
            customerFarm,
            notes,
            discountCode,
            deliveryOption,
            deliveryAddress,
            marginAdjustment,
            marginAdjustmentReason,
            customerId,
            actingAsCustomerId
        } = req.body;

        // Only admin/distributor/superadmin can adjust margins
        const isAdminOrDistributor = ['admin', 'superadmin', 'distributor'].includes(req.user.role);
        const applyMarginAdjust = isAdminOrDistributor && marginAdjustment ? parseFloat(marginAdjustment) : 0;

        // Acting-as customer: mirror the logic in POST /api/chemical-orders
        // (line ~9780) so checkout-flow orders link to the intended customer
        // under userId. Pre-fix, orderUserId was read at ~line 10060 without
        // ever being declared — throwing ReferenceError on every call and
        // silently 400'ing the endpoint since 2026-04-14. Accept both field
        // names because checkout.html posts `customerId` and the other
        // endpoint posts `actingAsCustomerId` — don't care which, first match wins.
        const actingAsId = actingAsCustomerId || customerId || null;
        let orderUserId = req.user._id;
        let orderRepId = req.user.representative;
        if (actingAsId && isAdminOrDistributor) {
            const customer = await User.findById(actingAsId);
            if (customer && customer.role === 'customer') {
                orderUserId = customer._id;
                orderRepId = (req.user.role === 'distributor' || req.user.role === 'partner') ? req.user._id : (customer.representative || customer.representativeId || req.user._id);
            }
        }

        // Freight: minimum $400 for delivery
        const freightCharge = deliveryOption === 'delivery' ? 400 : 0;

        // Validate required fields
        if (!items || items.length === 0) {
            return res.status(400).json({ error: 'No items in order' });
        }

        if (!paymentMethod) {
            return res.status(400).json({ error: 'Payment method required' });
        }

        // Find or assign representative based on location
        let representativeId = req.user.representative;
        const repMap = {
            'mcconnell': 'kyle',
            'bamford': 'chad',
            'mollohan': 'ty'
        };
        const repCode = repMap[location] || 'kyle';

        // Try to find the rep user
        if (!representativeId) {
            const repUser = await User.findOne({
                $or: [
                    { representativeId: repCode },
                    { email: { $regex: new RegExp(repCode, 'i') } }
                ],
                role: { $in: ['admin', 'distributor', 'superadmin', 'partner'] }
            });
            if (repUser) {
                representativeId = repUser._id;
            }
        }

        // Validate discount code
        let discountType = null;
        let discountDescription = '';
        if (discountCode) {
            const code = discountCode.trim().toUpperCase();
            if (code === 'NODISTMARG') {
                discountType = 'no_dist_margin';
                discountDescription = 'No distributor margin (admin price)';
            } else if (code === 'ATCOSTAP') {
                discountType = 'at_cost';
                discountDescription = 'At cost (no markup)';
            }
        }

        // Build order items with server-side price verification
        const allChemicals = await Chemical.find({ isActive: true }).lean();

        // RUP COMPLIANCE CHECK - block if customer doesn't have valid licenses
        // For acting-as orders, validate against the customer (orderUserId), not the distributor
        const customerForCompliance = (orderUserId && orderUserId.toString() !== req.user._id.toString())
            ? await User.findById(orderUserId).lean()
            : req.user;

        const compliance = await validateRupCompliance({
            customer: customerForCompliance,
            items,
            allChemicals
        });

        if (!compliance.ok) {
            await logAudit({
                action: 'rup_block',
                req,
                targetUser: customerForCompliance?._id,
                targetUserName: customerForCompliance?.name,
                entityType: 'ChemicalOrder',
                reason: 'RUP compliance check failed - order blocked',
                after: { errors: compliance.errors }
            });
            return res.status(403).json({
                error: 'Restricted Use Pesticide compliance check failed',
                rupErrors: compliance.errors,
                userMessage: 'One or more products in your order require a valid applicator license. See details below.'
            });
        }

        const orderItems = [];
        let verifiedSubtotal = 0;
        let totalDiscount = 0;

        for (const item of items) {
            const productName = item.productName || item.name;
            const qty = item.qty || item.quantity || 1;
            let unitPrice = item.price || 0;
            let isCustom = item.isCustom || false;

            // Server-side price verification: look up the chemical's pricing
            if (!isCustom && productName) {
                const chemical = allChemicals.find(c =>
                    c.productName === productName ||
                    c.productName.toLowerCase() === productName.toLowerCase()
                );
                if (chemical) {
                    if (discountType === 'at_cost') {
                        unitPrice = chemical.costPrice || chemical.sellPrice;
                    } else if (discountType === 'no_dist_margin') {
                        unitPrice = chemical.adminPrice || chemical.sellPrice;
                    } else {
                        unitPrice = chemical.sellPrice;
                    }

                    // Apply distributor margin adjustment (admin/distributor only)
                    // Negative value = discount, positive = surcharge
                    if (applyMarginAdjust !== 0) {
                        unitPrice = Math.max(chemical.costPrice || 0, unitPrice + applyMarginAdjust);
                    }

                    // Track the discount amount
                    if (chemical.sellPrice) {
                        totalDiscount = Number(new Decimal(totalDiscount).plus(
                            new Decimal(chemical.sellPrice).minus(unitPrice).times(qty)
                        ).toFixed(2));
                    }
                }
            }

            const totalPrice = Number(new Decimal(qty).times(unitPrice).toFixed(2));
            verifiedSubtotal = Number(new Decimal(verifiedSubtotal).plus(totalPrice).toFixed(2));

            orderItems.push({
                productName,
                packSize: item.packSize || '',
                unit: item.unit || 'pack',
                quantity: qty,
                unitPrice,
                totalPrice,
                timing: item.timing || '',
                isCustom
            });
        }

        // Server calculates the final totals (never trust frontend totals)
        const calculatedSubtotal = Number(new Decimal(verifiedSubtotal).toFixed(2));
        const calculatedWithFreight = Number(new Decimal(calculatedSubtotal).plus(freightCharge).toFixed(2));
        const calculatedFee = paymentMethod === 'ach' ? Math.min(Number(new Decimal(calculatedWithFreight).times(0.008).toFixed(2)), 5) : 0;
        const calculatedTotal = Number(new Decimal(calculatedWithFreight).plus(calculatedFee).toFixed(2));

        // Build reason string
        let discountReasonFull = discountDescription;
        if (applyMarginAdjust !== 0) {
            const sign = applyMarginAdjust < 0 ? 'off' : 'added';
            discountReasonFull = (discountReasonFull ? discountReasonFull + ' | ' : '') +
                `$${Math.abs(applyMarginAdjust).toFixed(2)}/unit ${sign} by ${req.user.name}` +
                (marginAdjustmentReason ? ` - ${marginAdjustmentReason}` : '');
        }

        // Create the order. userId = the customer when admin/distributor is
        // acting-as; otherwise the authenticated user. representativeId stays
        // the location-resolved rep unless acting-as overrode it above.
        const order = new ChemicalOrder({
            userId: orderUserId,
            representativeId: orderRepId || representativeId,
            orderType: 'direct',
            items: orderItems,
            totalAcres: 0,
            subtotal: calculatedSubtotal,
            freight: freightCharge,
            deliveryOption: deliveryOption || 'pickup',
            deliveryAddress: deliveryOption === 'delivery' ? deliveryAddress : '',
            processingFee: calculatedFee,
            total: calculatedTotal,
            customerNotes: notes,
            discount: Number(new Decimal(totalDiscount).toFixed(2)),
            discountReason: discountReasonFull || undefined,
            marginAdjustment: applyMarginAdjust || 0,
            marginAdjustmentReason: marginAdjustmentReason || '',
            marginAdjustedBy: applyMarginAdjust !== 0 ? req.user._id : undefined,
            status: 'submitted',
            paymentMethod: paymentMethod,
            paymentStatus: paymentMethod === 'check' ? 'pending' : 'processing',
            submittedAt: new Date(),
            // Extra fields for contact info
            contactInfo: {
                name: customerName || req.user.name,
                email: customerEmail || req.user.email,
                phone: customerPhone || req.user.phone,
                farm: customerFarm
            },
            pickupLocation: location,
            year: year || new Date().getFullYear()
        });

        await order.save();

        // I5: create pending_verification RupSaleRecords for any RUP items on this order
        await autoCreateRupRecordsForOrder(order, { status: 'pending_verification' });

        // Audit log margin adjustments or discount code usage
        if (applyMarginAdjust !== 0 || discountType) {
            await logAudit({
                action: 'margin_change',
                req,
                entityType: 'ChemicalOrder',
                entityId: order._id,
                entityRef: order.orderNumber,
                amount: Number(new Decimal(totalDiscount).toFixed(2)),
                reason: discountReasonFull,
                before: { totalDiscount: 0 },
                after: {
                    totalDiscount: Number(new Decimal(totalDiscount).toFixed(2)),
                    marginAdjustment: applyMarginAdjust,
                    discountCode: discountCode || null
                }
            });
        }

        // Update user info if provided
        if (customerPhone && !req.user.phone) {
            req.user.phone = customerPhone;
            await req.user.save();
        }

        // Send order confirmation email
        try {
            const transporter = createEmailTransporter();
            const toEmail = customerEmail || req.user.email;
            if (transporter && toEmail) {
                const locationNames = {
                    mcconnell: 'McConnell Farm - Haxtun, CO',
                    bamford: 'Bamford Farm - Kirk, CO',
                    mollohan: 'Mollohan Farm - Otis, CO'
                };
                const paymentLabels = {
                    check: 'Check',
                    stripe: 'Credit Card',
                    stripe_ach: 'ACH Bank Transfer',
                    cash: 'Cash'
                };
                const pickupName = locationNames[location] || location || 'TBD';
                const paymentLabel = paymentLabels[paymentMethod] || paymentMethod;

                const itemsHtml = order.items.map(item =>
                    `<tr>
                        <td style="padding: 8px 12px; border-bottom: 1px solid #eee;">${item.productName}</td>
                        <td style="padding: 8px 12px; border-bottom: 1px solid #eee; text-align: center;">${item.quantity} ${item.unit || 'units'}</td>
                        <td style="padding: 8px 12px; border-bottom: 1px solid #eee; text-align: right;">$${(item.totalPrice || 0).toFixed(2)}</td>
                    </tr>`
                ).join('');

                await transporter.sendMail({
                    from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                    to: toEmail,
                    subject: `Order Confirmation - ${order.orderNumber} - Acre Profit`,
                    html: `<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
                        <h2 style="color: #2d5a27;">Order Confirmed!</h2>
                        <p>Hi ${customerName || req.user.name || 'Farmer'},</p>
                        <p>Thank you for your order. Here are your order details:</p>
                        <table style="width: 100%; margin: 16px 0; font-size: 0.95em;">
                            <tr><td style="padding: 4px 0; color: #666;">Order Number:</td><td style="font-weight: 600;">${order.orderNumber}</td></tr>
                            <tr><td style="padding: 4px 0; color: #666;">Payment Method:</td><td>${paymentLabel}</td></tr>
                            <tr><td style="padding: 4px 0; color: #666;">Pickup Location:</td><td>${pickupName}</td></tr>
                        </table>
                        <h3 style="color: #1a1a2e; margin-top: 24px;">Order Items</h3>
                        <table style="width: 100%; border-collapse: collapse;">
                            <thead>
                                <tr style="background: #f9fafb;">
                                    <th style="padding: 8px 12px; text-align: left; font-size: 0.85em; color: #666;">Product</th>
                                    <th style="padding: 8px 12px; text-align: center; font-size: 0.85em; color: #666;">Quantity</th>
                                    <th style="padding: 8px 12px; text-align: right; font-size: 0.85em; color: #666;">Total</th>
                                </tr>
                            </thead>
                            <tbody>
                                ${itemsHtml}
                                <tr style="border-top: 2px solid #1a1a2e;">
                                    <td colspan="2" style="padding: 10px 12px; font-weight: 700;">Order Total</td>
                                    <td style="padding: 10px 12px; text-align: right; font-weight: 700; color: #2d5a27; font-size: 1.1em;">$${order.total.toFixed(2)}</td>
                                </tr>
                            </tbody>
                        </table>
                        <hr style="border: none; border-top: 1px solid #eee; margin: 24px 0;">
                        <p style="color: #888; font-size: 0.9em;">We'll notify you when your products are ready for pickup.<br>Questions? Contact your local representative.</p>
                        <p style="color: #888; font-size: 0.85em;">Thank you for choosing Acre Profit.</p>
                    </div>`
                });
                console.log(`Order confirmation email sent to ${toEmail} for order ${order.orderNumber}`);
            }
        } catch (emailError) {
            console.error('Failed to send order confirmation email:', emailError);
            // Don't fail the order if email fails
        }

        res.status(201).json({
            success: true,
            orderId: order._id,
            orderNumber: order.orderNumber,
            total: order.total,
            itemCount: order.items.length,
            paymentMethod: order.paymentMethod,
            paymentStatus: order.paymentStatus,
            location: location,
            items: order.items
        });

    } catch (error) {
        console.error('Checkout error:', error);
        res.status(400).json({ error: error.message });
    }
});

// Get Stripe publishable key
app.get('/api/stripe/config', (req, res) => {
    const publishableKey = process.env.STRIPE_PUBLISHABLE_KEY;
    if (!publishableKey) {
        return res.status(400).json({ error: 'Stripe not configured' });
    }
    res.json({ publishableKey });
});

// Get customer's chemical orders
app.get('/api/chemical-orders', authMiddleware, async (req, res) => {
    try {
        // Returns orders from BOTH collections (legacy Order + ChemicalOrder),
        // scoped to this user. Before this unification, customers' legacy
        // orders from the calculator submit path were invisible on my-orders.html.
        // Route name kept for backward compatibility; proper rename deferred
        // to a future cleanup PR with a redirect.
        const { orders } = await findOrdersInBothCollections({ userId: req.user._id });
        res.json(orders);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single chemical order
app.get('/api/chemical-orders/:id', authMiddleware, async (req, res) => {
    try {
        const order = await ChemicalOrder.findById(req.params.id)
            .populate('items.chemicalId')
            .populate('userId', 'name email phone farm');

        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        // Check access: owner, admin, or assigned distributor
        const isOwner = order.userId?._id?.toString() === req.user._id.toString() ||
                        order.userId?.toString() === req.user._id.toString();
        const isAdmin = req.user.role === 'admin' || req.user.role === 'superadmin';
        const isAssignedDistributor = isDistributor(req.user) &&
                                      order.representativeId?.toString() === req.user._id.toString();

        if (!isOwner && !isAdmin && !isAssignedDistributor) {
            return res.status(403).json({ error: 'Not authorized to view this order' });
        }

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Submit chemical order
app.put('/api/chemical-orders/:id/submit', authMiddleware, async (req, res) => {
    try {
        const order = await ChemicalOrder.findOne({
            _id: req.params.id,
            userId: req.user._id
        });

        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        order.status = 'submitted';
        order.submittedAt = new Date();
        order.updatedAt = new Date();
        await order.save();

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update chemical order (admin/distributor)
app.put('/api/chemical-orders/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const order = await ChemicalOrder.findById(req.params.id);
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        // Check distributor access
        if (isDistributor(req.user) && order.representativeId?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Not authorized to edit this order' });
        }

        const { items, subtotal, discount, total, internalNotes, status } = req.body;

        // Track inventory changes if items are being modified
        if (items !== undefined && order.status !== 'cancelled' && order.status !== 'archived') {
            const oldItems = order.items || [];
            try {
                await updateOrderInventory({
                    oldItems,
                    newItems: items,
                    orderId: order._id,
                    orderNumber: order.orderNumber,
                    location: order.pickupLocation || 'main',
                    userId: req.user._id
                });
            } catch (invError) {
                console.error('Inventory update warning:', invError.message);
                // Continue with order update even if inventory tracking fails
            }
        }

        // Update fields if provided
        if (items !== undefined) order.items = items;
        if (subtotal !== undefined) order.subtotal = subtotal;
        if (discount !== undefined) order.discount = discount;
        if (total !== undefined) order.total = total;
        if (internalNotes !== undefined) order.internalNotes = internalNotes;
        if (status !== undefined) order.status = status;

        order.updatedAt = new Date();
        await order.save();

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Get all chemical orders
app.get('/api/admin/chemical-orders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let query = {};
        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        }

        const orders = await ChemicalOrder.find(query)
            .populate('userId', 'name email phone farm')
            .sort({ createdAt: -1 });

        res.json(orders);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Update chemical order status
app.put('/api/admin/chemical-orders/:id/status', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, internalNotes } = req.body;

        const order = await ChemicalOrder.findById(req.params.id);
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        const oldStatus = order.status;

        // Release inventory if order is being cancelled or archived
        if ((status === 'cancelled' || status === 'archived') &&
            oldStatus !== 'cancelled' && oldStatus !== 'archived') {
            try {
                // Release all reserved inventory for this order from whatever
                // location it was reserved against (stamped at reserve time).
                for (const item of order.items || []) {
                    if (item.chemicalId && item.quantity > 0) {
                        await releaseInventory({
                            chemicalId: item.chemicalId,
                            quantity: item.quantity,
                            location: item.location || order.pickupLocation || 'main',
                            orderId: order._id,
                            orderNumber: order.orderNumber,
                            userId: req.user._id,
                            notes: `Order ${status}: inventory released`
                        });
                    }
                }
            } catch (invError) {
                console.error('Inventory release warning:', invError.message);
            }
        }

        order.status = status;
        if (internalNotes) order.internalNotes = internalNotes;

        // Update timestamps based on status
        if (status === 'confirmed') order.confirmedAt = new Date();
        if (status === 'ordered_from_supplier') order.orderedFromSupplierAt = new Date();
        if (status === 'received') order.receivedAt = new Date();
        if (status === 'delivered') order.deliveredAt = new Date();

        order.updatedAt = new Date();
        await order.save();

        // I5: cancel any RupSaleRecords tied to this order when it's cancelled/archived
        if (status === 'cancelled' || status === 'archived') {
            await cancelRupRecordsForOrder(order);
        }

        // Auto-create ledger entry when order is delivered
        if (status === 'delivered' && order.representativeId) {
            const existingEntry = await LedgerEntry.findOne({
                referenceType: 'ChemicalOrder',
                referenceId: order._id,
                category: 'order'
            });

            if (!existingEntry) {
                let costTotalDec = new Decimal(0);
                for (const item of order.items) {
                    if (item.chemicalId) {
                        const chemical = await Chemical.findById(item.chemicalId);
                        if (chemical) {
                            costTotalDec = costTotalDec.plus(
                                new Decimal(item.quantity).times(chemical.costPrice).times(chemical.unitsPerPack || 1)
                            );
                        }
                    } else {
                        costTotalDec = costTotalDec.plus(new Decimal(item.totalPrice || 0));
                    }
                }

                await createLedgerEntry({
                    representativeId: order.representativeId,
                    description: `Order ${order.orderNumber} delivered (${order.items.length} items)`,
                    amount: Number(costTotalDec.toFixed(2)),
                    type: 'debit',
                    category: 'order',
                    referenceType: 'ChemicalOrder',
                    referenceId: order._id,
                    createdBy: req.user._id,
                    notes: `Auto-created on delivery. Order total: $${order.total}`
                });
            }
        }

        res.json(order);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Archive chemical order (admin only) - soft delete for order issues
app.put('/api/chemical-orders/:id/archive', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const order = await ChemicalOrder.findById(req.params.id);
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        if (isDistributor(req.user) && order.representativeId?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Not authorized to archive this order' });
        }

        // Release inventory if not already cancelled/archived
        if (order.status !== 'cancelled' && order.status !== 'archived') {
            try {
                for (const item of order.items || []) {
                    if (item.chemicalId && item.quantity > 0) {
                        await releaseInventory({
                            chemicalId: item.chemicalId,
                            quantity: item.quantity,
                            location: item.location || order.pickupLocation || 'main',
                            orderId: order._id,
                            orderNumber: order.orderNumber,
                            userId: req.user._id,
                            notes: 'Order archived: inventory released'
                        });
                    }
                }
            } catch (invError) {
                console.error('Inventory release warning:', invError.message);
            }
        }

        order.status = 'archived';
        order.updatedAt = new Date();
        await order.save();

        // I5: cancel RupSaleRecords tied to this archived order
        await cancelRupRecordsForOrder(order);

        res.json({ message: 'Order archived successfully', order });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete chemical order permanently (admin only)
app.delete('/api/chemical-orders/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const order = await ChemicalOrder.findById(req.params.id);
        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        if (isDistributor(req.user) && order.representativeId?.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Not authorized to delete this order' });
        }

        // Only allow deletion if order is in draft, archived, or cancelled state
        if (!['draft', 'archived', 'cancelled'].includes(order.status)) {
            return res.status(400).json({ error: 'Can only delete orders that are draft, archived, or cancelled. Please archive the order first.' });
        }

        await ChemicalOrder.deleteOne({ _id: req.params.id });

        res.json({ message: 'Order deleted successfully' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- PRICE & CHEMICAL REQUEST ENDPOINTS ----

// Schema for price requests and chemical requests
const chemicalRequestSchema = new mongoose.Schema({
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    requestType: {
        type: String,
        enum: ['price_match', 'unlisted_product'],
        required: true
    },
    // For price match requests
    productName: String,
    competitorSource: String,
    competitorPrice: Number,
    quantity: Number,
    unit: String,
    // For unlisted product requests
    requestedProduct: String,
    productDescription: String,
    estimatedQuantity: Number,
    // Common fields
    status: {
        type: String,
        enum: ['pending', 'reviewing', 'sourcing', 'quoted', 'fulfilled', 'declined'],
        default: 'pending'
    },
    adminNotes: String,
    supplierQuotes: [{
        supplierName: String,
        price: Number,
        notes: String,
        quotedAt: Date
    }],
    emailTemplate: String, // Generated email for forwarding to suppliers
    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

const CHEMICAL_REQUEST_MONEY_PATHS = {
    'competitorPrice': 4,
    'supplierQuotes.price': 4,
};
chemicalRequestSchema.set('toJSON', { transform: decimalToJSONTransform });
chemicalRequestSchema.pre('validate', function (next) { coerceMoneyFields(this, CHEMICAL_REQUEST_MONEY_PATHS); next(); });

const ChemicalRequest = mongoose.model('ChemicalRequest', chemicalRequestSchema);

// Submit "Found it Cheaper" price match request
app.post('/api/chemical-orders/price-request', authMiddleware, async (req, res) => {
    try {
        const { productName, retailerSource, theirPrice, quantity, unit } = req.body;

        if (!productName || !retailerSource || !theirPrice) {
            return res.status(400).json({ error: 'Product name, source, and price are required' });
        }

        const request = new ChemicalRequest({
            userId: req.user._id,
            requestType: 'price_match',
            productName,
            competitorSource: retailerSource,
            competitorPrice: parseFloat(theirPrice),
            quantity: quantity || 1,
            unit: unit || 'unit',
            status: 'pending'
        });

        await request.save();

        res.status(201).json({
            message: 'Price match request submitted! We will pool orders and negotiate a better price.',
            requestId: request._id
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Request an unlisted chemical - generates email template
app.post('/api/chemical-orders/request-product', authMiddleware, async (req, res) => {
    try {
        const { productName, description, estimatedQuantity, unit } = req.body;

        if (!productName) {
            return res.status(400).json({ error: 'Product name is required' });
        }

        const user = await User.findById(req.user._id).populate('representative', 'name email');

        // Generate email template for suppliers
        const emailTemplate = `Subject: Request for Quote - ${productName}

Dear Supplier,

We are seeking competitive pricing on the following agricultural product:

PRODUCT DETAILS:
- Product: ${productName}
- Description: ${description || 'N/A'}
- Estimated Quantity: ${estimatedQuantity || 'TBD'} ${unit || 'units'}
- Delivery Location: Eastern Colorado

BUYER INFORMATION:
- Farm: ${user.farm?.name || user.name}
- Contact: ${user.name}
- Representative: ${user.representative?.name || 'Acre Profit'}

We are a group purchasing organization pooling orders from multiple farms to achieve volume pricing. Please provide:

1. Your best price per unit
2. Minimum order quantity
3. Availability/lead time
4. Freight terms (delivered vs. pickup)

Please reply to this email or contact us at:
- Email: ${user.representative?.email || 'orders@acreprofit.com'}
- Phone: ${user.phone || ''}

We look forward to your quote.

Best regards,
${user.name}
via Acre Profit Group Purchasing
`;

        const request = new ChemicalRequest({
            userId: req.user._id,
            requestType: 'unlisted_product',
            requestedProduct: productName,
            productDescription: description,
            estimatedQuantity: estimatedQuantity || 0,
            emailTemplate,
            status: 'pending'
        });

        await request.save();

        res.status(201).json({
            message: 'Product request created. Use the email template below to send to suppliers.',
            requestId: request._id,
            emailTemplate,
            instructions: 'Copy this email and send to your preferred suppliers. Forward any quotes to your rep or orders@acreprofit.com'
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get user's chemical requests
app.get('/api/chemical-orders/requests', authMiddleware, async (req, res) => {
    try {
        const requests = await ChemicalRequest.find({ userId: req.user._id })
            .sort({ createdAt: -1 });
        res.json(requests);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Get all chemical requests
app.get('/api/admin/chemical-requests', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const requests = await ChemicalRequest.find()
            .populate('userId', 'name email farm')
            .sort({ createdAt: -1 });
        res.json(requests);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Update chemical request status
app.put('/api/admin/chemical-requests/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, adminNotes, supplierQuote } = req.body;
        const request = await ChemicalRequest.findById(req.params.id);

        if (!request) {
            return res.status(404).json({ error: 'Request not found' });
        }

        if (status) request.status = status;
        if (adminNotes) request.adminNotes = adminNotes;
        if (supplierQuote) {
            request.supplierQuotes.push({
                ...supplierQuote,
                quotedAt: new Date()
            });
        }
        request.updatedAt = new Date();

        await request.save();
        res.json(request);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- USER SUBMITTED CHEMICALS ----
// Chemicals submitted by users to build the database

const userSubmittedChemicalSchema = new mongoose.Schema({
    // Submitted by
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    userName: String,

    // Chemical info
    brandName: { type: String, required: true },
    supplier: { type: String, required: true },
    uom: { type: String, required: true }, // Unit of measure (e.g., "gallon", "lb", "oz", "2.5 gal jug")
    packSize: String, // e.g., "Shuttle (250 gal)", "2x2.5 gal", "50 lb bag"
    costPerUnit: { type: Number, required: true }, // Cost per unit of measure

    // Additional info
    category: {
        type: String,
        enum: ['herbicide', 'fungicide', 'insecticide', 'adjuvant', 'fertilizer', 'seed_treatment', 'other'],
        default: 'herbicide'
    },
    crops: [String], // Which crops it can be used on
    notes: String, // Any additional info

    // Review status
    status: {
        type: String,
        enum: ['pending', 'approved', 'rejected'],
        default: 'pending'
    },
    reviewedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    reviewedAt: Date,
    reviewNotes: String,

    // If approved, link to the Chemical record created
    chemicalId: { type: mongoose.Schema.Types.ObjectId, ref: 'Chemical' },

    createdAt: { type: Date, default: Date.now },
    updatedAt: { type: Date, default: Date.now }
});

const USER_SUBMITTED_CHEMICAL_MONEY_PATHS = {
    'costPerUnit': 4,
};
userSubmittedChemicalSchema.set('toJSON', { transform: decimalToJSONTransform });
userSubmittedChemicalSchema.pre('validate', function (next) { coerceMoneyFields(this, USER_SUBMITTED_CHEMICAL_MONEY_PATHS); next(); });

const UserSubmittedChemical = mongoose.model('UserSubmittedChemical', userSubmittedChemicalSchema);

// Password Reset Token Model
const passwordResetTokenSchema = new mongoose.Schema({
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    token: { type: String, required: true },
    expiresAt: { type: Date, required: true },
    used: { type: Boolean, default: false },
    createdAt: { type: Date, default: Date.now }
});

const PasswordResetToken = mongoose.model('PasswordResetToken', passwordResetTokenSchema);

// Submit a new chemical to the database
app.post('/api/user-chemicals', authMiddleware, async (req, res) => {
    try {
        const { brandName, supplier, uom, packSize, costPerUnit, category, crops, notes } = req.body;

        if (!brandName || !supplier || !uom || !costPerUnit) {
            return res.status(400).json({
                error: 'Brand name, supplier, unit of measure, and cost are required'
            });
        }

        const user = await User.findById(req.user._id);

        const submission = new UserSubmittedChemical({
            userId: req.user._id,
            userName: user ? user.name : 'Unknown',
            brandName,
            supplier,
            uom,
            packSize: packSize || uom,
            costPerUnit: parseFloat(costPerUnit),
            category: category || 'herbicide',
            crops: crops || [],
            notes,
            status: 'pending'
        });

        await submission.save();

        res.status(201).json({
            message: 'Chemical submitted successfully! It is now available in the system.',
            chemical: submission
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get user's submitted chemicals
app.get('/api/user-chemicals', authMiddleware, async (req, res) => {
    try {
        const chemicals = await UserSubmittedChemical.find({ userId: req.user._id })
            .sort({ createdAt: -1 });
        res.json(chemicals);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all submitted chemicals (for use in ordering - shows all approved + user's own)
app.get('/api/user-chemicals/available', authMiddleware, async (req, res) => {
    try {
        // Get approved chemicals and user's own submissions
        const chemicals = await UserSubmittedChemical.find({
            $or: [
                { status: 'approved' },
                { userId: req.user._id }
            ]
        })
        .sort({ brandName: 1 });

        res.json(chemicals);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all user-submitted chemicals (admin view)
app.get('/api/admin/user-chemicals', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status } = req.query;
        let query = {};

        if (status) query.status = status;

        const chemicals = await UserSubmittedChemical.find(query)
            .populate('userId', 'name email farm')
            .populate('reviewedBy', 'name')
            .sort({ createdAt: -1 });

        res.json(chemicals);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Review/approve user-submitted chemical
app.put('/api/admin/user-chemicals/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, reviewNotes, addToDatabase } = req.body;
        const submission = await UserSubmittedChemical.findById(req.params.id);

        if (!submission) {
            return res.status(404).json({ error: 'Submission not found' });
        }

        submission.status = status;
        submission.reviewedBy = req.user._id;
        submission.reviewedAt = new Date();
        submission.reviewNotes = reviewNotes;
        submission.updatedAt = new Date();

        // If approved and addToDatabase is true, create a Chemical record
        if (status === 'approved' && addToDatabase) {
            const chemical = new Chemical({
                productName: submission.brandName,
                sourceSupplier: submission.supplier,
                packSize: submission.packSize,
                unit: submission.uom,
                costPrice: submission.costPerUnit,
                sellPrice: submission.costPerUnit, // Can be adjusted by admin
                category: submission.category,
                crops: submission.crops,
                notes: `User-submitted by ${submission.userName}. ${submission.notes || ''}`,
                isActive: true,
                availableForOrder: true,
                createdBy: req.user._id
            });

            await chemical.save();
            submission.chemicalId = chemical._id;
        }

        await submission.save();
        res.json(submission);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete user-submitted chemical (user can delete their own, admin can delete any)
app.delete('/api/user-chemicals/:id', authMiddleware, async (req, res) => {
    try {
        const submission = await UserSubmittedChemical.findById(req.params.id);

        if (!submission) {
            return res.status(404).json({ error: 'Submission not found' });
        }

        // Check if user owns this or is admin/distributor
        if (submission.userId.toString() !== req.user._id.toString() &&
            !isAdminLevel(req.user)) {
            return res.status(403).json({ error: 'Not authorized to delete this submission' });
        }

        await UserSubmittedChemical.findByIdAndDelete(req.params.id);
        res.json({ message: 'Chemical submission deleted' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- LEDGER ROUTES ----

// Get ledger entries
app.get('/api/admin/ledger', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { repId, startDate, endDate, category } = req.query;
        let query = {};

        if (req.user.role === 'superadmin') {
            if (repId) query.representativeId = repId;
        } else {
            query.representativeId = req.user._id;
        }

        if (category) query.category = category;
        if (startDate || endDate) {
            query.date = {};
            if (startDate) query.date.$gte = new Date(startDate);
            if (endDate) query.date.$lte = new Date(endDate);
        }

        const entries = await LedgerEntry.find(query)
            .populate('representativeId', 'name email')
            .populate('createdBy', 'name')
            .sort({ date: -1, createdAt: -1 });

        res.json(entries);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get balance summary per rep
app.get('/api/admin/ledger/summary', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        let repFilter = {};

        if (isDistributor(req.user)) {
            repFilter = { _id: req.user._id };
        } else {
            repFilter = { role: { $in: ['admin', 'distributor', 'superadmin', 'partner'] } };
        }

        const reps = await User.find(repFilter).select('name email role');

        const summaries = [];
        for (const rep of reps) {
            const lastEntry = await LedgerEntry.findOne({ representativeId: rep._id })
                .sort({ date: -1, createdAt: -1 });

            const totalDebits = await LedgerEntry.aggregate([
                { $match: { representativeId: rep._id, type: 'debit' } },
                { $group: { _id: null, total: { $sum: '$amount' } } }
            ]);

            const totalCredits = await LedgerEntry.aggregate([
                { $match: { representativeId: rep._id, type: 'credit' } },
                { $group: { _id: null, total: { $sum: '$amount' } } }
            ]);

            summaries.push({
                rep: { _id: rep._id, name: rep.name, email: rep.email },
                balance: lastEntry ? lastEntry.runningBalance : 0,
                totalDebits: totalDebits[0]?.total || 0,
                totalCredits: totalCredits[0]?.total || 0,
                entryCount: await LedgerEntry.countDocuments({ representativeId: rep._id })
            });
        }

        res.json(summaries);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create manual ledger entry (superadmin only for financial entries)
app.post('/api/admin/ledger', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { representativeId, description, amount, type, category, notes } = req.body;

        // Non-superadmin users cannot create ledger entries that change amounts
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can create ledger entries. Use the note endpoint to add notes.' });
        }

        if (!description || !amount || !type) {
            return res.status(400).json({ error: 'Description, amount, and type are required' });
        }

        let targetRepId = representativeId;
        if (isDistributor(req.user)) {
            targetRepId = req.user._id;
        }

        if (!targetRepId) {
            return res.status(400).json({ error: 'Representative ID is required' });
        }

        const entry = await createLedgerEntry({
            representativeId: targetRepId,
            description,
            amount: Math.abs(amount),
            type,
            category: category || 'adjustment',
            referenceType: 'Manual',
            createdBy: req.user._id,
            notes
        });

        const populated = await LedgerEntry.findById(entry._id)
            .populate('representativeId', 'name email')
            .populate('createdBy', 'name');

        res.status(201).json(populated);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update ledger entry note only (any admin/distributor)
app.put('/api/admin/ledger/:id/note', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { notes } = req.body;

        const entry = await LedgerEntry.findById(req.params.id);
        if (!entry) {
            return res.status(404).json({ error: 'Ledger entry not found' });
        }

        // Only update the notes field - no financial data changes allowed
        entry.notes = notes || '';
        await entry.save();

        const populated = await LedgerEntry.findById(entry._id)
            .populate('representativeId', 'name email')
            .populate('createdBy', 'name');

        res.json(populated);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update ledger entry fully (superadmin only) - can change amount, type, description, notes, category
app.put('/api/admin/ledger/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can edit ledger entries' });
        }

        const { description, amount, type, category, notes } = req.body;
        const entry = await LedgerEntry.findById(req.params.id);
        if (!entry) {
            return res.status(404).json({ error: 'Ledger entry not found' });
        }

        // Update fields
        if (description !== undefined) entry.description = description;
        if (amount !== undefined) entry.amount = Math.abs(amount);
        if (type !== undefined) entry.type = type;
        if (category !== undefined) entry.category = category;
        if (notes !== undefined) entry.notes = notes;

        await entry.save();

        // Recalculate running balances for all entries for this rep from this entry forward
        const allEntries = await LedgerEntry.find({ representativeId: entry.representativeId })
            .sort({ date: 1, createdAt: 1 });

        let runningBalance = 0;
        for (const e of allEntries) {
            const balanceChange = e.type === 'debit' ? e.amount : -e.amount;
            runningBalance = Math.round((runningBalance + balanceChange) * 100) / 100;
            if (e.runningBalance !== runningBalance) {
                e.runningBalance = runningBalance;
                await e.save();
            }
        }

        const populated = await LedgerEntry.findById(entry._id)
            .populate('representativeId', 'name email')
            .populate('createdBy', 'name');

        res.json(populated);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ PURCHASE ORDER ENDPOINTS ============

// Get all purchase orders
app.get('/api/admin/purchase-orders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, supplier, paymentStatus } = req.query;
        let query = {};

        if (status) query.status = status;
        if (supplier) query['supplier.name'] = new RegExp(supplier, 'i');
        if (paymentStatus) query.paymentStatus = paymentStatus;

        const purchaseOrders = await PurchaseOrder.find(query)
            .populate('createdBy', 'name email')
            .populate('updatedBy', 'name email')
            .populate('paidBy', 'name email')
            .sort({ orderDate: -1 });

        // For each PO, calculate current distribution (who's holding what)
        const enriched = await Promise.all(purchaseOrders.map(async (po) => {
            const poObj = po.toObject();
            const itemsWithDistribution = await Promise.all((poObj.items || []).map(async (item) => {
                if (!item.chemicalId) return { ...item, distribution: [] };

                // Find all inventory locations for this chemical
                const invRecords = await Inventory.find({ chemicalId: item.chemicalId })
                    .populate('distributorId', 'name');

                const distribution = invRecords
                    .filter(inv => (inv.quantityOnHand || 0) > 0)
                    .map(inv => ({
                        distributor: inv.distributorId?.name || 'Unassigned',
                        location: inv.location,
                        quantity: inv.quantityOnHand,
                        value: Math.round((inv.quantityOnHand * item.pricePerUnit) * 100) / 100
                    }));

                return { ...item, distribution };
            }));
            poObj.items = itemsWithDistribution;
            return poObj;
        }));

        res.json(enriched);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single purchase order with splits
app.get('/api/admin/purchase-orders/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const po = await PurchaseOrder.findById(req.params.id)
            .populate('createdBy', 'name email')
            .populate('updatedBy', 'name email');

        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        // Get all splits for this PO
        const splits = await PurchaseOrderSplit.find({ purchaseOrderId: po._id })
            .populate('distributorId', 'name email')
            .sort({ splitCode: 1 });

        res.json({ purchaseOrder: po, splits });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create purchase order
app.post('/api/admin/purchase-orders', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { supplier, items, freight, otherFees, superAdminFee, expectedDeliveryDate, deliveryLocation, notes } = req.body;

        // Generate PO number
        const poNumber = await generatePONumber();

        // Calculate item totals and remaining quantities
        const processedItems = items.map(item => ({
            ...item,
            totalPrice: Math.round((item.quantityOrdered * item.pricePerUnit) * 100) / 100,
            quantityAllocated: 0,
            quantityRemaining: item.quantityOrdered
        }));

        // Calculate totals (superAdminFee only if user is superadmin)
        const subtotal = Number(processedItems.reduce((sum, item) => sum.plus(new Decimal(item.totalPrice || 0)), new Decimal(0)).toFixed(2));
        const adminFee = req.user.role === 'superadmin' ? (superAdminFee || 0) : 0;
        const totalCost = subtotal + (freight || 0) + (otherFees || 0) + adminFee;

        const purchaseOrder = new PurchaseOrder({
            poNumber,
            supplier,
            items: processedItems,
            subtotal: Number(new Decimal(subtotal).toFixed(2)),
            freight: freight || 0,
            otherFees: otherFees || 0,
            superAdminFee: adminFee,
            totalCost: Number(new Decimal(totalCost).toFixed(2)),
            expectedDeliveryDate,
            deliveryLocation,
            notes,
            createdBy: req.user._id,
            updatedBy: req.user._id
        });

        await purchaseOrder.save();

        const populated = await PurchaseOrder.findById(purchaseOrder._id)
            .populate('createdBy', 'name email');

        res.status(201).json(populated);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update purchase order (general info and status)
app.put('/api/admin/purchase-orders/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { supplier, expectedDeliveryDate, deliveryLocation, bolNumber, trackingInfo, notes, internalNotes, status, superAdminFee } = req.body;

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        // Update allowed fields
        if (supplier) po.supplier = supplier;
        if (expectedDeliveryDate !== undefined) po.expectedDeliveryDate = expectedDeliveryDate;
        if (deliveryLocation !== undefined) po.deliveryLocation = deliveryLocation;
        if (bolNumber !== undefined) po.bolNumber = bolNumber;
        if (trackingInfo !== undefined) po.trackingInfo = trackingInfo;
        if (notes !== undefined) po.notes = notes;
        if (internalNotes !== undefined) po.internalNotes = internalNotes;
        if (status) {
            po.status = status;
            if (status === 'received') po.receivedDate = new Date();
        }

        // Super admin fee (only superadmin can set)
        if (superAdminFee !== undefined && req.user.role === 'superadmin') {
            po.superAdminFee = superAdminFee;
            // Recalculate total
            po.totalCost = (po.subtotal || 0) + (po.freight || 0) + (po.otherFees || 0) + superAdminFee;
        }

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();

        await po.save();

        const populated = await PurchaseOrder.findById(po._id)
            .populate('createdBy', 'name email')
            .populate('updatedBy', 'name email');

        res.json(populated);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update purchase order item price (key feature!)
app.put('/api/admin/purchase-orders/:id/items/:itemIndex/price', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { pricePerUnit } = req.body;
        const itemIndex = parseInt(req.params.itemIndex, 10);

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        if (itemIndex < 0 || itemIndex >= po.items.length) {
            return res.status(400).json({ error: 'Invalid item index' });
        }

        // Update the price
        po.items[itemIndex].pricePerUnit = pricePerUnit;
        po.items[itemIndex].totalPrice = Math.round((po.items[itemIndex].quantityOrdered * pricePerUnit) * 100) / 100;

        // Recalculate totals
        const subtotal = Number(po.items.reduce((sum, item) => sum.plus(new Decimal(item.totalPrice || 0)), new Decimal(0)).toFixed(2));
        po.subtotal = Number(new Decimal(subtotal).toFixed(2));
        po.totalCost = Math.round((subtotal + po.freight + po.otherFees) * 100) / 100;

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();

        await po.save();

        res.json({ message: 'Price updated', purchaseOrder: po });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update purchase order item quantity
app.put('/api/admin/purchase-orders/:id/items/:itemIndex/quantity', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { quantityOrdered } = req.body;
        const itemIndex = parseInt(req.params.itemIndex, 10);

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        if (itemIndex < 0 || itemIndex >= po.items.length) {
            return res.status(400).json({ error: 'Invalid item index' });
        }

        const item = po.items[itemIndex];

        // Ensure new quantity >= allocated quantity
        if (quantityOrdered < item.quantityAllocated) {
            return res.status(400).json({
                error: `Cannot reduce below allocated quantity (${item.quantityAllocated})`
            });
        }

        // Update the quantity
        item.quantityOrdered = quantityOrdered;
        item.totalPrice = Math.round((quantityOrdered * item.pricePerUnit) * 100) / 100;
        item.quantityRemaining = quantityOrdered - item.quantityAllocated;

        // Recalculate totals
        const subtotal = Number(po.items.reduce((sum, i) => sum.plus(new Decimal(i.totalPrice || 0)), new Decimal(0)).toFixed(2));
        po.subtotal = Number(new Decimal(subtotal).toFixed(2));
        po.totalCost = Math.round((subtotal + po.freight + po.otherFees) * 100) / 100;

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();

        await po.save();

        res.json({ message: 'Quantity updated', purchaseOrder: po });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Add item to purchase order
app.post('/api/admin/purchase-orders/:id/items', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { productName, chemicalId, description, packSize, unit, quantityOrdered, pricePerUnit } = req.body;

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        const newItem = {
            productName,
            chemicalId,
            description,
            packSize,
            unit,
            quantityOrdered,
            pricePerUnit,
            totalPrice: Math.round((quantityOrdered * pricePerUnit) * 100) / 100,
            quantityAllocated: 0,
            quantityRemaining: quantityOrdered
        };

        po.items.push(newItem);

        // Recalculate totals
        const subtotal = Number(po.items.reduce((sum, item) => sum.plus(new Decimal(item.totalPrice || 0)), new Decimal(0)).toFixed(2));
        po.subtotal = Number(new Decimal(subtotal).toFixed(2));
        po.totalCost = Math.round((subtotal + po.freight + po.otherFees) * 100) / 100;

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();

        await po.save();

        res.json({ message: 'Item added', purchaseOrder: po });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete item from purchase order
app.delete('/api/admin/purchase-orders/:id/items/:itemIndex', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const itemIndex = parseInt(req.params.itemIndex, 10);

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        if (itemIndex < 0 || itemIndex >= po.items.length) {
            return res.status(400).json({ error: 'Invalid item index' });
        }

        // Check if item has allocations
        if (po.items[itemIndex].quantityAllocated > 0) {
            return res.status(400).json({
                error: 'Cannot delete item with allocations. Remove splits first.'
            });
        }

        po.items.splice(itemIndex, 1);

        // Recalculate totals
        const subtotal = Number(po.items.reduce((sum, item) => sum.plus(new Decimal(item.totalPrice || 0)), new Decimal(0)).toFixed(2));
        po.subtotal = Number(new Decimal(subtotal).toFixed(2));
        po.totalCost = Math.round((subtotal + po.freight + po.otherFees) * 100) / 100;

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();

        await po.save();

        res.json({ message: 'Item deleted', purchaseOrder: po });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ PURCHASE ORDER SPLIT ENDPOINTS ============

// Get distributors for split dropdown
app.get('/api/admin/distributors', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const distributors = await User.find({
            role: { $in: ['admin', 'distributor', 'partner'] }
        }).select('name email role').sort({ name: 1 });

        // Enrich with inventory value, order count, customer count
        const enriched = await Promise.all(distributors.map(async (d) => {
            const dObj = d.toObject();

            // Inventory value: sum of (quantityOnHand * averageCost) for this distributor
            const inventory = await Inventory.find({ distributorId: d._id });
            dObj.inventoryValue = inventory.reduce((sum, inv) => {
                return sum + ((inv.quantityOnHand || 0) * (inv.averageCost || inv.lastCost || 0));
            }, 0);
            dObj.inventoryItems = inventory.filter(i => (i.quantityOnHand || 0) > 0).length;

            // Orders: count orders where representativeId = this distributor
            const orderCount = await Order.countDocuments({ representativeId: d._id });
            const chemOrderCount = await ChemicalOrder.countDocuments({ representativeId: d._id });
            dObj.orderCount = orderCount + chemOrderCount;

            // Customers: count users with this distributor as representative
            dObj.customerCount = await User.countDocuments({
                role: 'customer',
                $or: [
                    { representative: d._id },
                    { representativeId: d._id }
                ]
            });

            return dObj;
        }));

        res.json(enriched);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ DISTRIBUTOR SETTLEMENTS ============
// List all settlement entries + the net "who owes whom" per distributor pair.
app.get('/api/admin/settlements', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const entries = await DistributorSettlement.find()
            .populate('fromDistributorId', 'name')
            .populate('toDistributorId', 'name')
            .sort({ date: -1 })
            .lean();

        // Net per unordered pair, computed from a's perspective (a = lexically
        // smaller id). +amount when value flowed a->b, -amount when b->a.
        const pairs = {};
        for (const e of entries) {
            const fromId = (e.fromDistributorId?._id || e.fromDistributorId || '').toString();
            const toId = (e.toDistributorId?._id || e.toDistributorId || '').toString();
            if (!fromId || !toId) continue;
            const fromName = e.fromDistributorId?.name || e.fromName || 'Unknown';
            const toName = e.toDistributorId?.name || e.toName || 'Unknown';
            const [a, b] = [fromId, toId].sort();
            const key = `${a}|${b}`;
            if (!pairs[key]) {
                pairs[key] = {
                    aId: a, bId: b,
                    aName: a === fromId ? fromName : toName,
                    bName: b === fromId ? fromName : toName,
                    net: 0
                };
            }
            const amt = Number(e.amount || 0);
            pairs[key].net += (fromId === a ? amt : -amt);
        }

        const balances = Object.values(pairs).map(p => {
            const net = Number(new Decimal(p.net).toFixed(2));
            // net > 0 => b owes a; net < 0 => a owes b; 0 => settled.
            let owedBy = null, owedTo = null;
            if (net > 0) { owedBy = p.bName; owedTo = p.aName; }
            else if (net < 0) { owedBy = p.aName; owedTo = p.bName; }
            return { aId: p.aId, bId: p.bId, aName: p.aName, bName: p.bName, net, owedBy, owedTo, amount: Math.abs(net), settled: net === 0 };
        }).sort((x, y) => y.amount - x.amount);

        res.json({ entries, balances });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create a settlement entry.
app.post('/api/admin/settlements', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { fromDistributorId, toDistributorId, amount, date, category, description } = req.body;
        if (!fromDistributorId || !toDistributorId) return res.status(400).json({ error: 'From and to distributors are required.' });
        if (fromDistributorId === toDistributorId) return res.status(400).json({ error: 'From and to must be different distributors.' });
        const amt = Number(amount);
        if (!(amt > 0)) return res.status(400).json({ error: 'Amount must be a positive number.' });
        const [from, to] = await Promise.all([
            User.findById(fromDistributorId).select('name'),
            User.findById(toDistributorId).select('name')
        ]);
        if (!from || !to) return res.status(404).json({ error: 'Distributor not found.' });

        const entry = await DistributorSettlement.create({
            fromDistributorId, fromName: from.name,
            toDistributorId, toName: to.name,
            amount: amt,
            date: date ? new Date(date) : new Date(),
            category: ['transfer', 'payment', 'adjustment'].includes(category) ? category : 'transfer',
            description: description || '',
            createdBy: req.user._id
        });
        res.status(201).json(entry);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Edit a settlement entry.
app.put('/api/admin/settlements/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const entry = await DistributorSettlement.findById(req.params.id);
        if (!entry) return res.status(404).json({ error: 'Settlement entry not found.' });
        const { fromDistributorId, toDistributorId, amount, date, category, description } = req.body;

        const newFrom = fromDistributorId || entry.fromDistributorId.toString();
        const newTo = toDistributorId || entry.toDistributorId.toString();
        if (newFrom === newTo) return res.status(400).json({ error: 'From and to must be different distributors.' });

        if (amount !== undefined) {
            const amt = Number(amount);
            if (!(amt > 0)) return res.status(400).json({ error: 'Amount must be a positive number.' });
            entry.amount = amt;
        }
        if (fromDistributorId) {
            const from = await User.findById(fromDistributorId).select('name');
            if (!from) return res.status(404).json({ error: 'From distributor not found.' });
            entry.fromDistributorId = fromDistributorId; entry.fromName = from.name;
        }
        if (toDistributorId) {
            const to = await User.findById(toDistributorId).select('name');
            if (!to) return res.status(404).json({ error: 'To distributor not found.' });
            entry.toDistributorId = toDistributorId; entry.toName = to.name;
        }
        if (date) entry.date = new Date(date);
        if (category && ['transfer', 'payment', 'adjustment'].includes(category)) entry.category = category;
        if (description !== undefined) entry.description = description;
        entry.updatedAt = new Date();
        await entry.save();
        res.json(entry);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete a settlement entry.
app.delete('/api/admin/settlements/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const entry = await DistributorSettlement.findByIdAndDelete(req.params.id);
        if (!entry) return res.status(404).json({ error: 'Settlement entry not found.' });
        res.json({ message: 'Entry deleted' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create a split (allocate portion of PO to a distributor)
app.post('/api/admin/purchase-orders/:id/splits', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { distributorId, items, freightAllocation, notes } = req.body;

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        const distributor = await User.findById(distributorId);
        if (!distributor) {
            return res.status(404).json({ error: 'Distributor not found' });
        }

        // Validate allocations don't exceed available quantities
        for (const splitItem of items) {
            const poItem = po.items[splitItem.originalItemIndex];
            if (!poItem) {
                return res.status(400).json({ error: `Invalid item index: ${splitItem.originalItemIndex}` });
            }

            const availableQty = poItem.quantityOrdered - poItem.quantityAllocated;
            if (splitItem.quantityAllocated > availableQty) {
                return res.status(400).json({
                    error: `Cannot allocate ${splitItem.quantityAllocated} of ${poItem.productName}. Only ${availableQty} available.`
                });
            }
        }

        // Generate split code (A, B, C, ...)
        const existingSplits = await PurchaseOrderSplit.countDocuments({ purchaseOrderId: po._id });
        const splitCode = String.fromCharCode(65 + existingSplits); // A=65, B=66, etc.

        // Process split items
        const processedItems = items.map(item => {
            const poItem = po.items[item.originalItemIndex];
            return {
                productName: poItem.productName,
                chemicalId: poItem.chemicalId,
                packSize: poItem.packSize,
                unit: poItem.unit,
                quantityAllocated: item.quantityAllocated,
                pricePerUnit: item.pricePerUnit || poItem.pricePerUnit,
                totalPrice: Math.round((item.quantityAllocated * (item.pricePerUnit || poItem.pricePerUnit)) * 100) / 100,
                originalItemIndex: item.originalItemIndex
            };
        });

        const subtotal = Number(processedItems.reduce((sum, item) => sum.plus(new Decimal(item.totalPrice || 0)), new Decimal(0)).toFixed(2));

        const split = new PurchaseOrderSplit({
            purchaseOrderId: po._id,
            poNumber: po.poNumber,
            distributorId,
            distributorName: distributor.name,
            splitCode,
            items: processedItems,
            subtotal: Number(new Decimal(subtotal).toFixed(2)),
            freightAllocation: freightAllocation || 0,
            totalCost: Number(new Decimal(subtotal).plus(freightAllocation || 0).toFixed(2)),
            notes,
            createdBy: req.user._id
        });

        await split.save();

        // Update PO item allocated quantities
        for (const splitItem of items) {
            po.items[splitItem.originalItemIndex].quantityAllocated += splitItem.quantityAllocated;
            po.items[splitItem.originalItemIndex].quantityRemaining =
                po.items[splitItem.originalItemIndex].quantityOrdered -
                po.items[splitItem.originalItemIndex].quantityAllocated;
        }

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();
        await po.save();

        const populated = await PurchaseOrderSplit.findById(split._id)
            .populate('distributorId', 'name email');

        res.status(201).json({ split: populated, purchaseOrder: po });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update split status
app.put('/api/admin/purchase-order-splits/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, deliveryDate, deliveryLocation, receivedBy, notes } = req.body;

        const split = await PurchaseOrderSplit.findById(req.params.id);
        if (!split) {
            return res.status(404).json({ error: 'Split not found' });
        }

        if (status) split.status = status;
        if (deliveryDate !== undefined) split.deliveryDate = deliveryDate;
        if (deliveryLocation !== undefined) split.deliveryLocation = deliveryLocation;
        if (receivedBy !== undefined) split.receivedBy = receivedBy;
        if (notes !== undefined) split.notes = notes;

        split.updatedAt = new Date();
        await split.save();

        res.json(split);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete split (unallocate items back to PO)
app.delete('/api/admin/purchase-order-splits/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const split = await PurchaseOrderSplit.findById(req.params.id);
        if (!split) {
            return res.status(404).json({ error: 'Split not found' });
        }

        // Don't allow deletion if already shipped/delivered
        if (['shipped', 'delivered', 'invoiced', 'paid'].includes(split.status)) {
            return res.status(400).json({
                error: 'Cannot delete split that has been shipped, delivered, invoiced, or paid'
            });
        }

        // Return quantities to PO
        const po = await PurchaseOrder.findById(split.purchaseOrderId);
        if (po) {
            for (const splitItem of split.items) {
                if (splitItem.originalItemIndex !== undefined && po.items[splitItem.originalItemIndex]) {
                    po.items[splitItem.originalItemIndex].quantityAllocated -= splitItem.quantityAllocated;
                    po.items[splitItem.originalItemIndex].quantityRemaining =
                        po.items[splitItem.originalItemIndex].quantityOrdered -
                        po.items[splitItem.originalItemIndex].quantityAllocated;
                }
            }
            po.updatedAt = new Date();
            await po.save();
        }

        await PurchaseOrderSplit.findByIdAndDelete(split._id);

        res.json({ message: 'Split deleted and quantities returned to purchase order' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all splits for a distributor
app.get('/api/admin/distributor-splits/:distributorId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const splits = await PurchaseOrderSplit.find({ distributorId: req.params.distributorId })
            .populate('purchaseOrderId', 'poNumber supplier status')
            .sort({ createdAt: -1 });

        res.json(splits);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- PRODUCTS ROUTE (with units sold) ----

app.get('/api/admin/products', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { search, category } = req.query;
        let query = {};

        if (search) {
            const searchRegex = new RegExp(search, 'i');
            query.$or = [
                { productName: searchRegex },
                { sourceSupplier: searchRegex }
            ];
        }
        if (category) query.category = category;

        const chemicals = await Chemical.find(query)
            .populate('createdBy', 'name email')
            .sort({ productName: 1, packSize: 1 });

        // Aggregate units sold per chemical from non-cancelled orders
        const salesData = await ChemicalOrder.aggregate([
            { $match: { status: { $nin: ['cancelled', 'draft'] } } },
            { $unwind: '$items' },
            { $group: {
                _id: '$items.chemicalId',
                unitsSold: { $sum: '$items.quantity' },
                totalRevenue: { $sum: '$items.totalPrice' }
            }}
        ]);

        const salesMap = {};
        for (const s of salesData) {
            if (s._id) salesMap[s._id.toString()] = { unitsSold: s.unitsSold, totalRevenue: s.totalRevenue };
        }

        const products = chemicals.map(c => ({
            _id: c._id,
            productName: c.productName,
            sourceSupplier: c.sourceSupplier,
            category: c.category,
            packSize: c.packSize,
            unit: c.unit,
            unitsPerPack: c.unitsPerPack,
            costPrice: serializeMoney(c.costPrice),
            adminPrice: serializeMoney(c.adminPrice),
            adminMargin: c.adminMargin,
            sellPrice: serializeMoney(c.sellPrice),
            margin: c.margin,
            activeIngredients: c.activeIngredients,
            isActive: c.isActive,
            availableForOrder: c.availableForOrder,
            notes: c.notes,
            createdBy: c.createdBy,
            createdAt: c.createdAt,
            unitsSold: salesMap[c._id.toString()]?.unitsSold || 0,
            totalRevenue: salesMap[c._id.toString()]?.totalRevenue || 0
        }));

        res.json(products);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- BULK PRICE ADJUSTMENT ----
// Two operations:
//   - 'percent':    newPrice = oldPrice * (1 + pct/100)        (e.g. +7% across the board)
//   - 'margin_cut': newPrice = costPrice + (1 - pct/100) * (oldPrice - costPrice)
//                   e.g. "25% off the margin" discounts the sell by 25% of (sell - cost),
//                   keeping cost coverage intact.
//
// Two-step flow: preview=true first to get the changeset, then preview=false to commit.
// Both responses return the full list of {productId, name, oldPrice, newPrice, delta,
// skipped?, skipReason?}. Products with sellPrice <= 0 are skipped silently (no retail
// set). For 'margin_cut', products with costPrice <= 0 or sell <= cost are skipped with
// a reason so the UI can show why.
//
// `exclude` is an array of case-insensitive substrings matched against productName —
// any match keeps that product out of the operation. Used for "all except Hydrovant" etc.
app.post('/api/admin/products/bulk-adjust-prices', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { percentage, preview = true, operation = 'percent', exclude = [] } = req.body || {};
        const pct = Number(percentage);
        if (!isFinite(pct)) {
            return res.status(400).json({ error: 'percentage must be a number (e.g. 7 for +7%)' });
        }
        if (operation !== 'percent' && operation !== 'margin_cut') {
            return res.status(400).json({ error: `operation must be 'percent' or 'margin_cut'` });
        }
        if (operation === 'percent' && pct <= -100) {
            return res.status(400).json({ error: 'percent operation requires percentage > -100' });
        }
        if (operation === 'margin_cut' && (pct < 0 || pct > 100)) {
            return res.status(400).json({ error: 'margin_cut operation requires percentage between 0 and 100' });
        }

        // Normalize exclude list to lowercase substrings for case-insensitive match.
        const excludeTerms = (Array.isArray(exclude) ? exclude : [])
            .map(s => String(s || '').trim().toLowerCase())
            .filter(Boolean);

        const chemicals = await Chemical.find({ sellPrice: { $gt: 0 } })
            .select('_id productName sellPrice costPrice unit packSize');

        const changes = [];
        chemicals.forEach(c => {
            const oldPrice = Number(c.sellPrice) || 0;
            const name = c.productName || '';
            const lower = name.toLowerCase();
            const matched = excludeTerms.find(t => lower.includes(t));
            if (matched) {
                changes.push({
                    productId: c._id, productName: name,
                    unit: c.unit || null, packSize: c.packSize || null,
                    oldPrice, newPrice: oldPrice, delta: 0,
                    skipped: true, skipReason: `excluded (matched "${matched}")`
                });
                return;
            }

            let newPrice;
            if (operation === 'percent') {
                newPrice = oldPrice * (1 + pct / 100);
            } else { // margin_cut
                const cost = Number(c.costPrice) || 0;
                if (cost <= 0) {
                    changes.push({
                        productId: c._id, productName: name,
                        unit: c.unit || null, packSize: c.packSize || null,
                        oldPrice, newPrice: oldPrice, delta: 0,
                        skipped: true, skipReason: 'no cost on file — margin undefined'
                    });
                    return;
                }
                if (oldPrice <= cost) {
                    changes.push({
                        productId: c._id, productName: name,
                        unit: c.unit || null, packSize: c.packSize || null,
                        oldPrice, newPrice: oldPrice, delta: 0,
                        skipped: true, skipReason: 'sell <= cost — no margin to cut'
                    });
                    return;
                }
                newPrice = cost + (1 - pct / 100) * (oldPrice - cost);
            }

            newPrice = Math.round(newPrice * 100) / 100;
            changes.push({
                productId: c._id, productName: name,
                unit: c.unit || null, packSize: c.packSize || null,
                oldPrice, newPrice,
                delta: Math.round((newPrice - oldPrice) * 100) / 100
            });
        });

        const applicable = changes.filter(c => !c.skipped);
        const skipped = changes.length - applicable.length;

        if (preview) {
            return res.json({
                preview: true,
                operation, percentage: pct,
                count: applicable.length,
                skippedCount: skipped,
                changes
            });
        }

        if (applicable.length > 0) {
            const ops = applicable.map(c => ({
                updateOne: {
                    filter: { _id: c.productId },
                    update: { $set: { sellPrice: c.newPrice } }
                }
            }));
            await Chemical.bulkWrite(ops, { ordered: false });
        }

        res.json({
            preview: false,
            operation, percentage: pct,
            count: applicable.length,
            skippedCount: skipped,
            appliedBy: req.user.name || req.user.email,
            appliedAt: new Date().toISOString(),
            changes
        });
    } catch (error) {
        console.error('[bulk-adjust-prices] error:', error);
        res.status(500).json({ error: error.message });
    }
});

// ---- SPRAY PROGRAM CALCULATOR ROUTES ----

// Helper: Convert hardcoded sprayPrograms to program format
const convertHardcodedToPrograms = () => {
    const programs = [];
    for (const [cropKey, cropPrograms] of Object.entries(sprayPrograms)) {
        for (const [programKey, programData] of Object.entries(cropPrograms)) {
            // Build chemicals list for restriction generation
            const chemList = programData.chemicals.map(chem => ({
                productName: chem.name,
                suggestedRate: chem.defaultRate,
                rateUnit: chem.rateUnit,
                packSize: chem.packageSize,
                unit: chem.packageUnit,
                isAdjuvant: chem.isAdjuvant || false
            }));

            // Auto-generate restrictions from the chemicals in this template
            const generated = generateRecipeRestrictions(chemList);

            programs.push({
                _id: `template-${cropKey}-${programKey}`,
                name: programData.name,
                description: programData.description,
                crop: cropKey,
                type: 'template',
                isPublic: true,
                isTemplate: true,
                groundType: generated.groundType,
                rotationRestrictions: generated.rotationRestrictions,
                grazingRestrictions: generated.grazingRestrictions,
                applications: [{
                    name: programData.name,
                    chemicals: chemList
                }]
            });
        }
    }
    return programs;
};

// GET all programs — merge hardcoded templates + MongoDB custom/suggestion programs
// Auth: all logged-in roles
app.get('/api/spray-programs', authMiddleware, async (req, res) => {
    try {
        const { crop, type } = req.query;
        const userId = req.user._id;
        const userRole = req.user.role;

        // 1. Get hardcoded templates
        let templatePrograms = convertHardcodedToPrograms();
        if (crop) {
            templatePrograms = templatePrograms.filter(p => p.crop === crop);
        }

        // 2. Build MongoDB query
        let dbQuery = {};

        if (isAdminLevel(req.user)) {
            // Admins see all MongoDB programs
            if (crop) dbQuery.crop = crop;
            if (type && type !== 'template') dbQuery.type = type;
        } else {
            // Regular users see: public programs OR their own programs
            dbQuery.$or = [
                { isPublic: true },
                { createdBy: userId }
            ];
            if (crop) dbQuery.crop = crop;
            if (type && type !== 'template') dbQuery.type = type;
        }

        const dbPrograms = await SprayProgram.find(dbQuery)
            .populate('createdBy', 'name email')
            .sort({ crop: 1, name: 1 });

        // 3. Merge and return
        // Filter templates if specific type requested
        let allPrograms = [];
        if (!type || type === 'template') {
            allPrograms = [...templatePrograms];
        }
        if (!type || type !== 'template') {
            allPrograms = [...allPrograms, ...dbPrograms.map(p => p.toObject())];
        }

        res.json({
            programs: allPrograms,
            counts: {
                templates: templatePrograms.length,
                database: dbPrograms.length,
                total: allPrograms.length
            }
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get user's custom programs only
app.get('/api/spray-programs/my', authMiddleware, async (req, res) => {
    try {
        const programs = await SprayProgram.find({
            createdBy: req.user._id
        }).sort({ createdAt: -1 });

        res.json(programs);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single program with chemical details
app.get('/api/spray-programs/:id', authMiddleware, async (req, res) => {
    try {
        const programId = req.params.id;

        // Check if it's a hardcoded template
        if (programId.startsWith('template-')) {
            const templates = convertHardcodedToPrograms();
            const template = templates.find(t => t._id === programId);
            if (template) {
                return res.json(template);
            }
            return res.status(404).json({ error: 'Template not found' });
        }

        const program = await SprayProgram.findById(programId)
            .populate('createdBy', 'name email');

        if (!program) {
            return res.status(404).json({ error: 'Program not found' });
        }

        // Check access: public, owner, or admin
        if (!program.isPublic &&
            program.createdBy._id.toString() !== req.user._id.toString() &&
            !isAdminLevel(req.user)) {
            return res.status(403).json({ error: 'Access denied' });
        }

        res.json(program);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// POST save custom program
// Auth: all logged-in roles
app.post('/api/spray-programs', authMiddleware, async (req, res) => {
    try {
        const { name, description, crop, applications, isPublic, groundType, rotationRestrictions, grazingRestrictions } = req.body;

        // Validate required fields
        if (!name || !crop) {
            return res.status(400).json({ error: 'Name and crop are required' });
        }

        // Determine program type and visibility
        const isAdmin = isAdminLevel(req.user);
        const programType = isAdmin ? 'suggestion' : 'custom';
        // Only admins can create public programs
        const publicFlag = isAdmin ? (isPublic || false) : false;

        // Auto-generate restrictions if not provided
        let autoGroundType = groundType || null;
        let autoRotation = rotationRestrictions || null;
        let autoGrazing = grazingRestrictions || null;

        if ((!autoGroundType || !autoRotation || !autoGrazing) && applications && applications.length > 0) {
            // Collect all chemicals from all applications
            const allChemicals = [];
            for (const app of applications) {
                for (const chem of app.chemicals || []) {
                    allChemicals.push(chem);
                }
            }
            const generated = generateRecipeRestrictions(allChemicals);
            if (!autoGroundType) autoGroundType = generated.groundType;
            if (!autoRotation) autoRotation = generated.rotationRestrictions;
            if (!autoGrazing) autoGrazing = generated.grazingRestrictions;
        }

        const program = new SprayProgram({
            name,
            description,
            crop,
            applications: applications || [],
            type: programType,
            isPublic: publicFlag,
            createdBy: req.user._id,
            groundType: autoGroundType,
            rotationRestrictions: autoRotation,
            grazingRestrictions: autoGrazing
        });

        // Calculate estimated cost per acre if applications provided
        if (applications && applications.length > 0) {
            let totalCostDec = new Decimal(0);
            for (const app of applications) {
                for (const chem of app.chemicals || []) {
                    if (chem.chemicalId) {
                        const chemical = await Chemical.findById(chem.chemicalId);
                        if (chemical && chemical.sellPrice && chem.suggestedRate) {
                            // Convert rate to gallons and multiply by price
                            totalCostDec = totalCostDec.plus(
                                new Decimal(chem.suggestedRate).div(128).times(chemical.sellPrice)
                            );
                        }
                    }
                }
            }
            program.estimatedCostPerAcre = Number(totalCostDec.toFixed(2));
        }

        await program.save();
        res.status(201).json(program);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// POST calculate order from program or custom product list
// Auth: all logged-in roles
app.post('/api/spray-programs/calculate', authMiddleware, async (req, res) => {
    try {
        const { acres, gpa = 10, products } = req.body;

        // Validate inputs
        if (!acres || acres <= 0) {
            return res.status(400).json({ error: 'Acres is required and must be greater than 0' });
        }
        if (!products || !Array.isArray(products) || products.length === 0) {
            return res.status(400).json({ error: 'Products array is required' });
        }

        const orderLines = [];
        const unpricedLines = [];
        let totalConfirmedPriceDec = new Decimal(0);
        let hasNeedsQuote = false;
        let valorWarning = false;
        const totalWaterVolume = acres * gpa;

        // STEP 1 & 2: Process each product
        for (const prod of products) {
            const { chemicalId, rate, unit } = prod;

            if (!chemicalId || !rate) {
                continue; // Skip invalid entries
            }

            // Fetch chemical from database
            const chemical = await Chemical.findById(chemicalId);
            if (!chemical) {
                orderLines.push({
                    chemicalId,
                    productName: 'Unknown Product',
                    error: 'Product not found in database',
                    status: 'error'
                });
                continue;
            }

            // Check for Valor warning
            if (chemical.productName && chemical.productName.toLowerCase().includes('valor')) {
                valorWarning = true;
            }

            // Calculate total needed based on rate unit
            let totalNeeded = 0;
            const rateUnit = unit || chemical.rateUnit || 'oz/acre';

            switch (rateUnit) {
                case 'oz/acre':
                    totalNeeded = (rate * acres) / 128; // oz to gallons
                    break;
                case 'pt/acre':
                    totalNeeded = (rate * acres) / 8; // pints to gallons
                    break;
                case 'qt/acre':
                    totalNeeded = (rate * acres) / 4; // quarts to gallons
                    break;
                case 'gal/acre':
                    totalNeeded = rate * acres;
                    break;
                case 'lb/acre':
                    totalNeeded = rate * acres; // lbs
                    break;
                case '% v/v':
                    // Percentage of total water volume
                    totalNeeded = totalWaterVolume * (rate / 100);
                    break;
                default:
                    totalNeeded = rate * acres;
            }

            // Get package size (unitsPerPack is gallons/units per package)
            const packageSize = chemical.unitsPerPack || 1;

            // ALWAYS round UP to nearest package
            const packagesNeeded = Math.ceil(totalNeeded / packageSize);

            // Check inventory across ALL locations — self-serve orders aren't
            // tied to a specific warehouse. We sum availability so the order
            // can be built from stock in any one of the warehouses that has it
            // (actual deduct at delivery time still picks a single location via
            // _resolveSellLocation).
            const inventoryRows = await Inventory.find({ chemicalId: chemical._id })
                .select('quantityOnHand quantityReserved location');
            const onHandQuantity = inventoryRows.reduce(
                (sum, r) => sum + Math.max(0, (Number(r.quantityOnHand) || 0) - (Number(r.quantityReserved) || 0)),
                0
            );

            // Determine status. MAINCHEM imports land with no sellPrice
            // (status='pending' until admin enters pricing). Don't NaN the
            // quote line — surface them as 'unpriced' so UI can display
            // "pricing pending" instead of showing literal NaN to farmers.
            let status, pricePerPackage, lineTotal;
            if (chemical.sellPrice == null) {
                status = 'unpriced';
                pricePerPackage = null;
                lineTotal = null;
                hasNeedsQuote = true;
                unpricedLines.push({
                    chemicalId: chemical._id,
                    productName: chemical.productName,
                    chemicalStatus: chemical.status || null,
                });
            } else if (onHandQuantity >= packagesNeeded) {
                status = 'confirmed';
                // Keep pricePerPackage / lineTotal as Decimal during iteration so
                // the accumulator at totalConfirmedPriceDec uses unrounded values
                // (matches pre-C3a "accumulate unrounded, round once at end").
                pricePerPackage = new Decimal(chemical.sellPrice).times(packageSize);
                lineTotal = pricePerPackage.times(packagesNeeded);
                totalConfirmedPriceDec = totalConfirmedPriceDec.plus(lineTotal);
            } else {
                status = 'needs_quote';
                pricePerPackage = null;
                lineTotal = null;
                hasNeedsQuote = true;
            }

            orderLines.push({
                chemicalId: chemical._id,
                productName: chemical.productName,
                category: chemical.category,
                rate,
                unit: rateUnit,
                totalNeeded: Math.round(totalNeeded * 1000) / 1000,
                packageSize,
                packSize: chemical.packSize,
                packageUnit: chemical.unit,
                packagesNeeded,
                onHandQuantity,
                pricePerPackage: pricePerPackage ? Number(pricePerPackage.toFixed(2)) : null,
                lineTotal: lineTotal ? Number(lineTotal.toFixed(2)) : null,
                status,
                supplier: chemical.sourceSupplier
            });
        }

        // STEP 3: Hydrovant auto-calculation (LOCKED — cannot be passed in by client)
        let hydrovantLine = null;
        const hydrovantGallonsNeeded = totalWaterVolume * 0.001; // 0.1% of total water volume

        if (hydrovantGallonsNeeded > 0) {
            const hydrovant = await Chemical.findOne({
                productName: { $regex: /hydrovant/i }
            });

            if (hydrovant) {
                const hvPackageSize = hydrovant.unitsPerPack || 2.5; // Default 2.5 gal
                const hvPackagesNeeded = Math.ceil(hydrovantGallonsNeeded / hvPackageSize);

                const hvInventory = await Inventory.findOne({
                    chemicalId: hydrovant._id,
                    location: 'main'
                });
                const hvOnHand = hvInventory ? hvInventory.quantityAvailable : 0;

                // If Hydrovant itself is unpriced (pending MAINCHEM import),
                // fall through to needs_quote rather than NaN-ing the line.
                const hvUnpriced = hydrovant.sellPrice == null;
                const hvStatus = hvUnpriced ? 'unpriced'
                    : (hvOnHand >= hvPackagesNeeded ? 'confirmed' : 'needs_quote');
                const hvPricePerPack = hvStatus === 'confirmed' ? new Decimal(hydrovant.sellPrice).times(hvPackageSize) : null;
                const hvLineTotal = hvStatus === 'confirmed' ? hvPricePerPack.times(hvPackagesNeeded) : null;
                if (hvUnpriced) {
                    unpricedLines.push({
                        chemicalId: hydrovant._id,
                        productName: hydrovant.productName,
                        chemicalStatus: hydrovant.status || null,
                    });
                }

                if (hvStatus === 'confirmed' && hvLineTotal) {
                    totalConfirmedPriceDec = totalConfirmedPriceDec.plus(hvLineTotal);
                } else {
                    hasNeedsQuote = true;
                }

                hydrovantLine = {
                    chemicalId: hydrovant._id,
                    productName: 'Hydrovant (Auto-Added)',
                    category: 'adjuvant',
                    gallonsNeeded: Math.round(hydrovantGallonsNeeded * 1000) / 1000,
                    packageSize: hvPackageSize,
                    packSize: hydrovant.packSize,
                    packageUnit: hydrovant.unit,
                    packagesNeeded: hvPackagesNeeded,
                    onHandQuantity: hvOnHand,
                    pricePerPackage: hvPricePerPack ? Number(hvPricePerPack.toFixed(2)) : null,
                    lineTotal: hvLineTotal ? Number(hvLineTotal.toFixed(2)) : null,
                    status: hvStatus,
                    isAutoAdded: true,
                    note: '0.1% of total spray volume'
                };
            }
        }

        // STEP 5: Build response
        const orderStatus = hasNeedsQuote ? 'pending_quote' : 'ready_for_checkout';

        res.json({
            acres,
            gpa,
            totalWaterVolume,
            orderLines,
            hydrovant: hydrovantLine,
            unpriced: unpricedLines,
            valorWarning: valorWarning ? 'Valor requires application 7–30 days preplant. Minimum 1/4 inch rainfall required before planting.' : null,
            orderStatus,
            totalConfirmedPrice: Number(totalConfirmedPriceDec.toFixed(2)),
            costPerAcre: acres > 0 ? Number(totalConfirmedPriceDec.div(acres).toFixed(2)) : 0
        });
    } catch (error) {
        console.error('Calculate error:', error);
        res.status(400).json({ error: error.message });
    }
});

// POST submit order or quote request
// Auth: all logged-in roles
app.post('/api/spray-programs/submit-order', authMiddleware, async (req, res) => {
    try {
        const {
            acres, gpa, orderLines, hydrovant, orderStatus,
            crop, programName, idempotencyKey
        } = req.body;

        if (!acres || !orderLines || orderLines.length === 0) {
            return res.status(400).json({ error: 'Invalid order data' });
        }

        // Whitelist orderStatus — unexpected values shouldn't silently
        // slip through the checkout-vs-quote branch below.
        if (orderStatus && !['ready_for_checkout', 'quote_pending'].includes(orderStatus)) {
            return res.status(400).json({ error: 'Invalid orderStatus' });
        }

        // Idempotent response builder — returns the existing order's state
        // to the client. Uses stripeCheckoutUrl presence as the signal for
        // a live Stripe session (vs quote_pending). Never relies on the
        // orderStatus schema field since we don't explicitly set it on save.
        const buildIdempotentResponse = (existing) => {
            if (existing.stripeCheckoutUrl) {
                return {
                    success: true,
                    orderStatus: 'checkout',
                    checkoutUrl: existing.stripeCheckoutUrl,
                    orderId: existing._id,
                    idempotent: true
                };
            }
            return {
                success: true,
                orderStatus: 'quote_pending',
                orderId: existing._id,
                idempotent: true,
                message: existing.notes && existing.notes.startsWith('Card processing')
                    ? 'Order received. Card processing is temporarily unavailable — we\'ll send you a payment link shortly.'
                    : 'Quote request submitted. You will be contacted within 24 hours.'
            };
        };

        // --- 1. Idempotency check ---
        // If the client already submitted this cart (double-click, retry,
        // back-button resubmit), return the existing order instead of
        // creating a duplicate + double-reserving inventory.
        if (idempotencyKey) {
            const existing = await Order.findOne({
                userId: req.user._id,
                idempotencyKey
            });
            if (existing) {
                return res.json(buildIdempotentResponse(existing));
            }
        }

        // --- 2. Server-side price re-validation ---
        // Never trust client-sent prices. Look up each confirmed line's
        // chemical, compute authoritative price, overwrite the client value.
        // console.warn on any delta — forensic signal for stale JS or tampering.
        const chemicalIds = [
            ...orderLines.map(l => l.chemicalId).filter(Boolean),
            hydrovant?.chemicalId
        ].filter(Boolean);

        const chemicalDocs = chemicalIds.length > 0
            ? await Chemical.find({ _id: { $in: chemicalIds } })
                .select('_id productName sellPrice unitsPerPack isActive status labelUrl sdsUrl')
            : [];
        const chemMap = {};
        chemicalDocs.forEach(c => { chemMap[c._id.toString()] = c; });

        // Belt-and-suspenders: reject the whole submit if any confirmed
        // line references a chem with no sellPrice. The calculate endpoint
        // marks these 'unpriced', but a stale client could still POST them
        // as 'confirmed'. Without this guard the arithmetic below saves
        // NaN line totals and the mismatch-check at line ~12271 doesn't
        // catch NaN (it only compares client vs server numbers).
        const unpricedConfirmed = [];
        for (const line of orderLines) {
            if (line.status !== 'confirmed' || !line.chemicalId) continue;
            const chem = chemMap[line.chemicalId.toString()];
            if (chem && chem.sellPrice == null) {
                unpricedConfirmed.push({
                    chemicalId: chem._id,
                    productName: chem.productName,
                    chemicalStatus: chem.status || null,
                });
            }
        }
        if (unpricedConfirmed.length > 0) {
            return res.status(400).json({
                ok: false,
                error: 'order_contains_unpriced_chemicals',
                message: 'Cannot submit — some confirmed lines reference products that are not yet priced. Admin must approve pricing first.',
                unpriced: unpricedConfirmed,
            });
        }

        const validatedLines = [];
        for (const line of orderLines) {
            if (!line.chemicalId) continue;
            const chem = chemMap[line.chemicalId.toString()];
            if (!chem) {
                return res.status(400).json({
                    error: `Product "${line.productName || 'unknown'}" is no longer available. Please recalculate.`
                });
            }
            if (chem.isActive === false) {
                return res.status(400).json({
                    error: `Product "${chem.productName}" has been deactivated. Please recalculate.`
                });
            }

            if (line.status === 'confirmed') {
                const pkgSize = chem.unitsPerPack || line.packageSize || 1;
                const pkgsNeeded = line.packagesNeeded;
                // C3a: preserves sequential-rounding behavior (round at each step)
                // — the line-total reads the already-rounded per-package price,
                // not an unrounded intermediate. Re-examine round-once-at-end as
                // a future intentional change; see post-c3-verification-checklist.md.
                const serverPricePerPackage = Number(new Decimal(chem.sellPrice).times(pkgSize).toFixed(2));
                const serverLineTotal = Number(new Decimal(serverPricePerPackage).times(pkgsNeeded).toFixed(2));

                // Forensic warn — never block, just log.
                if (line.pricePerPackage != null &&
                    Math.abs(line.pricePerPackage - serverPricePerPackage) >= 0.01) {
                    console.warn('[submit-order] price mismatch', {
                        userId: req.user._id.toString(),
                        productName: chem.productName,
                        clientPrice: line.pricePerPackage,
                        serverPrice: serverPricePerPackage,
                        deltaPercent: line.pricePerPackage > 0
                            ? Math.round(((line.pricePerPackage - serverPricePerPackage) / line.pricePerPackage) * 10000) / 100
                            : null,
                        packagesNeeded: pkgsNeeded
                    });
                }

                validatedLines.push({
                    ...line,
                    pricePerPackage: serverPricePerPackage,
                    lineTotal: serverLineTotal
                });
            } else {
                validatedLines.push({ ...line });
            }
        }

        // Validate Hydrovant line the same way.
        let validatedHydrovant = null;
        if (hydrovant && hydrovant.chemicalId) {
            const hvChem = chemMap[hydrovant.chemicalId.toString()];
            if (!hvChem || hvChem.isActive === false) {
                return res.status(400).json({
                    error: 'Hydrovant is no longer available. Please recalculate.'
                });
            }
            if (hydrovant.status === 'confirmed') {
                const hvPkgSize = hvChem.unitsPerPack || hydrovant.packageSize || 2.5;
                // C3a: same sequential-rounding semantics as the per-line case above.
                const hvPrice = Number(new Decimal(hvChem.sellPrice).times(hvPkgSize).toFixed(2));
                const hvTotal = Number(new Decimal(hvPrice).times(hydrovant.packagesNeeded).toFixed(2));

                if (hydrovant.pricePerPackage != null &&
                    Math.abs(hydrovant.pricePerPackage - hvPrice) >= 0.01) {
                    console.warn('[submit-order] price mismatch', {
                        userId: req.user._id.toString(),
                        productName: 'Hydrovant',
                        clientPrice: hydrovant.pricePerPackage,
                        serverPrice: hvPrice,
                        deltaPercent: hydrovant.pricePerPackage > 0
                            ? Math.round(((hydrovant.pricePerPackage - hvPrice) / hydrovant.pricePerPackage) * 10000) / 100
                            : null,
                        packagesNeeded: hydrovant.packagesNeeded
                    });
                }

                validatedHydrovant = {
                    ...hydrovant,
                    pricePerPackage: hvPrice,
                    lineTotal: hvTotal
                };
            } else {
                validatedHydrovant = { ...hydrovant };
            }
        }

        // --- 3. Build chemicals array from server-validated values ---
        const chemicals = validatedLines.map(line => ({
            name: line.productName,
            chemicalId: line.chemicalId,
            rate: line.rate,
            rateUnit: line.unit,
            totalAmount: line.totalNeeded,
            totalUnit: 'gal',
            packageSize: line.packageSize,
            packageUnit: line.packageUnit,
            packagesNeeded: line.packagesNeeded,
            pricePerPackage: line.pricePerPackage,
            totalPrice: line.lineTotal,
            status: line.status
        }));

        if (validatedHydrovant) {
            chemicals.push({
                name: validatedHydrovant.productName,
                chemicalId: validatedHydrovant.chemicalId,
                rate: 0.1,
                rateUnit: '% v/v',
                totalAmount: validatedHydrovant.gallonsNeeded,
                totalUnit: 'gal',
                packageSize: validatedHydrovant.packageSize,
                packageUnit: validatedHydrovant.packageUnit,
                packagesNeeded: validatedHydrovant.packagesNeeded,
                pricePerPackage: validatedHydrovant.pricePerPackage,
                totalPrice: validatedHydrovant.lineTotal,
                status: validatedHydrovant.status,
                isAutoAdded: true
            });
        }

        // Recompute total from overwritten server values — never trust client total.
        const serverTotalConfirmedPrice = Number(
            chemicals
                .filter(c => c.status === 'confirmed' && c.totalPrice)
                .reduce((sum, c) => sum.plus(new Decimal(c.totalPrice || 0)), new Decimal(0))
                .toFixed(2)
        );

        // --- 4. Atomic: save order + reserve inventory for confirmed lines ---
        let order;
        const dbSession = await mongoose.startSession();
        try {
            await dbSession.withTransaction(async () => {
                order = new Order({
                    userId: req.user._id,
                    representativeId: req.user.representative || req.user._id,
                    crop: crop || 'unknown',
                    program: programName || 'Custom Order',
                    acres,
                    gpa,
                    chemicals,
                    totalCost: serverTotalConfirmedPrice,
                    costPerAcre: acres > 0 ? serverTotalConfirmedPrice / acres : 0,
                    status: 'draft',
                    paymentStatus: 'pending',
                    idempotencyKey: idempotencyKey || undefined,
                    notes: orderStatus === 'ready_for_checkout'
                        ? undefined
                        : 'Quote requested - some items need pricing'
                });
                await order.save({ session: dbSession });

                // Reserve inventory for confirmed lines only — needs_quote
                // lines don't touch inventory until they're quoted and accepted.
                for (const c of chemicals) {
                    if (c.status === 'confirmed' && c.chemicalId && c.packagesNeeded > 0) {
                        await reserveInventory({
                            chemicalId: c.chemicalId,
                            quantity: c.packagesNeeded,
                            location: 'main',
                            orderId: order._id,
                            orderNumber: `ORD-${order._id.toString().slice(-8).toUpperCase()}`,
                            userId: req.user._id,
                            notes: 'Self-serve order',
                            session: dbSession
                        });
                    }
                }
            });
        } catch (txErr) {
            await dbSession.endSession();
            // Mongoose duplicate-key on idempotencyKey: another request with
            // the same key raced and won. Return that order.
            if (txErr.code === 11000 && idempotencyKey) {
                const racedOrder = await Order.findOne({
                    userId: req.user._id,
                    idempotencyKey
                });
                if (racedOrder) {
                    return res.json(buildIdempotentResponse(racedOrder));
                }
            }
            console.error('Submit-order transaction failed - rolled back:', txErr.message);
            return res.status(500).json({
                error: 'Order could not be completed. No changes saved. Please try again.'
            });
        }
        await dbSession.endSession();

        const transporter = createEmailTransporter();
        const frontendUrl = process.env.FRONTEND_URL || 'https://acreprofit.com';
        const confirmedItems = chemicals.filter(c => c.status === 'confirmed');
        const needsQuoteItems = chemicals.filter(c => c.status === 'needs_quote');

        // --- 5. Stripe path (only when all lines confirmed) ---
        // On Stripe outage or failure, fall through to quote_pending so the
        // customer's intent is preserved — admin can follow up with a
        // manual payment link. Order + inventory reserve already committed.
        if (orderStatus === 'ready_for_checkout') {
            let checkoutSession = null;
            let stripeFailureReason = null;

            if (!stripe) {
                stripeFailureReason = 'stripe not configured';
            } else {
                try {
                    let customerId = req.user.stripeCustomerId;
                    if (!customerId) {
                        const stripeCustomer = await stripe.customers.create({
                            email: req.user.email,
                            name: req.user.name,
                            metadata: { userId: req.user._id.toString() }
                        });
                        customerId = stripeCustomer.id;
                        await User.findByIdAndUpdate(req.user._id, { stripeCustomerId: customerId });
                    }

                    const lineItems = chemicals
                        .filter(c => c.status === 'confirmed' && c.totalPrice)
                        .map(c => ({
                            price_data: {
                                currency: 'usd',
                                product_data: {
                                    name: c.name,
                                    description: `${c.packagesNeeded} x ${c.packageSize} ${c.packageUnit}`
                                },
                                // Stripe API expects integer cents — leave as Number arithmetic, do not convert to Decimal.
                                unit_amount: Math.round(c.totalPrice * 100)
                            },
                            quantity: 1
                        }));

                    checkoutSession = await stripe.checkout.sessions.create({
                        customer: customerId,
                        payment_method_types: ['card'],
                        line_items: lineItems,
                        mode: 'payment',
                        success_url: `${frontendUrl}/order-success?session_id={CHECKOUT_SESSION_ID}`,
                        cancel_url: `${frontendUrl}/calculator`,
                        metadata: {
                            userId: req.user._id.toString(),
                            orderId: order._id.toString(),
                            acres: acres.toString(),
                            crop: crop || 'unknown'
                        }
                    });

                    order.stripePaymentIntentId = checkoutSession.payment_intent;
                    order.stripeCheckoutUrl = checkoutSession.url;
                    await order.save();
                } catch (stripeErr) {
                    stripeFailureReason = stripeErr.message || 'stripe session creation failed';
                    console.error('[submit-order] Stripe failure — falling through to quote_pending:', stripeFailureReason);
                }
            }

            if (checkoutSession) {
                // Success path — send customer + admin confirmation emails.
                if (transporter) {
                    try {
                        const itemsList = confirmedItems.map(c =>
                            `<li>${c.name} — ${c.packagesNeeded} × ${c.packageSize} ${c.packageUnit} — $${c.totalPrice?.toFixed(2) || '0.00'}</li>`
                        ).join('');

                        await transporter.sendMail({
                            from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                            to: req.user.email,
                            subject: `Order Confirmed — ${crop || 'Custom'} (${acres} acres)`,
                            html: `
                                <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
                                    <div style="background: #2d5a27; color: white; padding: 20px; text-align: center;">
                                        <h1 style="margin: 0;">Acre Profit</h1>
                                    </div>
                                    <div style="padding: 20px; background: #f9f9f9;">
                                        <h2>Order Confirmed</h2>
                                        <p>Hi ${req.user.name},</p>
                                        <p>Your order has been received and is proceeding to checkout. You'll complete payment via Stripe's secure checkout.</p>
                                        <div style="background: white; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                            <h3 style="margin-top: 0;">Order Details</h3>
                                            <p><strong>Crop:</strong> ${crop || 'Custom'}</p>
                                            <p><strong>Acres:</strong> ${acres}</p>
                                            <p><strong>Total:</strong> $${serverTotalConfirmedPrice.toFixed(2)}</p>
                                            <h4>Products:</h4>
                                            <ul>${itemsList}</ul>
                                        </div>
                                        <p>Log in to your dashboard to view your order:</p>
                                        <p><a href="${frontendUrl}/my-orders.html" style="background: #2d5a27; color: white; padding: 10px 20px; text-decoration: none; border-radius: 5px; display: inline-block;">View My Orders</a></p>
                                    </div>
                                </div>
                            `
                        });

                        await transporter.sendMail({
                            from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                            to: 'contact@acreprofit.com',
                            subject: `New Self-Serve Order — ${req.user.name} — $${serverTotalConfirmedPrice.toFixed(2)}`,
                            html: `
                                <div style="font-family: Arial, sans-serif; max-width: 700px; margin: 0 auto;">
                                    <div style="background-color: #2d5a27; padding: 20px; text-align: center;">
                                        <h1 style="color: white; margin: 0;">Self-Serve Order</h1>
                                    </div>
                                    <div style="padding: 30px; background-color: #f9f9f9;">
                                        <h2>Customer</h2>
                                        <p><strong>Name:</strong> ${req.user.name}</p>
                                        <p><strong>Email:</strong> ${req.user.email}</p>
                                        <p><strong>Phone:</strong> ${req.user.phone || 'Not provided'}</p>
                                        <h2 style="margin-top: 20px;">Order</h2>
                                        <p><strong>Crop:</strong> ${crop || 'Not specified'}</p>
                                        <p><strong>Acres:</strong> ${acres}</p>
                                        <p><strong>Total:</strong> $${serverTotalConfirmedPrice.toFixed(2)}</p>
                                        <h3>Products</h3>
                                        <ul>${itemsList}</ul>
                                        <p style="margin-top: 20px; padding: 12px; background: #e8f5e9; border-radius: 4px;">
                                            Customer is at Stripe checkout. Order ID: ${order._id}
                                        </p>
                                    </div>
                                </div>
                            `
                        });
                    } catch (emailErr) {
                        console.error('[submit-order] Confirmation email failed:', emailErr.message);
                        // Non-blocking — order success is not contingent on email.
                    }
                }

                return res.json({
                    success: true,
                    orderStatus: 'checkout',
                    checkoutUrl: checkoutSession.url,
                    orderId: order._id
                });
            }

            // Stripe fell through — convert to quote_pending with a payment note.
            order.notes = 'Card processing temporarily unavailable — admin will send payment link';
            order.status = 'quote_pending';
            await order.save();
        }

        // --- 6. Quote-pending path (or Stripe fall-through) ---
        // Notify admin and send customer a receipt acknowledging the request.
        if (transporter) {
            try {
                const needsTable = needsQuoteItems.map(item => `
                    <tr>
                        <td style="padding: 8px; border: 1px solid #ddd;">${item.name}</td>
                        <td style="padding: 8px; border: 1px solid #ddd; text-align: center;">${item.packagesNeeded}</td>
                        <td style="padding: 8px; border: 1px solid #ddd; text-align: center;">${item.packageSize} ${item.packageUnit}</td>
                    </tr>
                `).join('');

                const confirmedTable = confirmedItems.map(item => `
                    <tr>
                        <td style="padding: 8px; border: 1px solid #ddd;">${item.name}</td>
                        <td style="padding: 8px; border: 1px solid #ddd; text-align: center;">${item.packagesNeeded}</td>
                        <td style="padding: 8px; border: 1px solid #ddd; text-align: right;">$${item.totalPrice?.toFixed(2) || 'N/A'}</td>
                    </tr>
                `).join('');

                await transporter.sendMail({
                    from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                    to: 'contact@acreprofit.com',
                    subject: `New Quote Request — ${req.user.name} — ${acres} acres`,
                    html: `
                        <div style="font-family: Arial, sans-serif; max-width: 700px; margin: 0 auto;">
                            <div style="background-color: #2d5a27; padding: 20px; text-align: center;">
                                <h1 style="color: white; margin: 0;">Quote Request</h1>
                            </div>
                            <div style="padding: 30px; background-color: #f9f9f9;">
                                <h2 style="color: #333;">Customer Information</h2>
                                <p><strong>Name:</strong> ${req.user.name}</p>
                                <p><strong>Email:</strong> ${req.user.email}</p>
                                <p><strong>Phone:</strong> ${req.user.phone || 'Not provided'}</p>
                                <h2 style="color: #333; margin-top: 20px;">Order Details</h2>
                                <p><strong>Crop:</strong> ${crop || 'Not specified'}</p>
                                <p><strong>Acres:</strong> ${acres}</p>
                                <p><strong>GPA:</strong> ${gpa}</p>
                                ${needsQuoteItems.length > 0 ? `
                                <h3 style="color: #c00; margin-top: 20px;">Items Needing Quote (${needsQuoteItems.length})</h3>
                                <table style="width: 100%; border-collapse: collapse; margin-bottom: 20px;">
                                    <tr style="background-color: #fdd;">
                                        <th style="padding: 8px; border: 1px solid #ddd; text-align: left;">Product</th>
                                        <th style="padding: 8px; border: 1px solid #ddd;">Packages Needed</th>
                                        <th style="padding: 8px; border: 1px solid #ddd;">Size</th>
                                    </tr>
                                    ${needsTable}
                                </table>
                                ` : ''}
                                ${confirmedItems.length > 0 ? `
                                <h3 style="color: #2d5a27; margin-top: 20px;">Confirmed Items (${confirmedItems.length})</h3>
                                <table style="width: 100%; border-collapse: collapse;">
                                    <tr style="background-color: #dfd;">
                                        <th style="padding: 8px; border: 1px solid #ddd; text-align: left;">Product</th>
                                        <th style="padding: 8px; border: 1px solid #ddd;">Qty</th>
                                        <th style="padding: 8px; border: 1px solid #ddd;">Price</th>
                                    </tr>
                                    ${confirmedTable}
                                </table>
                                <p style="text-align: right; font-weight: bold; margin-top: 10px;">
                                    Confirmed Total: $${serverTotalConfirmedPrice.toFixed(2)}
                                </p>
                                ` : ''}
                                ${order.notes ? `
                                <p style="margin-top: 20px; padding: 12px; background: #fee; border-left: 4px solid #c00; border-radius: 4px;">
                                    <strong>Note:</strong> ${order.notes}
                                </p>
                                ` : ''}
                                <p style="margin-top: 30px; padding: 15px; background-color: #fff3cd; border-radius: 4px;">
                                    <strong>Action Required:</strong> Please follow up with the customer. Order ID: ${order._id}
                                </p>
                            </div>
                        </div>
                    `
                });

                // Customer acknowledgement — sets expectation.
                const customerSubject = order.notes && order.notes.startsWith('Card processing')
                    ? 'Order Received — Payment Link Coming Soon'
                    : 'Quote Request Received';

                await transporter.sendMail({
                    from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                    to: req.user.email,
                    subject: customerSubject,
                    html: `
                        <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">
                            <div style="background: #2d5a27; color: white; padding: 20px; text-align: center;">
                                <h1 style="margin: 0;">Acre Profit</h1>
                            </div>
                            <div style="padding: 20px; background: #f9f9f9;">
                                <h2>${customerSubject}</h2>
                                <p>Hi ${req.user.name},</p>
                                ${order.notes && order.notes.startsWith('Card processing') ? `
                                    <p>We've received your order, but card processing is temporarily unavailable. A member of our team will send you a secure payment link shortly.</p>
                                ` : `
                                    <p>We've received your request. A member of our team will review the items needing quotes and contact you within 24 hours.</p>
                                `}
                                <div style="background: white; padding: 15px; border-radius: 5px; margin: 15px 0;">
                                    <p><strong>Crop:</strong> ${crop || 'Custom'}</p>
                                    <p><strong>Acres:</strong> ${acres}</p>
                                    ${confirmedItems.length > 0 ? `<p><strong>Confirmed Items Total:</strong> $${serverTotalConfirmedPrice.toFixed(2)}</p>` : ''}
                                </div>
                                <p>If you have questions in the meantime, reply to this email or contact your representative.</p>
                            </div>
                        </div>
                    `
                });
            } catch (emailErr) {
                console.error('[submit-order] Quote email failed:', emailErr.message);
                // Non-blocking.
            }
        }

        return res.json({
            success: true,
            orderStatus: 'quote_pending',
            orderId: order._id,
            message: order.notes && order.notes.startsWith('Card processing')
                ? 'Order received. Card processing is temporarily unavailable — we\'ll send you a payment link shortly.'
                : 'Quote request submitted. You will be contacted within 24 hours.'
        });
    } catch (error) {
        console.error('Submit order error:', error);
        res.status(400).json({ error: error.message });
    }
});

// Calculate order from existing program by ID (legacy support)
app.post('/api/spray-programs/:id/calculate', authMiddleware, async (req, res) => {
    try {
        const { acres, gpa = 10 } = req.body;
        const programId = req.params.id;

        if (!acres || acres <= 0) {
            return res.status(400).json({ error: 'Acres is required' });
        }

        let program;
        let chemicals = [];

        // Check if it's a hardcoded template
        if (programId.startsWith('template-')) {
            const templates = convertHardcodedToPrograms();
            program = templates.find(t => t._id === programId);
            if (!program) {
                return res.status(404).json({ error: 'Template not found' });
            }
            // For templates, we need to match chemicals by name
            for (const app of program.applications) {
                for (const chem of app.chemicals) {
                    const dbChem = await Chemical.findOne({
                        productName: { $regex: new RegExp(chem.productName, 'i') }
                    });
                    if (dbChem) {
                        chemicals.push({
                            chemicalId: dbChem._id,
                            rate: chem.suggestedRate,
                            unit: chem.rateUnit
                        });
                    }
                }
            }
        } else {
            program = await SprayProgram.findById(programId);
            if (!program) {
                return res.status(404).json({ error: 'Program not found' });
            }
            // Extract chemicals from program applications
            for (const app of program.applications) {
                for (const chem of app.chemicals) {
                    chemicals.push({
                        chemicalId: chem.chemicalId,
                        rate: chem.suggestedRate,
                        unit: chem.rateUnit
                    });
                }
            }
        }

        // Use the main calculate endpoint logic
        // Forward to calculate endpoint
        req.body = { acres, gpa, products: chemicals };

        // Call calculate logic directly (could also use next() pattern)
        const result = await calculateOrder(acres, gpa, chemicals);

        res.json({
            program: program.name,
            crop: program.crop,
            ...result
        });
    } catch (error) {
        console.error('Program calculate error:', error);
        res.status(400).json({ error: error.message });
    }
});

// Helper function for order calculation (reusable)
async function calculateOrder(acres, gpa, products) {
    const orderLines = [];
    const unpricedLines = [];
    let totalConfirmedPriceDec = new Decimal(0);
    let hasNeedsQuote = false;
    let valorWarning = false;
    const totalWaterVolume = acres * gpa;

    for (const prod of products) {
        const { chemicalId, rate, unit } = prod;
        if (!chemicalId || !rate) continue;

        const chemical = await Chemical.findById(chemicalId);
        if (!chemical) continue;

        if (chemical.productName?.toLowerCase().includes('valor')) {
            valorWarning = true;
        }

        let totalNeeded = 0;
        const rateUnit = unit || chemical.rateUnit || 'oz/acre';

        switch (rateUnit) {
            case 'oz/acre': totalNeeded = (rate * acres) / 128; break;
            case 'pt/acre': totalNeeded = (rate * acres) / 8; break;
            case 'qt/acre': totalNeeded = (rate * acres) / 4; break;
            case 'gal/acre': totalNeeded = rate * acres; break;
            case 'lb/acre': totalNeeded = rate * acres; break;
            case '% v/v': totalNeeded = totalWaterVolume * (rate / 100); break;
            default: totalNeeded = rate * acres;
        }

        const packageSize = chemical.unitsPerPack || 1;
        const packagesNeeded = Math.ceil(totalNeeded / packageSize);

        const inventory = await Inventory.findOne({ chemicalId: chemical._id, location: 'main' });
        const onHandQuantity = inventory ? inventory.quantityAvailable : 0;

        let status, pricePerPackage, lineTotal;
        if (chemical.sellPrice == null) {
            status = 'unpriced';
            pricePerPackage = null;
            lineTotal = null;
            hasNeedsQuote = true;
            unpricedLines.push({
                chemicalId: chemical._id,
                productName: chemical.productName,
                chemicalStatus: chemical.status || null,
            });
        } else if (onHandQuantity >= packagesNeeded) {
            status = 'confirmed';
            pricePerPackage = new Decimal(chemical.sellPrice).times(packageSize);
            lineTotal = pricePerPackage.times(packagesNeeded);
            totalConfirmedPriceDec = totalConfirmedPriceDec.plus(lineTotal);
        } else {
            status = 'needs_quote';
            pricePerPackage = null;
            lineTotal = null;
            hasNeedsQuote = true;
        }

        orderLines.push({
            chemicalId: chemical._id,
            productName: chemical.productName,
            category: chemical.category,
            rate,
            unit: rateUnit,
            totalNeeded: Math.round(totalNeeded * 1000) / 1000,
            packageSize,
            packSize: chemical.packSize,
            packageUnit: chemical.unit,
            packagesNeeded,
            onHandQuantity,
            pricePerPackage: pricePerPackage ? Number(pricePerPackage.toFixed(2)) : null,
            lineTotal: lineTotal ? Number(lineTotal.toFixed(2)) : null,
            status,
            supplier: chemical.sourceSupplier
        });
    }

    // Hydrovant auto-calculation
    let hydrovant = null;
    const hvGallons = totalWaterVolume * 0.001;
    if (hvGallons > 0) {
        const hvChem = await Chemical.findOne({ productName: { $regex: /hydrovant/i } });
        if (hvChem) {
            const hvPkgSize = hvChem.unitsPerPack || 2.5;
            const hvPkgs = Math.ceil(hvGallons / hvPkgSize);
            const hvInv = await Inventory.findOne({ chemicalId: hvChem._id, location: 'main' });
            const hvOnHand = hvInv ? hvInv.quantityAvailable : 0;
            // Same unpriced guard as the inline endpoint — if Hydrovant itself
            // has no sellPrice, fall through rather than NaN the line total.
            const hvUnpriced = hvChem.sellPrice == null;
            const hvStatus = hvUnpriced ? 'unpriced'
                : (hvOnHand >= hvPkgs ? 'confirmed' : 'needs_quote');
            const hvPrice = hvStatus === 'confirmed' ? new Decimal(hvChem.sellPrice).times(hvPkgSize) : null;
            const hvTotal = hvStatus === 'confirmed' ? hvPrice.times(hvPkgs) : null;

            if (hvStatus === 'confirmed' && hvTotal) totalConfirmedPriceDec = totalConfirmedPriceDec.plus(hvTotal);
            else hasNeedsQuote = true;

            if (hvUnpriced) {
                unpricedLines.push({
                    chemicalId: hvChem._id,
                    productName: hvChem.productName,
                    chemicalStatus: hvChem.status || null,
                });
            }

            hydrovant = {
                chemicalId: hvChem._id,
                productName: 'Hydrovant (Auto-Added)',
                gallonsNeeded: Math.round(hvGallons * 1000) / 1000,
                packageSize: hvPkgSize,
                packagesNeeded: hvPkgs,
                status: hvStatus,
                pricePerPackage: hvPrice ? Number(hvPrice.toFixed(2)) : null,
                lineTotal: hvTotal ? Number(hvTotal.toFixed(2)) : null
            };
        }
    }

    return {
        acres,
        gpa,
        totalWaterVolume,
        orderLines,
        hydrovant,
        unpriced: unpricedLines,
        valorWarning: valorWarning ? 'Valor requires application 7–30 days preplant. Minimum 1/4 inch rainfall required before planting.' : null,
        orderStatus: hasNeedsQuote ? 'pending_quote' : 'ready_for_checkout',
        totalConfirmedPrice: Number(totalConfirmedPriceDec.toFixed(2)),
        costPerAcre: acres > 0 ? Number(totalConfirmedPriceDec.div(acres).toFixed(2)) : 0
    };
}

// ============ INVENTORY API ENDPOINTS ============

// Get all inventory (with option to include products without inventory records)
app.get('/api/admin/inventory', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { location, lowStock, includeAll } = req.query;
        let query = {};

        if (location) query.location = location;
        if (lowStock === 'true') {
            query.$expr = { $lte: ['$quantityOnHand', '$reorderPoint'] };
        }

        const inventory = await Inventory.find(query)
            .populate('chemicalId', 'productName packSize unit sellPrice costPrice adminPrice category')
            .populate('distributorId', 'name email')
            .sort({ productName: 1 });

        // Get "On Order" quantities from pending POs (not yet received)
        const pendingPOs = await PurchaseOrder.find({
            status: { $in: ['draft', 'submitted', 'confirmed', 'partial_received'] }
        }).select('items');

        // Build map of chemicalId -> quantity on order
        const onOrderMap = {};
        for (const po of pendingPOs) {
            for (const item of po.items || []) {
                if (item.chemicalId) {
                    const key = item.chemicalId.toString();
                    onOrderMap[key] = (onOrderMap[key] || 0) + (item.quantityOrdered || 0);
                }
            }
        }

        // Add onOrder quantity to each inventory item
        const enrichedInventory = inventory.map(inv => {
            const invObj = inv.toObject();
            const chemId = inv.chemicalId?._id?.toString() || inv.chemicalId?.toString();
            invObj.quantityOnOrder = chemId ? (onOrderMap[chemId] || 0) : 0;
            return invObj;
        });

        // If includeAll is true, also include chemicals without inventory records
        if (includeAll === 'true') {
            const existingChemicalIds = inventory.map(i => i.chemicalId?._id?.toString()).filter(Boolean);
            const missingChemicals = await Chemical.find({
                _id: { $nin: existingChemicalIds }
            }).select('productName packSize unit sellPrice costPrice adminPrice category');

            // Add placeholder records for missing chemicals
            const placeholders = missingChemicals.map(chem => ({
                _id: null,
                chemicalId: chem,
                productName: chem.productName,
                packSize: chem.packSize,
                unit: chem.unit,
                quantityOnHand: 0,
                quantityReserved: 0,
                quantityAvailable: 0,
                quantityOnOrder: onOrderMap[chem._id.toString()] || 0,
                averageCost: serializeMoney(chem.costPrice || 0),
                location: 'main',
                needsInventoryRecord: true
            }));

            res.json([...enrichedInventory, ...placeholders]);
            return;
        }

        res.json(enrichedInventory);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Sync all products to inventory - creates inventory records for products that don't have one
app.post('/api/admin/inventory/sync', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const result = await syncCatalogToInventory();
        res.json(result);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Shared sync function - keeps product catalog and inventory in sync
async function syncCatalogToInventory(location = 'main') {
    const chemicals = await Chemical.find({ isActive: { $ne: false } });
    const existingInventory = await Inventory.find({ location });

    // Build map of existing inventory by chemicalId
    const invByChemId = {};
    existingInventory.forEach(inv => {
        const key = inv.chemicalId?.toString();
        if (key) invByChemId[key] = inv;
    });

    const created = [];
    const updated = [];
    const errors = [];

    for (const chem of chemicals) {
        const chemIdStr = chem._id.toString();
        const existing = invByChemId[chemIdStr];

        if (existing) {
            // Update existing inventory record if product info changed
            let needsSave = false;

            if (existing.productName !== chem.productName) {
                existing.productName = chem.productName;
                needsSave = true;
            }
            if (existing.packSize !== chem.packSize) {
                existing.packSize = chem.packSize;
                needsSave = true;
            }
            if (existing.unit !== chem.unit) {
                existing.unit = chem.unit;
                needsSave = true;
            }

            if (needsSave) {
                existing.updatedAt = new Date();
                await existing.save();
                updated.push(`${chem.productName} (${chem.packSize})`);
            }
        } else {
            // Create new inventory record
            try {
                await new Inventory({
                    chemicalId: chem._id,
                    productName: chem.productName,
                    packSize: chem.packSize,
                    unit: chem.unit,
                    location,
                    quantityOnHand: 0,
                    quantityReserved: 0,
                    quantityAvailable: 0,
                    averageCost: chem.costPrice || 0,
                    lastCost: chem.costPrice || 0,
                    reorderPoint: 0,
                    reorderQuantity: 0
                }).save();
                created.push(`${chem.productName} (${chem.packSize})`);
            } catch (err) {
                // Might be a duplicate - skip
                if (err.code !== 11000) {
                    errors.push({ name: chem.productName, error: err.message });
                }
            }
        }
    }

    if (created.length > 0 || updated.length > 0) {
        console.log(`Catalog sync: ${created.length} created, ${updated.length} updated`);
    }

    return {
        success: true,
        message: `Synced ${created.length} new, updated ${updated.length} existing`,
        created,
        updated,
        errors: errors.length > 0 ? errors : undefined,
        totalProducts: chemicals.length
    };
}

// Add inventory for a specific chemical
app.post('/api/admin/inventory', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { chemicalId, quantity, location = 'main', costPerUnit, notes } = req.body;

        if (!chemicalId) {
            return res.status(400).json({ error: 'Chemical ID is required' });
        }

        const chemical = await Chemical.findById(chemicalId);
        if (!chemical) {
            return res.status(404).json({ error: 'Chemical not found' });
        }

        // Check if inventory record exists
        let inventory = await Inventory.findOne({ chemicalId, location });

        if (inventory) {
            // Update existing record
            const previousQty = inventory.quantityOnHand;
            inventory.quantityOnHand += (quantity || 0);
            inventory.quantityAvailable = inventory.quantityOnHand - inventory.quantityReserved;
            if (costPerUnit) {
                inventory.lastCost = costPerUnit;
                // Update average cost
                if (previousQty > 0) {
                    inventory.averageCost = ((previousQty * inventory.averageCost) + (quantity * costPerUnit)) / inventory.quantityOnHand;
                } else {
                    inventory.averageCost = costPerUnit;
                }
            }
            inventory.updatedAt = new Date();
            if (quantity > 0) inventory.lastReceivedDate = new Date();
            await inventory.save();
        } else {
            // Create new record
            inventory = new Inventory({
                chemicalId,
                productName: chemical.productName,
                packSize: chemical.packSize,
                unit: chemical.unit,
                location,
                quantityOnHand: quantity || 0,
                quantityReserved: 0,
                quantityAvailable: quantity || 0,
                averageCost: costPerUnit || chemical.costPrice || 0,
                lastCost: costPerUnit || chemical.costPrice || 0,
                lastReceivedDate: quantity > 0 ? new Date() : null
            });
            await inventory.save();
        }

        // Create transaction record if quantity was added
        if (quantity > 0) {
            const transaction = new InventoryTransaction({
                inventoryId: inventory._id,
                chemicalId,
                productName: chemical.productName,
                type: 'receive',
                quantityChange: quantity,
                previousQuantity: inventory.quantityOnHand - quantity,
                newQuantity: inventory.quantityOnHand,
                unitCost: costPerUnit || chemical.costPrice || 0,
                totalCost: quantity * (costPerUnit || chemical.costPrice || 0),
                location,
                notes: notes || 'Manual inventory addition',
                createdBy: req.user._id
            });
            await transaction.save();
        }

        res.json(inventory);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get inventory for a specific product
app.get('/api/admin/inventory/product/:chemicalId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const inventory = await Inventory.find({ chemicalId: req.params.chemicalId })
            .populate('distributorId', 'name email');

        res.json(inventory);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get inventory transactions (audit trail)
app.get('/api/admin/inventory/:id/transactions', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const transactions = await InventoryTransaction.find({ inventoryId: req.params.id })
            .populate('createdBy', 'name email')
            .sort({ createdAt: -1 })
            .limit(50);

        res.json(transactions);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Manual inventory adjustment
app.post('/api/admin/inventory/adjust', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { chemicalId, location, quantityChange, reason, notes } = req.body;

        const inventory = await Inventory.findOne({ chemicalId, location: location || 'main' });
        if (!inventory) {
            return res.status(404).json({ error: 'Inventory record not found' });
        }

        const previousQuantity = inventory.quantityOnHand;
        const newQuantity = previousQuantity + quantityChange;

        if (newQuantity < 0) {
            return res.status(400).json({ error: 'Adjustment would result in negative inventory' });
        }

        inventory.quantityOnHand = newQuantity;
        inventory.quantityAvailable = newQuantity - inventory.quantityReserved;
        inventory.updatedAt = new Date();

        await inventory.save();

        // Create transaction record
        const transaction = new InventoryTransaction({
            inventoryId: inventory._id,
            chemicalId,
            productName: inventory.productName,
            type: 'adjustment',
            quantityChange,
            previousQuantity,
            newQuantity,
            location: location || 'main',
            reason,
            notes,
            createdBy: req.user._id
        });

        await transaction.save();

        res.json({ inventory, transaction });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ INVENTORY BATCH ENDPOINTS ============

// Get all active batches (with optional filters)
app.get('/api/admin/inventory/batches', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { chemicalId, poNumber, status = 'active', location } = req.query;
        let query = {};

        if (chemicalId) query.chemicalId = chemicalId;
        if (poNumber) query.poNumber = { $regex: poNumber, $options: 'i' };
        if (status && status !== 'all') query.status = status;
        if (location) query.location = location;

        const batches = await InventoryBatch.find(query)
            .populate('chemicalId', 'productName packSize unit category')
            .sort({ receivedDate: -1 });

        res.json(batches);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get batches for a specific product
app.get('/api/admin/inventory/batches/product/:chemicalId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const batches = await InventoryBatch.find({
            chemicalId: req.params.chemicalId,
            status: { $in: ['active', 'depleted'] }
        }).sort({ receivedDate: -1 });

        res.json(batches);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update batch info (lot number, notes, etc.)
app.patch('/api/admin/inventory/batches/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { lotNumber, status, notes } = req.body;
        const batch = await InventoryBatch.findById(req.params.id);

        if (!batch) {
            return res.status(404).json({ error: 'Batch not found' });
        }

        if (lotNumber !== undefined) batch.lotNumber = lotNumber;
        if (status) batch.status = status;
        if (notes !== undefined) batch.notes = notes;
        batch.updatedAt = new Date();

        await batch.save();
        res.json(batch);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Backfill inventory from received POs (manual trigger)
app.post('/api/admin/inventory/backfill', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        await backfillInventoryFromPOs();
        res.json({ message: 'Inventory backfill completed. Check server logs for details.' });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// One-time: receive March 2026 PO inventory into stock
// Safe to run multiple times - skips products already received
app.post('/api/admin/backfill-march-2026-inventory', authMiddleware, superAdminMiddleware, async (req, res) => {
    const TARGET_POS = ['JABCO-SO2129', 'SIMS-103850', 'SIMS-103849'];
    const results = { received: [], skipped: [], errors: [] };

    const session = await mongoose.startSession();
    try {
        await session.withTransaction(async () => {
            for (const poNumber of TARGET_POS) {
                const po = await PurchaseOrder.findOne({ poNumber }).session(session);
                if (!po) {
                    results.errors.push({ poNumber, error: 'PO not found' });
                    continue;
                }

                for (const item of po.items) {
                    // Idempotency check - skip if inventory already exists for this chemical
                    const existing = await Inventory.findOne({ chemicalId: item.chemicalId, location: 'main' }).session(session);
                    if (existing && existing.quantityOnHand > 0) {
                        results.skipped.push({ poNumber, product: item.productName, qty: existing.quantityOnHand });
                        continue;
                    }

                    await receiveInventory({
                        chemicalId: item.chemicalId,
                        productName: item.productName,
                        packSize: item.packSize,
                        unit: item.unit,
                        quantity: item.quantityOrdered,
                        unitCost: item.pricePerUnit,
                        location: 'main',
                        purchaseOrderId: po._id,
                        poNumber: po.poNumber,
                        supplierName: po.supplier?.name || '',
                        userId: req.user._id,
                        session
                    });

                    results.received.push({ poNumber, product: item.productName, qty: item.quantityOrdered, cost: item.pricePerUnit });
                }

                // Mark PO as received
                po.status = 'received';
                po.receivedDate = new Date();
                await po.save({ session });
            }
        });

        res.json({
            message: 'March 2026 inventory backfill complete',
            summary: {
                received: results.received.length,
                skipped: results.skipped.length,
                errors: results.errors.length
            },
            results
        });
    } catch (error) {
        res.status(500).json({ error: error.message, partial: results });
    } finally {
        session.endSession();
    }
});

// Seed or update the milo 2-pass program (KSU-based, NE Colorado dryland).
// Idempotent: finds the program by name, updates if exists, creates if not.
// Uses the real schema field names (suggestedRate, deliveryWindow, isAdjuvant,
// precautions) added in commit 14cd798.
app.post('/api/admin/seed-milo-program', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const miloProgram = {
            name: 'Milo 2-Pass Program - Hardy Economical',
            crop: 'milo',
            type: 'template',
            isPublic: true,
            description: 'KSU-based 2-pass program for NE Colorado dryland milo. Pass 1 burndown 30 days before planting, Pass 2 at-planting pre-emerge. Requires Concep-safened seed.',
            applications: [
                {
                    name: 'Pass 1 — Pre-Plant Burndown',
                    timing: '30 days before planting (Early-Mid April)',
                    deliveryWindow: 'Late March',
                    chemicals: [
                        { productName: 'XSATE Glyphosate 53.8%', suggestedRate: 22, rateUnit: 'oz/acre', notes: 'Kills emerged weeds' },
                        { productName: 'Atrazine 4L', suggestedRate: 1, rateUnit: 'qt/acre', notes: 'Residual broadleaf - pigweed, ragweed, mustards' },
                        { productName: 'Flumioxazin 51% WDG', suggestedRate: 2, rateUnit: 'oz/acre', notes: 'Palmer amaranth, kochia, marestail residual. MUST be 30 days before planting.' },
                        { productName: 'Dicamba 49.8% SL', suggestedRate: 4, rateUnit: 'oz/acre', notes: 'Broadleaf burndown boost' },
                        { productName: 'Hydrovant fA', suggestedRate: 1.28, rateUnit: 'fl oz/acre', isAdjuvant: true, notes: 'Drift reduction adjuvant' }
                    ]
                },
                {
                    name: 'Pass 2 — At-Planting / Pre-Emerge',
                    timing: 'Mid May. Apply after seed germination but before crop emergence. Dicamba must be applied in this window — after germination, before emergence — to avoid crop injury.',
                    deliveryWindow: 'Early May',
                    chemicals: [
                        { productName: 'S-Metolachlor (Dual II Magnum)', suggestedRate: 1.33, rateUnit: 'pt/acre' },
                        { productName: 'Meso 4SC', suggestedRate: 6, rateUnit: 'fl oz/acre' },
                        { productName: 'Atrazine 4L', suggestedRate: 1, rateUnit: 'qt/acre' },
                        { productName: 'XSATE Glyphosate 53.8%', suggestedRate: 28, rateUnit: 'fl oz/acre' },
                        { productName: 'Dicamba 49.8% SL', suggestedRate: 6, rateUnit: 'fl oz/acre' },
                        { productName: 'Hydrovant fA', suggestedRate: 1.28, rateUnit: 'fl oz/acre', isAdjuvant: true }
                    ]
                }
            ],
            precautions: [
                'CONCEP-SAFENED SEED REQUIRED - S-Metolachlor (Dual II Magnum) will injure milo without Concep III safener on seed. Corn safener does NOT work.',
                'FLUMIOXAZIN 30-DAY RULE - Must be applied minimum 30 days before planting. At least 1 inch rainfall required between application and planting.',
                'NO POST-EMERGE GRASS CONTROL - There are no herbicides labeled for post-emergence grass control in conventional grain sorghum. Pass 1 and Pass 2 residuals are your only grass protection.',
                'DICAMBA WAIT - 15-day waiting period between dicamba application and sorghum planting when using 8 fl oz Clarity. At 4 oz rate, 7-day wait recommended.',
                'ATRAZINE RUNOFF - In sensitive watersheds, do not exceed 1 lb ai/acre at planting due to runoff risk.',
                'GRAZING - Do not graze sorghum forage for 60 days after atrazine application.',
                'SCOUT 14-21 days after each application. Adjust rates based on soil type, organic matter, and weed pressure. Label is the law.'
            ]
        };

        // Link chemicals to their catalog IDs where possible (for cost calculations)
        for (const app of miloProgram.applications) {
            for (const chem of app.chemicals) {
                const catalogMatch = await Chemical.findOne({ productName: chem.productName }).select('_id packSize unit unitsPerPack').lean();
                if (catalogMatch) {
                    chem.chemicalId = catalogMatch._id;
                    chem.packSize = catalogMatch.packSize;
                    chem.unit = catalogMatch.unit;
                    chem.unitsPerPack = catalogMatch.unitsPerPack;
                }
            }
        }

        const existing = await SprayProgram.findOne({ name: miloProgram.name });
        if (existing) {
            Object.assign(existing, miloProgram);
            existing.updatedAt = new Date();
            await existing.save();
            return res.json({ message: 'Milo program updated', id: existing._id, program: existing });
        }

        const program = new SprayProgram({
            ...miloProgram,
            createdBy: req.user._id
        });
        await program.save();
        res.json({ message: 'Milo program created', id: program._id, program });
    } catch (error) {
        console.error('seed-milo-program error:', error);
        res.status(500).json({ error: error.message });
    }
});

// Seed Field Pea Pre-Emerge program. Single-pass pre-emerge weed control for
// field peas. Applied at planting before pea emergence. Idempotent: updates
// the existing doc in-place via Object.assign (same pattern as seed-milo-program)
// so re-runs pick up spec changes — including unitsPerPack backfill.
app.post('/api/admin/seed-field-pea-program', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const programSpec = {
            name: 'Field Pea Pre-Emerge Program',
            crop: 'fieldpeas',
            description: 'Pre-emerge weed control for field peas. Apply at planting before pea emergence. Proven on this crop in NE Colorado.',
            type: 'template',
            isPublic: true,
            isActive: true,
            applications: [
                {
                    name: 'Pass 1: Pre-Emerge',
                    timing: 'At planting — apply before pea emergence. Works in the soil ahead of germinating weeds.',
                    deliveryWindow: 'Early May',
                    chemicals: [
                        { productName: 'Sulfentrazone 39.6% SC', suggestedRate: 6, rateUnit: 'fl oz/acre' },
                        { productName: 'S-Metolachlor (Dual II Magnum)', suggestedRate: 21, rateUnit: 'fl oz/acre' },
                        { productName: 'XSATE Glyphosate 53.8%', suggestedRate: 21, rateUnit: 'fl oz/acre' },
                        { productName: 'Hydrovant fA', suggestedRate: 1.28, rateUnit: 'fl oz/acre', isAdjuvant: true }
                    ]
                }
            ],
            precautions: [
                'SULFENTRAZONE — 18-month rotation restriction to corn and sorghum. Safe to wheat the following fall at labeled rates.',
                'S-METOLACHLOR (Dual II Magnum) — labeled for field peas. No seed safener required for peas (safener required for sorghum only).',
                'Confirm your field pea variety tolerance with your seed rep before application.',
                'Activation requires rainfall or irrigation within 7 days of application for best residual control.',
                'Avoid sandy soils or soils with pH above 7.5 for sulfentrazone — binding is reduced and crop injury risk increases.'
            ],
            rotationRestrictions: 'Corn/Sorghum: 18 months after sulfentrazone. Wheat: 4 months. Soybeans: 12 months. Always check the full sulfentrazone label for your planned rotation.',
            grazingRestrictions: 'Do not graze treated areas or cut for hay for 28 days after sulfentrazone application.',
            groundType: 'Field pea ground with annual grass and broadleaf pressure. Medium to heavy textured soils preferred for sulfentrazone. Avoid coarse sands or high-pH soils.'
        };

        // Link chemicals to catalog (same pattern as seed-milo-program).
        // Mutates programSpec.applications in place before save/assign.
        for (const app of programSpec.applications) {
            for (const chem of app.chemicals) {
                const catalogMatch = await Chemical.findOne({ productName: chem.productName }).select('_id packSize unit unitsPerPack').lean();
                if (catalogMatch) {
                    chem.chemicalId = catalogMatch._id;
                    chem.packSize = catalogMatch.packSize;
                    chem.unit = catalogMatch.unit;
                    chem.unitsPerPack = catalogMatch.unitsPerPack;
                }
            }
        }

        const existing = await SprayProgram.findOne({ name: programSpec.name });
        if (existing) {
            Object.assign(existing, programSpec);
            existing.updatedAt = new Date();
            await existing.save();
            return res.json({ message: 'Field Pea program updated', id: existing._id, program: existing });
        }

        const program = new SprayProgram({
            ...programSpec,
            createdBy: req.user._id
        });
        await program.save();
        res.json({ message: 'Field Pea Pre-Emerge Program seeded successfully', id: program._id, program });
    } catch (error) {
        console.error('seed-field-pea-program error:', error);
        res.status(500).json({ error: error.message });
    }
});

// Transfer inventory between locations
app.post('/api/admin/inventory/transfer', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { chemicalId, quantity, fromLocation, toLocation, notes, fromRepId, toRepId } = req.body;

        if (!chemicalId || !quantity || !fromLocation || !toLocation) {
            return res.status(400).json({ error: 'chemicalId, quantity, fromLocation, and toLocation are required' });
        }
        if (fromLocation === toLocation) {
            return res.status(400).json({ error: 'From and to locations must be different' });
        }
        if (quantity <= 0) {
            return res.status(400).json({ error: 'Quantity must be positive' });
        }

        // Deduct from source
        const sourceInv = await Inventory.findOne({ chemicalId, location: fromLocation });
        if (!sourceInv) {
            return res.status(400).json({ error: `No inventory at ${fromLocation}` });
        }
        if (sourceInv.quantityAvailable < quantity) {
            return res.status(400).json({ error: `Insufficient stock at ${fromLocation}. Available: ${sourceInv.quantityAvailable}` });
        }

        sourceInv.quantityOnHand -= quantity;
        sourceInv.quantityAvailable = sourceInv.quantityOnHand - sourceInv.quantityReserved;
        sourceInv.updatedAt = new Date();
        await sourceInv.save();

        // Add to destination
        let destInv = await Inventory.findOne({ chemicalId, location: toLocation });
        if (!destInv) {
            destInv = new Inventory({
                chemicalId,
                productName: sourceInv.productName,
                packSize: sourceInv.packSize,
                unit: sourceInv.unit,
                location: toLocation,
                quantityOnHand: 0,
                quantityReserved: 0,
                quantityAvailable: 0,
                averageCost: sourceInv.averageCost,
                lastCost: sourceInv.lastCost
            });
        }
        destInv.quantityOnHand += quantity;
        destInv.quantityAvailable = destInv.quantityOnHand - destInv.quantityReserved;
        destInv.averageCost = destInv.averageCost || sourceInv.averageCost;
        if (toRepId) destInv.distributorId = toRepId;
        destInv.updatedAt = new Date();
        await destInv.save();

        // Update source distributorId if transferring to a different rep
        if (fromRepId) {
            sourceInv.distributorId = fromRepId;
            await sourceInv.save();
        }

        // Audit trail - source
        await new InventoryTransaction({
            inventoryId: sourceInv._id,
            chemicalId,
            productName: sourceInv.productName,
            type: 'transfer',
            quantityChange: -quantity,
            previousQuantity: sourceInv.quantityOnHand + quantity,
            newQuantity: sourceInv.quantityOnHand,
            unitCost: sourceInv.averageCost,
            totalCost: quantity * sourceInv.averageCost,
            referenceType: 'Transfer',
            location: fromLocation,
            fromLocation,
            toLocation,
            notes: notes || `Transfer to ${toLocation}`,
            createdBy: req.user._id
        }).save();

        // Audit trail - destination
        await new InventoryTransaction({
            inventoryId: destInv._id,
            chemicalId,
            productName: destInv.productName,
            type: 'transfer',
            quantityChange: quantity,
            previousQuantity: destInv.quantityOnHand - quantity,
            newQuantity: destInv.quantityOnHand,
            unitCost: sourceInv.averageCost,
            totalCost: quantity * sourceInv.averageCost,
            referenceType: 'Transfer',
            location: toLocation,
            fromLocation,
            toLocation,
            notes: notes || `Transfer from ${fromLocation}`,
            createdBy: req.user._id
        }).save();

        // Create ledger entries for transfer between reps
        const transferValue = Math.round(quantity * (sourceInv.averageCost || 0) * 100) / 100;
        const productLabel = `${sourceInv.productName} (${quantity} ${sourceInv.unit})`;

        if (fromRepId && transferValue > 0) {
            // Credit the sender - they gave product, reducing what they owe
            await createLedgerEntry({
                representativeId: fromRepId,
                description: `Transfer OUT: ${productLabel} to ${toLocation}`,
                amount: transferValue,
                type: 'credit',
                category: 'adjustment',
                referenceType: 'Manual',
                createdBy: req.user._id,
                notes: notes || `Inventory transferred from ${fromLocation} to ${toLocation}`
            });
        }

        if (toRepId && transferValue > 0) {
            // Debit the receiver - they got product, increasing what they owe
            await createLedgerEntry({
                representativeId: toRepId,
                description: `Transfer IN: ${productLabel} from ${fromLocation}`,
                amount: transferValue,
                type: 'debit',
                category: 'adjustment',
                referenceType: 'Manual',
                createdBy: req.user._id,
                notes: notes || `Inventory received from ${fromLocation} to ${toLocation}`
            });
        }

        res.json({
            message: `Transferred ${quantity} ${sourceInv.unit} of ${sourceInv.productName} from ${fromLocation} to ${toLocation}`,
            transferValue,
            source: sourceInv,
            destination: destInv
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Receive Purchase Order - Add items to inventory
app.post('/api/admin/purchase-orders/:id/receive', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { items, location, notes } = req.body;
        // items: [{ itemIndex: 0, quantityReceived: 10, lotNumber: 'ABC123' }, ...]

        const po = await PurchaseOrder.findById(req.params.id).populate('supplierId', 'name');
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        const results = [];

        for (const receiveItem of items) {
            const poItem = po.items[receiveItem.itemIndex];
            if (!poItem) {
                return res.status(400).json({ error: `Invalid item index: ${receiveItem.itemIndex}` });
            }

            // Get chemicalId - use from PO item, or look up by product name
            let chemicalId = poItem.chemicalId;
            if (!chemicalId && poItem.productName) {
                // Try to find chemical by product name (fallback for old POs without chemicalId)
                const chemical = await Chemical.findOne({
                    productName: { $regex: new RegExp(`^${poItem.productName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, 'i') }
                });
                if (chemical) {
                    chemicalId = chemical._id;
                    // Update the PO item with the found chemicalId for future reference
                    poItem.chemicalId = chemicalId;
                } else {
                    console.warn(`Could not find chemical for product: ${poItem.productName}`);
                    return res.status(400).json({
                        error: `Product "${poItem.productName}" not found in catalog. Please add it to Products first.`
                    });
                }
            }

            if (!chemicalId) {
                return res.status(400).json({
                    error: `Missing product reference for item: ${poItem.productName || 'Unknown'}`
                });
            }

            const quantityReceived = receiveItem.quantityReceived || poItem.quantityOrdered;

            // Add to inventory with batch tracking
            const result = await receiveInventory({
                chemicalId: chemicalId,
                productName: poItem.productName,
                packSize: poItem.packSize,
                unit: poItem.unit,
                quantity: quantityReceived,
                unitCost: poItem.pricePerUnit,
                location: location || 'main',
                purchaseOrderId: po._id,
                poNumber: po.poNumber,
                lotNumber: receiveItem.lotNumber || '',
                supplierName: po.supplierId?.name || po.supplierName || '',
                userId: req.user._id
            });

            results.push({
                productName: poItem.productName,
                quantityReceived,
                inventory: result.inventory,
                batch: result.batch
            });
        }

        // Track received quantities on each PO item
        for (const receiveItem of items) {
            const poItem = po.items[receiveItem.itemIndex];
            if (poItem) {
                const qtyReceived = receiveItem.quantityReceived || poItem.quantityOrdered;
                poItem.quantityReceived = (poItem.quantityReceived || 0) + qtyReceived;
            }
        }

        // Determine PO status based on total received vs ordered
        const allFullyReceived = po.items.every(item =>
            (item.quantityReceived || 0) >= item.quantityOrdered
        );
        const anyReceived = po.items.some(item => (item.quantityReceived || 0) > 0);

        if (allFullyReceived) {
            po.status = 'received';
            po.receivedDate = new Date();
        } else if (anyReceived) {
            po.status = 'partial_received';
        }

        po.updatedBy = req.user._id;
        po.updatedAt = new Date();
        if (notes) po.internalNotes = (po.internalNotes || '') + '\n' + notes;

        await po.save();

        res.json({
            message: allFullyReceived ? 'All items received successfully' : 'Partial shipment received',
            purchaseOrder: po,
            inventoryUpdates: results
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get products with inventory levels (for Products tab)
app.get('/api/admin/products-with-inventory', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Filter: ?status=active (default) | archived | all
        const statusFilter = (req.query.status || 'active').toLowerCase();
        const query = {};
        if (statusFilter === 'active') query.isActive = true;
        else if (statusFilter === 'archived') query.isActive = false;
        // 'all' leaves query empty

        const chemicals = await Chemical.find(query)
            .sort({ productName: 1, packSize: 1 });

        // Get inventory for all chemicals
        const inventoryData = await Inventory.find({}).lean();
        const inventoryMap = {};
        for (const inv of inventoryData) {
            const key = inv.chemicalId.toString();
            if (!inventoryMap[key]) inventoryMap[key] = [];
            inventoryMap[key].push(inv);
        }

        // Get sales data
        const salesData = await ChemicalOrder.aggregate([
            { $match: { status: { $nin: ['cancelled', 'draft'] } } },
            { $unwind: '$items' },
            { $group: {
                _id: '$items.chemicalId',
                unitsSold: { $sum: '$items.quantity' },
                totalRevenue: { $sum: '$items.totalPrice' }
            }}
        ]);

        const salesMap = {};
        for (const s of salesData) {
            if (s._id) salesMap[s._id.toString()] = { unitsSold: s.unitsSold, totalRevenue: s.totalRevenue };
        }

        const products = chemicals.map(c => {
            const inventoryRecords = inventoryMap[c._id.toString()] || [];
            const totalOnHand = inventoryRecords.reduce((sum, inv) => sum + (inv.quantityOnHand || 0), 0);
            const totalAvailable = inventoryRecords.reduce((sum, inv) => sum + (inv.quantityAvailable || 0), 0);

            return {
                _id: c._id,
                productName: c.productName,
                sourceSupplier: c.sourceSupplier,
                category: c.category,
                packSize: c.packSize,
                unit: c.unit,
                costPrice: serializeMoney(c.costPrice),
                adminPrice: serializeMoney(c.adminPrice),
                adminMargin: c.adminMargin,
                sellPrice: serializeMoney(c.sellPrice),
                margin: c.margin,
                activeIngredients: c.activeIngredients,
                isActive: c.isActive,
                // Inventory data
                quantityOnHand: totalOnHand,
                quantityAvailable: totalAvailable,
                inventoryByLocation: inventoryRecords.map(inv => ({
                    location: inv.location,
                    onHand: inv.quantityOnHand,
                    available: inv.quantityAvailable
                })),
                // Sales data
                unitsSold: salesMap[c._id.toString()]?.unitsSold || 0,
                totalRevenue: salesMap[c._id.toString()]?.totalRevenue || 0
            };
        });

        res.json(products);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ EMAIL LOG API ENDPOINT ============

// Paginated email audit log for admins. Filters: status, q (substring match
// on to/subject), since/until date range. Superadmins see everything;
// non-superadmins see only logs where the `to` address matches one of their
// assigned customers' emails.
app.get('/api/admin/email-log', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const page = Math.max(1, parseInt(req.query.page) || 1);
        const limit = Math.min(200, Math.max(1, parseInt(req.query.limit) || 50));
        const skip = (page - 1) * limit;

        const query = {};
        if (req.query.status) query.status = req.query.status;
        if (req.query.q) {
            const rx = new RegExp(String(req.query.q).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i');
            query.$or = [{ to: rx }, { subject: rx }];
        }
        if (req.query.since) {
            const d = new Date(req.query.since);
            if (!isNaN(d)) query.sentAt = { ...(query.sentAt || {}), $gte: d };
        }
        if (req.query.until) {
            const d = new Date(req.query.until);
            if (!isNaN(d)) query.sentAt = { ...(query.sentAt || {}), $lte: d };
        }

        // Non-superadmin scoping - only logs addressed to their customers
        if (req.user.role !== 'superadmin') {
            const customers = await User.find({ representative: req.user._id }).select('email');
            const emails = customers.map(c => c.email).filter(Boolean);
            query.to = { $in: emails };
        }

        const [total, rows] = await Promise.all([
            EmailLog.countDocuments(query),
            EmailLog.find(query).sort({ sentAt: -1 }).skip(skip).limit(limit).lean()
        ]);

        res.json({ page, limit, total, rows });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ INVOICE API ENDPOINTS ============

// Get all invoices
app.get('/api/admin/invoices', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, customerId } = req.query;
        let query = {};

        if (status) query.status = status;
        if (customerId) query.customerId = customerId;

        // For non-superadmin, only show their customers' invoices
        if (req.user.role !== 'superadmin') {
            const customers = await User.find({ representative: req.user._id }).select('_id');
            const customerIds = customers.map(c => c._id);
            query.customerId = { $in: customerIds };
        }

        const invoices = await Invoice.find(query)
            .populate('customerId', 'name email phone')
            .populate('representativeId', 'name email')
            .sort({ invoiceDate: -1 });

        res.json(invoices);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Customer-facing: get the invoice for one of their orders (or admin/rep lookup)
// Returns 404 if no invoice exists yet - frontend falls back to client-side synthesis
// Returns 403 if the user doesn't own the order
app.get('/api/invoices/by-order/:orderId', authMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findOne({ orderId: req.params.orderId })
            .populate('customerId', 'name email phone farm address')
            .populate('representativeId', 'name email phone');

        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        // Ownership: customer on the invoice, OR admin/superadmin/distributor
        const isOwner = invoice.customerId?._id?.toString() === req.user._id.toString();
        const isAdmin = ['admin', 'superadmin', 'distributor'].includes(req.user.role);
        if (!isOwner && !isAdmin) {
            return res.status(403).json({ error: 'Not authorized to view this invoice' });
        }

        res.json(invoice);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single invoice
app.get('/api/admin/invoices/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id)
            .populate('customerId', 'name email phone farm address')
            .populate('representativeId', 'name email phone')
            .populate('orderId');

        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        res.json(invoice);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create invoice from order
app.post('/api/admin/invoices/from-order/:orderId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Try ChemicalOrder first, then Order
        let order = await ChemicalOrder.findById(req.params.orderId)
            .populate('userId', 'name email phone address farm');

        let isChemicalOrder = !!order;

        if (!order) {
            // Try regular Order model
            order = await Order.findById(req.params.orderId)
                .populate('userId', 'name email phone farm');
        }

        if (!order) {
            return res.status(404).json({ error: 'Order not found' });
        }

        // Check if invoice already exists for this order (idempotency). Backfill
        // the order -> invoice back-link before reporting it already exists.
        const existing = await Invoice.findOne({ orderId: order._id });
        if (existing) {
            await linkOrderToInvoice(order, existing);
            return res.status(400).json({ error: 'Invoice already exists for this order', invoiceId: existing._id });
        }

        const invoiceNumber = await generateInvoiceNumber();
        const customer = order.userId;

        let invoiceItems = [];
        let subtotal = 0;
        let total = 0;
        let orderNumber = '';

        if (isChemicalOrder) {
            // ChemicalOrder has items array - enrich with cost/margin data from catalog
            const chemicalIds = order.items.map(i => i.chemicalId).filter(Boolean);
            const chemicalsMap = {};
            if (chemicalIds.length > 0) {
                const chems = await Chemical.find({ _id: { $in: chemicalIds } }).lean();
                chems.forEach(c => { chemicalsMap[c._id.toString()] = c; });
            }

            invoiceItems = order.items.map(item => {
                const chem = item.chemicalId ? chemicalsMap[item.chemicalId.toString()] : null;
                const costPrice = chem?.costPrice || 0;
                const adminPrice = chem?.adminPrice || 0;
                const unitPrice = item.unitPrice || item.pricePerUnit || chem?.sellPrice || 0;
                const qty = item.quantity || 0;
                return {
                    productName: item.productName,
                    description: `${item.packSize || ''} ${item.unit || ''}`.trim(),
                    packSize: item.packSize,
                    unit: item.unit,
                    unitsPerPack: chem?.unitsPerPack || 1,
                    quantity: qty,
                    packQuantity: item.packQuantity || (chem?.unitsPerPack ? Math.ceil(qty / chem.unitsPerPack) : qty),
                    unitPrice,
                    costPrice,
                    adminPrice,
                    totalPrice: qty * unitPrice,
                    margin: (unitPrice - costPrice) * qty
                };
            });
            subtotal = order.subtotal;
            total = order.total;
            orderNumber = order.orderNumber;
        } else {
            // Regular Order has chemicals, seeds, pivotBio arrays
            // Convert chemicals to invoice items
            if (order.chemicals && order.chemicals.length > 0) {
                order.chemicals.forEach(chem => {
                    invoiceItems.push({
                        productName: chem.name,
                        description: `${chem.packageSize} ${chem.packageUnit}`,
                        packSize: `${chem.packageSize}`,
                        unit: chem.packageUnit,
                        quantity: chem.packagesNeeded,
                        unitPrice: chem.pricePerPackage,
                        totalPrice: chem.totalPrice
                    });
                });
            }
            // Convert seeds to invoice items
            if (order.seeds && order.seeds.length > 0) {
                order.seeds.forEach(seed => {
                    invoiceItems.push({
                        productName: seed.name,
                        description: `${seed.crop} seed`,
                        packSize: 'bag',
                        unit: 'bags',
                        quantity: seed.bagsNeeded,
                        unitPrice: seed.pricePerBag,
                        totalPrice: seed.totalPrice
                    });
                });
            }
            // Convert pivotBio to invoice items
            if (order.pivotBio && order.pivotBio.length > 0) {
                order.pivotBio.forEach(pb => {
                    invoiceItems.push({
                        productName: pb.product,
                        description: 'PivotBio',
                        packSize: 'unit',
                        unit: 'units',
                        quantity: Math.ceil(pb.totalAmount),
                        unitPrice: pb.pricePerUnit,
                        totalPrice: pb.totalPrice
                    });
                });
            }
            subtotal = order.totalCost || Number(invoiceItems.reduce((sum, item) => sum.plus(new Decimal(item.totalPrice || 0)), new Decimal(0)).toFixed(2));
            total = subtotal;
            orderNumber = `ORD-${order._id.toString().slice(-8).toUpperCase()}`;
        }

        const invoice = new Invoice({
            invoiceNumber,
            customerId: customer._id,
            customerName: customer.name,
            customerEmail: customer.email,
            customerPhone: customer.phone,
            customerAddress: customer.address,
            orderId: order._id,
            orderNumber: orderNumber,
            representativeId: order.representativeId,
            items: invoiceItems,
            subtotal: subtotal,
            discount: order.discount || 0,
            total: total,
            amountDue: total - (order.discount || 0),
            dueDate: new Date(Date.now() + 30 * 24 * 60 * 60 * 1000), // 30 days
            createdBy: req.user._id
        });

        await invoice.save();
        await linkOrderToInvoice(order, invoice);

        res.status(201).json(invoice);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create manual invoice
// Server-authoritative discount recompute, shared by invoice create and draft
// edit. When a discount code is applied, recompute each line's unit price from
// the authoritative Chemical record keyed by chemicalId - never trust the
// client price, and never match by name (names aren't unique). NoDistMarg ->
// adminPrice (distributor margin removed); AtcostAP -> costPrice (no markup).
// All-or-nothing: returns { error } (a 400 message) if any line can't be
// priced, otherwise { pricedItems }.
async function priceInvoiceItemsForDiscount(items, discountCode) {
    const code = (discountCode || '').trim().toUpperCase();
    if (code !== 'NODISTMARG' && code !== 'ATCOSTAP') {
        return { pricedItems: items };
    }
    const field = code === 'NODISTMARG' ? 'adminPrice' : 'costPrice';
    const label = field === 'adminPrice' ? 'distributor-margin (admin) price' : 'cost price';
    const pricedItems = [];
    for (const item of items) {
        if (!item.chemicalId) {
            return { error: `Cannot apply ${discountCode}: line "${item.productName || 'unknown'}" has no product reference. Remove and re-add the item, then re-apply the code.` };
        }
        const chem = await Chemical.findById(item.chemicalId);
        if (!chem) {
            return { error: `Cannot apply ${discountCode}: product not found for "${item.productName || item.chemicalId}".` };
        }
        const authPrice = Number(chem[field]);
        if (!(authPrice > 0)) {
            return { error: `Cannot apply ${discountCode}: no ${label} on file for "${chem.productName}".` };
        }
        pricedItems.push({ ...item, unitPrice: authPrice });
    }
    return { pricedItems };
}

app.post('/api/admin/invoices', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { customerId, items, discount, discountReason, discountCode, notes, dueDate, representativeId } = req.body;

        const customer = await User.findById(customerId);
        if (!customer) {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Server authority for discount codes (see priceInvoiceItemsForDiscount).
        const { pricedItems, error: priceError } = await priceInvoiceItemsForDiscount(items, discountCode);
        if (priceError) return res.status(400).json({ error: priceError });

        const invoiceNumber = await generateInvoiceNumber();

        // Calculate totals from the (server-priced) items
        const subtotal = Number(pricedItems.reduce((sum, item) => sum.plus(new Decimal(item.quantity || 0).times(item.unitPrice || 0)), new Decimal(0)).toFixed(2));
        const total = Number(new Decimal(subtotal).minus(discount || 0).toFixed(2));

        // Determine representative: allow superadmin to specify, otherwise use customer's rep or current user
        let repId = customer.representative || req.user._id;
        if (req.user.role === 'superadmin' && representativeId) {
            repId = representativeId;
        }

        const invoice = new Invoice({
            invoiceNumber,
            customerId: customer._id,
            customerName: customer.name,
            customerEmail: customer.email,
            customerPhone: customer.phone,
            customerAddress: customer.address,
            representativeId: repId,
            items: pricedItems.map(item => ({
                ...item,
                totalPrice: Number(new Decimal(item.quantity || 0).times(item.unitPrice || 0).toFixed(2))
            })),
            subtotal,
            discount: discount || 0,
            discountReason,
            total,
            amountDue: total,
            dueDate: dueDate ? new Date(dueDate) : new Date(Date.now() + 30 * 24 * 60 * 60 * 1000),
            notes,
            createdBy: req.user._id
        });

        await invoice.save();

        res.status(201).json(invoice);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Edit a DRAFT invoice in place. Reuses the same server-authoritative discount
// recompute as create, so re-saving a stale draft reprices it against current
// catalog rules. Only drafts are editable; sent/paid/voided are immutable here.
// Updates the existing document - same _id and invoiceNumber (never a new one).
app.put('/api/admin/invoices/:id/edit', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { customerId, items, discount, discountReason, discountCode, notes, dueDate, representativeId } = req.body;

        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }
        if (invoice.status !== 'draft') {
            return res.status(400).json({ error: `Only draft invoices can be edited (this one is "${invoice.status}").` });
        }
        if (!Array.isArray(items) || items.length === 0) {
            return res.status(400).json({ error: 'At least one line item is required.' });
        }

        const customer = await User.findById(customerId || invoice.customerId);
        if (!customer) {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Server authority for discount codes (see priceInvoiceItemsForDiscount).
        const { pricedItems, error: priceError } = await priceInvoiceItemsForDiscount(items, discountCode);
        if (priceError) return res.status(400).json({ error: priceError });

        const subtotal = Number(pricedItems.reduce((sum, item) => sum.plus(new Decimal(item.quantity || 0).times(item.unitPrice || 0)), new Decimal(0)).toFixed(2));
        const total = Number(new Decimal(subtotal).minus(discount || 0).toFixed(2));

        let repId = customer.representative || invoice.representativeId || req.user._id;
        if (req.user.role === 'superadmin' && representativeId) {
            repId = representativeId;
        }

        // Update in place - keep _id and invoiceNumber.
        invoice.customerId = customer._id;
        invoice.customerName = customer.name;
        invoice.customerEmail = customer.email;
        invoice.customerPhone = customer.phone;
        invoice.customerAddress = customer.address;
        invoice.representativeId = repId;
        invoice.items = pricedItems.map(item => ({
            ...item,
            totalPrice: Number(new Decimal(item.quantity || 0).times(item.unitPrice || 0).toFixed(2))
        }));
        invoice.subtotal = subtotal;
        invoice.discount = discount || 0;
        invoice.discountReason = discountReason;
        invoice.total = total;
        invoice.amountDue = Number(new Decimal(total).minus(invoice.amountPaid || 0).toFixed(2));
        if (dueDate) invoice.dueDate = new Date(dueDate);
        invoice.notes = notes;
        invoice.updatedAt = new Date();

        await invoice.save();
        res.json(invoice);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update invoice status
app.put('/api/admin/invoices/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, paymentStatus, amountPaid, paymentMethod, paymentDate, notes } = req.body;

        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        if (status) invoice.status = status;
        if (paymentStatus) invoice.paymentStatus = paymentStatus;
        if (amountPaid !== undefined) {
            invoice.amountPaid = amountPaid;
            invoice.amountDue = Number(new Decimal(invoice.total).minus(amountPaid).toFixed(2));
            if (amountPaid >= invoice.total) {
                invoice.paymentStatus = 'paid';
            } else if (amountPaid > 0) {
                invoice.paymentStatus = 'partial';
            }
        }
        if (paymentMethod) invoice.paymentMethod = paymentMethod;
        if (paymentDate) invoice.paymentDate = new Date(paymentDate);
        if (notes !== undefined) invoice.notes = notes;

        invoice.updatedAt = new Date();
        await invoice.save();

        res.json(invoice);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete a DRAFT invoice. Sent/paid invoices stay - deleting a record that was
// already emailed to a customer would create accounting/audit gaps. Use the
// 'cancelled' status path for those.
app.delete('/api/admin/invoices/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }
        if (invoice.status && invoice.status !== 'draft') {
            return res.status(400).json({
                error: `Cannot delete invoice in status '${invoice.status}'. Only draft invoices can be hard-deleted.`
            });
        }

        const snapshot = {
            invoiceNumber: invoice.invoiceNumber,
            customerName: invoice.customerName,
            total: invoice.total,
            status: invoice.status
        };

        await Invoice.deleteOne({ _id: invoice._id });

        await logAudit({
            action: 'invoice_delete',
            req,
            entityType: 'Invoice',
            entityId: invoice._id,
            entityRef: invoice.invoiceNumber,
            before: snapshot,
            reason: req.body?.reason || `Draft invoice deleted by ${req.user.name}`
        });

        res.json({ message: `Invoice ${snapshot.invoiceNumber} deleted` });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Void a sent or draft invoice. Unlike DELETE (which hard-deletes drafts only),
// void preserves the record for audit and blocks any future Stripe payment
// attempt. Never permitted on paid invoices — those require a Credit Note
// (not yet implemented). amountPaid / amountDue are preserved as-is so a
// partial-pay history is not erased.
app.post('/api/admin/invoices/:id/void', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }
        if (invoice.status === 'voided') {
            return res.status(400).json({ error: 'Invoice is already voided' });
        }
        if (invoice.paymentStatus === 'paid' || invoice.status === 'paid') {
            return res.status(400).json({ error: 'Cannot void a paid invoice. Use a credit note instead.' });
        }

        const reason = (req.body && typeof req.body.reason === 'string') ? req.body.reason.trim() : '';
        const notifyCustomer = req.body && req.body.notifyCustomer !== false; // default true
        const before = { status: invoice.status, paymentStatus: invoice.paymentStatus };

        const now = new Date();
        invoice.status = 'voided';
        invoice.voidedAt = now;
        invoice.voidedBy = req.user._id;
        invoice.voidReason = reason || undefined;
        invoice.updatedAt = now;
        await invoice.save();

        await logAudit({
            action: 'invoice_voided',
            req,
            entityType: 'Invoice',
            entityId: invoice._id,
            entityRef: invoice.invoiceNumber,
            before,
            after: { status: 'voided', voidedAt: now, voidedBy: req.user._id },
            reason: reason || `Invoice voided by ${req.user.name}`
        });

        if (notifyCustomer && invoice.customerEmail) {
            try {
                const transporter = createEmailTransporter();
                if (transporter) {
                    const reasonBlock = reason
                        ? `<p style="margin: 12px 0; color: #555;"><strong>Reason provided:</strong> ${reason.replace(/[<>]/g, '')}</p>`
                        : '';
                    await transporter.sendMail({
                        from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                        to: invoice.customerEmail,
                        subject: `Invoice ${invoice.invoiceNumber} has been voided`,
                        html: `
                            <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 24px;">
                                <h2 style="color: #2d5a27;">Invoice Voided</h2>
                                <p>Hello ${invoice.customerName || 'there'},</p>
                                <p>Invoice <strong>${invoice.invoiceNumber}</strong>${invoice.total ? ` for $${Number(invoice.total).toFixed(2)}` : ''} has been voided and <strong>no payment is due</strong>.</p>
                                ${reasonBlock}
                                <p>If you previously clicked the Pay Now link in the original invoice email, that link will no longer accept payment. If you have questions, reply to this email or contact your representative.</p>
                                <p style="margin-top: 24px; color: #666; font-size: 13px;">Questions? Contact us at contact@acreprofit.com</p>
                            </div>
                        `
                    });
                }
            } catch (emailErr) {
                console.error('[invoice void] customer notification email failed (non-blocking):', emailErr.message);
            }
        }

        res.json({
            message: `Invoice ${invoice.invoiceNumber} voided`,
            invoiceId: invoice._id,
            customerNotified: Boolean(notifyCustomer && invoice.customerEmail)
        });
    } catch (error) {
        console.error('[invoice void]', error);
        res.status(500).json({ error: error.message });
    }
});

// Issue a Credit Note against a paid invoice. Invoice stays paid; CreditNote
// is a sibling ledger entry. Amount capped server-side at the remaining
// uncredited balance so credits can never exceed money received. Stripe
// refund mode calls stripe.refunds.create synchronously; webhook flips
// CreditNote status on settlement. Record-only mode is terminal on issue.
app.post('/api/admin/invoices/:id/credit-notes', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }
        if (invoice.status === 'voided') {
            return res.status(400).json({ error: 'Cannot issue a credit note against a voided invoice' });
        }
        if (invoice.paymentStatus !== 'paid') {
            return res.status(400).json({ error: 'Credit notes can only be issued against paid invoices' });
        }

        const amount = Number(req.body?.amount);
        const reason = (typeof req.body?.reason === 'string') ? req.body.reason.trim() : '';
        const refundMode = req.body?.refundMode;
        const notifyCustomer = req.body?.notifyCustomer !== false; // default true

        if (!Number.isFinite(amount) || amount <= 0) {
            return res.status(400).json({ error: 'Amount must be a positive number' });
        }
        if (!reason) {
            return res.status(400).json({ error: 'Reason is required' });
        }
        if (refundMode !== 'stripe' && refundMode !== 'record_only') {
            return res.status(400).json({ error: "refundMode must be 'stripe' or 'record_only'" });
        }

        const amountPaid = Number(invoice.amountPaid || 0);
        const alreadyCredited = Number(invoice.creditedAmount || 0);
        // Snapshot pre-mutation state for the AuditLog before/after fields.
        // Read these up-front — invoice.paymentStatus is mutated below on
        // full credits, and AuditLog must record the true pre-state.
        const beforePaymentStatus = invoice.paymentStatus;
        const beforeCreditedAmount = alreadyCredited;
        const remaining = Math.round((amountPaid - alreadyCredited) * 100) / 100;
        const roundedAmount = Number(new Decimal(amount).toFixed(2));
        if (roundedAmount > remaining) {
            return res.status(400).json({
                error: `Credit amount $${roundedAmount.toFixed(2)} exceeds remaining uncredited balance $${remaining.toFixed(2)}`
            });
        }

        if (refundMode === 'stripe') {
            if (!stripe) {
                return res.status(400).json({ error: 'Stripe not configured — use record_only mode' });
            }
            if (!invoice.stripePaymentIntentId) {
                return res.status(400).json({ error: 'No Stripe payment intent on invoice — use record_only mode' });
            }
        }

        const creditNoteNumber = await generateCreditNoteNumber();
        const creditNote = new CreditNote({
            creditNoteNumber,
            invoiceId: invoice._id,
            invoiceNumber: invoice.invoiceNumber,
            customerId: invoice.customerId,
            customerName: invoice.customerName,
            customerEmail: invoice.customerEmail,
            amount: roundedAmount,
            reason,
            refundMode,
            status: refundMode === 'record_only' ? 'record_only' : 'issued',
            stripePaymentIntentId: invoice.stripePaymentIntentId,
            issuedBy: req.user._id,
            issuedByName: req.user.name
        });

        if (refundMode === 'stripe') {
            try {
                const refund = await stripe.refunds.create({
                    payment_intent: invoice.stripePaymentIntentId,
                    // Stripe API expects integer cents — leave as Number arithmetic, do not convert to Decimal.
                    amount: Math.round(roundedAmount * 100),
                    metadata: {
                        creditNoteNumber,
                        invoiceId: String(invoice._id),
                        invoiceNumber: invoice.invoiceNumber || ''
                    }
                });
                creditNote.stripeRefundId = refund.id;
                creditNote.stripeRefundStatus = refund.status;
                // ACH refunds return status='pending'; card usually 'succeeded' or 'pending'.
                if (refund.status === 'succeeded') {
                    creditNote.status = 'refund_completed';
                    creditNote.refundCompletedAt = new Date();
                } else {
                    creditNote.status = 'refund_pending';
                }
            } catch (stripeErr) {
                console.error('[credit note] stripe.refunds.create failed:', stripeErr.message);
                return res.status(502).json({ error: `Stripe refund failed: ${stripeErr.message}` });
            }
        }

        await creditNote.save();

        // Increment invoice.creditedAmount. If cumulative credits reach the
        // full amountPaid, flip paymentStatus to 'refunded' so filters/reports
        // can surface fully-refunded invoices.
        invoice.creditedAmount = Math.round((alreadyCredited + roundedAmount) * 100) / 100;
        if (invoice.creditedAmount >= amountPaid - 0.005) {
            invoice.paymentStatus = 'refunded';
        }
        invoice.updatedAt = new Date();
        await invoice.save();

        await logAudit({
            action: 'credit_note_issued',
            req,
            entityType: 'CreditNote',
            entityId: creditNote._id,
            entityRef: creditNoteNumber,
            amount: roundedAmount,
            before: { invoiceCreditedAmount: beforeCreditedAmount, invoicePaymentStatus: beforePaymentStatus },
            after: { invoiceCreditedAmount: invoice.creditedAmount, creditNoteStatus: creditNote.status, refundMode },
            reason
        });

        if (notifyCustomer && invoice.customerEmail) {
            try {
                const transporter = createEmailTransporter();
                if (transporter) {
                    // Defensive: invoice.paymentMethod is a freeform String (no enum).
                    // Current Stripe webhook writes 'stripe_ach' / 'stripe' consistently,
                    // but admin endpoints and legacy data can produce bare values like
                    // 'ach'. Match on substring so ACH is detected regardless of prefix.
                    const pm = (invoice.paymentMethod || '').toLowerCase();
                    const isAch = pm.includes('ach') || pm.includes('bank');
                    const settlementNote = refundMode === 'stripe'
                        ? (isAch
                            ? '<p>Funds will return to your bank account via ACH in 5–7 business days.</p>'
                            : '<p>Funds will return to your card in 5–10 business days, depending on your bank.</p>')
                        : '<p>Your representative will coordinate the refund with you directly.</p>';
                    const safeReason = reason.replace(/[<>]/g, '');
                    await transporter.sendMail({
                        from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                        to: invoice.customerEmail,
                        subject: `Credit issued on invoice ${invoice.invoiceNumber}`,
                        html: `
                            <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 24px;">
                                <h2 style="color: #2d5a27;">Credit Note Issued</h2>
                                <p>Hello ${invoice.customerName || 'there'},</p>
                                <p>A credit of <strong>$${roundedAmount.toFixed(2)}</strong> has been issued against invoice <strong>${invoice.invoiceNumber}</strong>.</p>
                                <p><strong>Credit note:</strong> ${creditNoteNumber}<br>
                                <strong>Reason:</strong> ${safeReason}</p>
                                ${settlementNote}
                                <p style="margin-top: 24px; color: #666; font-size: 13px;">Questions? Reply to this email or contact us at contact@acreprofit.com</p>
                            </div>
                        `
                    });
                    creditNote.customerEmailSent = true;
                    creditNote.customerEmailSentAt = new Date();
                    await creditNote.save();
                }
            } catch (emailErr) {
                console.error('[credit note] customer email failed:', emailErr.message);
                creditNote.customerEmailError = emailErr.message;
                await creditNote.save();
            }
        }

        res.json({
            message: `Credit note ${creditNoteNumber} issued for $${roundedAmount.toFixed(2)}`,
            creditNoteId: creditNote._id,
            creditNoteNumber,
            status: creditNote.status,
            invoiceCreditedAmount: invoice.creditedAmount,
            invoicePaymentStatus: invoice.paymentStatus,
            customerNotified: Boolean(notifyCustomer && invoice.customerEmail && creditNote.customerEmailSent)
        });
    } catch (error) {
        console.error('[credit note issue]', error);
        res.status(500).json({ error: error.message });
    }
});

// List credit notes for an invoice (admin-only).
app.get('/api/admin/invoices/:id/credit-notes', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const notes = await CreditNote.find({ invoiceId: req.params.id })
            .sort({ createdAt: -1 })
            .lean();
        res.json({ creditNotes: notes });
    } catch (error) {
        console.error('[credit note list]', error);
        res.status(500).json({ error: error.message });
    }
});

// Card payments carry a 3.5% convenience fee passed through to the
// customer as a separate line item. ACH has no surcharge. Rate is a
// constant so the chooser page and the mint path can't drift.
const CARD_SURCHARGE_RATE = 0.035;

// Mint a fresh Stripe Checkout Session for the invoice. Called from the
// Pay Now chooser page once the customer has picked 'ach' or 'card'.
// Always mints fresh (no reuse) because ACH and card sessions carry
// different totals and allowed payment methods. Stores session id + hosted
// URL on the invoice for informational tracking; webhook correlation is
// via metadata.invoiceId, not via the stored ID.

async function ensureInvoiceCheckoutSession(invoice, method) {
    if (!stripe) {
        throw new Error('Stripe not configured (STRIPE_SECRET_KEY missing)');
    }
    if (!invoice) {
        throw new Error('Invoice required');
    }
    if (invoice.paymentStatus === 'paid' || invoice.paymentStatus === 'refunded') {
        return { session: null, url: null, alreadyPaid: true };
    }
    if (invoice.status === 'voided') {
        return { session: null, url: null, voided: true };
    }
    if (method !== 'ach' && method !== 'card') {
        throw new Error(`Invalid payment method: ${method}. Must be 'ach' or 'card'.`);
    }

    const frontend = process.env.FRONTEND_URL || 'https://acreprofit.com';
    const invoiceTotal = Number(invoice.total || 0);
    // Stripe API expects integer cents — leave as Number arithmetic, do not convert to Decimal.
    const amountCents = Math.round(invoiceTotal * 100);
    if (!amountCents || amountCents < 50) {
        // Stripe minimum is $0.50. Guard against zero-total invoices.
        throw new Error(`Invoice total must be at least $0.50 to accept Stripe payment (got $${(amountCents / 100).toFixed(2)})`);
    }

    const surchargeCents = method === 'card'
        // Stripe API expects integer cents — leave as Number arithmetic, do not convert to Decimal.
        ? Math.round(invoiceTotal * CARD_SURCHARGE_RATE * 100)
        : 0;
    const surchargeDollars = surchargeCents / 100;

    const lineItems = [{
        quantity: 1,
        price_data: {
            currency: 'usd',
            unit_amount: amountCents,
            product_data: {
                name: `Invoice ${invoice.invoiceNumber}`,
                description: invoice.customerName ? `Acre Profit - ${invoice.customerName}` : 'Acre Profit'
            }
        }
    }];
    if (surchargeCents > 0) {
        lineItems.push({
            quantity: 1,
            price_data: {
                currency: 'usd',
                unit_amount: surchargeCents,
                product_data: {
                    name: 'Card processing fee',
                    description: '3.5% convenience fee (waived on ACH bank transfers)'
                }
            }
        });
    }

    const paymentMethodTypes = method === 'card' ? ['card'] : ['us_bank_account'];

    // 23 hours out — Stripe caps session.expires_at at 24h.
    const expiresAt = Math.floor(Date.now() / 1000) + 23 * 60 * 60;

    const sharedMetadata = {
        invoiceId: invoice._id.toString(),
        invoiceNumber: invoice.invoiceNumber || '',
        customerId: invoice.customerId ? invoice.customerId.toString() : '',
        paymentMethodChoice: method,
        surchargeAmount: surchargeDollars.toFixed(2)
    };

    const session = await stripe.checkout.sessions.create({
        mode: 'payment',
        payment_method_types: paymentMethodTypes,
        customer_email: invoice.customerEmail || undefined,
        client_reference_id: invoice._id.toString(),
        expires_at: expiresAt,
        line_items: lineItems,
        metadata: sharedMetadata,
        payment_intent_data: {
            metadata: sharedMetadata
        },
        success_url: `${frontend}/invoice-paid.html?invoice=${encodeURIComponent(invoice.invoiceNumber || '')}`,
        cancel_url: `${frontend}/invoice-cancel.html?invoice=${encodeURIComponent(invoice.invoiceNumber || '')}`
    });

    invoice.stripeCheckoutSessionId = session.id;
    invoice.stripeHostedUrl = session.url;
    invoice.stripeCheckoutExpiresAt = new Date(session.expires_at * 1000);
    await invoice.save();

    return { session, url: session.url };
}

// Admin-triggered checkout session creation. Requires a method choice
// (ach or card) since these produce different Stripe sessions with
// different totals (card adds a 3.5% convenience fee).
app.post('/api/admin/invoices/:id/checkout-session', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }
        const method = (req.body && req.body.method) || (req.query && req.query.method);
        const { url, alreadyPaid, voided } = await ensureInvoiceCheckoutSession(invoice, method);
        if (alreadyPaid) {
            return res.status(400).json({ error: 'Invoice is already paid' });
        }
        if (voided) {
            return res.status(400).json({ error: 'Invoice has been voided' });
        }
        res.json({ checkoutUrl: url });
    } catch (err) {
        console.error('[checkout-session]', err.message);
        res.status(400).json({ error: err.message });
    }
});

// Public retail price list. No auth — this is what the acreprofit.com
// /retail-prices.html page renders and is intended to be visible to the
// world (same posture as the hand-maintained /price-list.html already
// publishes). Only products with sellPrice > 0 are returned, so items
// that still need pricing stay out of the public view.
app.get('/api/public/retail-prices', async (req, res) => {
    try {
        const chemicals = await Chemical.find({ sellPrice: { $gt: 0 } })
            .select('productName category unit packSize sellPrice sourceSupplier activeIngredients')
            .sort({ category: 1, productName: 1 })
            .lean();

        const products = chemicals.map(c => ({
            productName: c.productName,
            category: c.category || 'other',
            unit: c.unit || null,
            packSize: c.packSize || null,
            sellPrice: Number(c.sellPrice) || 0,
            activeIngredients: (c.activeIngredients || [])
                .map(ai => ai && ai.name).filter(Boolean)
        }));

        res.set('Cache-Control', 'public, max-age=60');
        res.json({
            generatedAt: new Date().toISOString(),
            count: products.length,
            products
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Public invoice fetch for the Pay Now chooser page. Returns only the
// fields needed to display the choice and price. Invoice _id is a 24-char
// Mongo ObjectId, same threat model as the email's Pay Now link.
app.get('/api/public/invoice/:id', async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        // Engagement signal: a customer loading their pay page is a trustworthy
        // "they saw it" event. Stamp viewedAt on the first view always, and only
        // advance status sent->viewed so we never clobber paid/overdue/voided.
        // Best-effort: a failure here must never break the customer's pay page.
        try {
            const viewUpdate = {};
            if (!invoice.viewedAt) viewUpdate.viewedAt = new Date();
            if (invoice.status === 'sent') viewUpdate.status = 'viewed';
            if (Object.keys(viewUpdate).length) {
                await Invoice.updateOne({ _id: invoice._id }, { $set: viewUpdate });
            }
        } catch (e) {
            console.error('[public invoice] view-stamp failed:', e.message);
        }

        const total = Number(invoice.total || 0);
        const surchargeCard = Number(new Decimal(total).times(CARD_SURCHARGE_RATE).toFixed(2));
        const totalWithCardSurcharge = Math.round((total + surchargeCard) * 100) / 100;
        res.json({
            invoiceNumber: invoice.invoiceNumber || '',
            customerName: invoice.customerName || '',
            total,
            surchargeCard,
            totalWithCardSurcharge,
            surchargeRate: CARD_SURCHARGE_RATE,
            paymentStatus: invoice.paymentStatus,
            status: invoice.status,
            stripeEnabled: !!stripe
        });
    } catch (err) {
        console.error('[public invoice]', err.message);
        res.status(500).json({ error: 'Unable to fetch invoice' });
    }
});

// Public Pay Now redirect. The email button sends customers to the
// chooser page on the frontend; the chooser's ACH/Card links hit this
// endpoint with ?method=ach|card. No method param → redirect back to the
// chooser page (graceful fallback for direct links / old bookmarks).
app.get('/pay-invoice/:id', async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).send('Invoice not found');
        }
        const frontend = process.env.FRONTEND_URL || 'https://acreprofit.com';
        if (invoice.paymentStatus === 'paid' || invoice.paymentStatus === 'refunded') {
            return res.redirect(302, `${frontend}/invoice-paid.html?invoice=${encodeURIComponent(invoice.invoiceNumber || '')}&status=already-paid`);
        }
        // Voided: bounce back to the chooser page, which renders a voided state
        // from /api/public/invoice/:id instead of attempting to mint a session.
        if (invoice.status === 'voided') {
            return res.redirect(302, `${frontend}/pay-invoice.html?invoice=${encodeURIComponent(invoice._id.toString())}`);
        }
        const method = req.query.method;
        if (method !== 'ach' && method !== 'card') {
            return res.redirect(302, `${frontend}/pay-invoice.html?invoice=${encodeURIComponent(invoice._id.toString())}`);
        }
        const { url, voided } = await ensureInvoiceCheckoutSession(invoice, method);
        if (voided) {
            return res.redirect(302, `${frontend}/pay-invoice.html?invoice=${encodeURIComponent(invoice._id.toString())}`);
        }
        return res.redirect(302, url);
    } catch (err) {
        console.error('[pay-invoice]', err.message);
        res.status(500).send('Unable to start payment. Please contact your representative.');
    }
});

// Send invoice to customer
app.post('/api/admin/invoices/:id/send', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const invoice = await Invoice.findById(req.params.id)
            .populate('customerId', 'name email phone')
            .populate('orderId');

        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        // Get customer email
        const customerEmail = invoice.customerEmail || invoice.customerId?.email;
        if (!customerEmail) {
            return res.status(400).json({ error: 'No customer email found' });
        }

        // Format dates
        const invoiceDate = new Date(invoice.invoiceDate || invoice.createdAt).toLocaleDateString('en-US', {
            year: 'numeric', month: 'long', day: 'numeric'
        });
        const dueDate = new Date(invoice.dueDate || new Date(Date.now() + 30 * 24 * 60 * 60 * 1000)).toLocaleDateString('en-US', {
            year: 'numeric', month: 'long', day: 'numeric'
        });

        // Build items table HTML
        const itemsHtml = (invoice.items || []).map(item => `
            <tr>
                <td style="padding: 14px 16px; border-bottom: 1px solid #e0e0e0;">${item.productName || item.description || 'Product'}</td>
                <td style="padding: 14px 16px; border-bottom: 1px solid #e0e0e0; text-align: center;">${item.quantity || 0}</td>
                <td style="padding: 14px 16px; border-bottom: 1px solid #e0e0e0; text-align: right;">$${(item.unitPrice || 0).toFixed(2)}</td>
                <td style="padding: 14px 16px; border-bottom: 1px solid #e0e0e0; text-align: right; font-weight: 600;">$${(item.total || (item.quantity * item.unitPrice) || 0).toFixed(2)}</td>
            </tr>
        `).join('');

        // Calculate totals
        const subtotal = invoice.subtotal || Number(
            (invoice.items || []).reduce(
                (sum, i) => sum.plus(new Decimal(i.total || new Decimal(i.quantity || 0).times(i.unitPrice || 0) || 0)),
                new Decimal(0)
            ).toFixed(2)
        );
        const discount = invoice.discount || 0;
        const total = invoice.total || (subtotal - discount);

        // Get order details if available
        const order = invoice.orderId;
        const crop = order?.programName || 'General';
        const acres = order?.totalAcres || 0;
        const year = order?.year || new Date().getFullYear();

        const frontend = process.env.FRONTEND_URL || 'https://acreprofit.com';
        // Pay Now button sends customers to the chooser page on the frontend
        // domain. The chooser fetches invoice totals and lets the customer
        // pick ACH (free) or card (3.5% convenience fee); the session is
        // minted on method selection, not here. Button shows only if Stripe
        // is configured and the invoice isn't already paid — the chooser
        // page handles stripe-unconfigured gracefully via stripeEnabled flag.
        const showPayNow = !!stripe && invoice.paymentStatus !== 'paid';
        const payNowRedirectUrl = `${frontend}/pay-invoice.html?invoice=${invoice._id}`;

        // Build professional invoice email HTML
        const emailHtml = `
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Arial, sans-serif; background-color: #f5f5f0;">
    <div style="max-width: 700px; margin: 0 auto; background-color: #ffffff;">
        <!-- Header -->
        <div style="background: linear-gradient(135deg, #2d5a27 0%, #1e3d1a 100%); padding: 32px; text-align: center;">
            <h1 style="color: #ffffff; margin: 0; font-size: 28px; letter-spacing: 2px;">ACRE PROFIT</h1>
            <p style="color: rgba(255,255,255,0.9); margin: 8px 0 0 0; font-size: 14px;">Agricultural Chemical Solutions</p>
        </div>

        <!-- Invoice Title Bar -->
        <div style="background-color: #e8b923; padding: 16px 32px; display: flex; justify-content: space-between;">
            <div>
                <h2 style="margin: 0; color: #1a1a1a; font-size: 24px;">INVOICE</h2>
            </div>
            <div style="text-align: right;">
                <p style="margin: 0; font-size: 18px; font-weight: 700; color: #1a1a1a;">${invoice.invoiceNumber}</p>
            </div>
        </div>

        <!-- Content -->
        <div style="padding: 32px;">
            <!-- Info Bar -->
            <div style="background-color: #f5f5f0; border-radius: 12px; padding: 20px; margin-bottom: 28px;">
                <table width="100%" cellpadding="0" cellspacing="0">
                    <tr>
                        <td style="text-align: center; padding: 8px;">
                            <p style="margin: 0; font-size: 12px; color: #666; text-transform: uppercase;">Invoice Date</p>
                            <p style="margin: 4px 0 0 0; font-weight: 600;">${invoiceDate}</p>
                        </td>
                        <td style="text-align: center; padding: 8px;">
                            <p style="margin: 0; font-size: 12px; color: #666; text-transform: uppercase;">Due Date</p>
                            <p style="margin: 4px 0 0 0; font-weight: 600;">${dueDate}</p>
                        </td>
                        <td style="text-align: center; padding: 8px;">
                            <p style="margin: 0; font-size: 12px; color: #666; text-transform: uppercase;">Order #</p>
                            <p style="margin: 4px 0 0 0; font-weight: 600;">${invoice.orderNumber || 'N/A'}</p>
                        </td>
                        <td style="text-align: center; padding: 8px;">
                            <p style="margin: 0; font-size: 12px; color: #666; text-transform: uppercase;">Status</p>
                            <p style="margin: 4px 0 0 0;">
                                <span style="background: ${invoice.paymentStatus === 'paid' ? '#d1fae5' : '#fee2e2'}; color: ${invoice.paymentStatus === 'paid' ? '#065f46' : '#991b1b'}; padding: 4px 12px; border-radius: 20px; font-size: 12px; font-weight: 700;">
                                    ${invoice.paymentStatus === 'paid' ? 'PAID' : 'UNPAID'}
                                </span>
                            </p>
                        </td>
                    </tr>
                </table>
            </div>

            <!-- Addresses -->
            <table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom: 28px;">
                <tr>
                    <td style="width: 48%; vertical-align: top;">
                        <p style="margin: 0 0 12px 0; font-size: 12px; text-transform: uppercase; color: #2d5a27; font-weight: 700; border-bottom: 2px solid #e8b923; padding-bottom: 8px;">Bill To</p>
                        <p style="margin: 0; font-weight: 700; font-size: 18px;">${invoice.customerName || invoice.customerId?.name || 'Customer'}</p>
                        <p style="margin: 4px 0; color: #666;">${invoice.customerFarm || ''}</p>
                        <p style="margin: 4px 0; color: #666;">${customerEmail}</p>
                        <p style="margin: 4px 0; color: #666;">${invoice.customerPhone || invoice.customerId?.phone || ''}</p>
                    </td>
                    <td style="width: 4%;"></td>
                    <td style="width: 48%; vertical-align: top;">
                        <p style="margin: 0 0 12px 0; font-size: 12px; text-transform: uppercase; color: #2d5a27; font-weight: 700; border-bottom: 2px solid #e8b923; padding-bottom: 8px;">From</p>
                        <p style="margin: 0; font-weight: 700; font-size: 18px;">Acre Profit LLC</p>
                        <p style="margin: 4px 0; color: #666;">Agricultural Chemical Distribution</p>
                        <p style="margin: 4px 0; color: #666;">Haxtun, CO</p>
                        <p style="margin: 4px 0; color: #666;">contact@acreprofit.com</p>
                    </td>
                </tr>
            </table>

            <!-- Order Details -->
            <div style="margin-bottom: 28px;">
                <span style="display: inline-block; background: #e8f5e9; color: #2d5a27; padding: 8px 16px; border-radius: 20px; font-weight: 600; margin-right: 8px;">${crop}</span>
                <span style="display: inline-block; background: #e8f5e9; color: #2d5a27; padding: 8px 16px; border-radius: 20px; font-weight: 600; margin-right: 8px;">${acres.toLocaleString()} Acres</span>
                <span style="display: inline-block; background: #e8f5e9; color: #2d5a27; padding: 8px 16px; border-radius: 20px; font-weight: 600;">${year}</span>
            </div>

            <!-- Items Table -->
            <table width="100%" cellpadding="0" cellspacing="0" style="border: 1px solid #e0e0e0; border-radius: 8px; overflow: hidden; margin-bottom: 28px;">
                <thead>
                    <tr style="background-color: #2d5a27;">
                        <th style="padding: 14px 16px; text-align: left; color: white; font-size: 13px; text-transform: uppercase;">Product</th>
                        <th style="padding: 14px 16px; text-align: center; color: white; font-size: 13px; text-transform: uppercase;">Qty</th>
                        <th style="padding: 14px 16px; text-align: right; color: white; font-size: 13px; text-transform: uppercase;">Unit Price</th>
                        <th style="padding: 14px 16px; text-align: right; color: white; font-size: 13px; text-transform: uppercase;">Total</th>
                    </tr>
                </thead>
                <tbody>
                    ${itemsHtml || '<tr><td colspan="4" style="padding: 20px; text-align: center; color: #666;">No items</td></tr>'}
                </tbody>
            </table>

            <!-- Totals -->
            <div style="display: flex; justify-content: flex-end;">
                <div style="width: 280px; background: #f5f5f0; border-radius: 12px; padding: 20px;">
                    <div style="display: flex; justify-content: space-between; padding: 8px 0;">
                        <span>Subtotal</span>
                        <span>$${subtotal.toFixed(2)}</span>
                    </div>
                    ${discount > 0 ? `
                    <div style="display: flex; justify-content: space-between; padding: 8px 0; color: #059669;">
                        <span>Discount</span>
                        <span>-$${discount.toFixed(2)}</span>
                    </div>
                    ` : ''}
                    <div style="display: flex; justify-content: space-between; padding: 12px 0; margin-top: 8px; border-top: 2px solid #2d5a27; font-size: 20px; font-weight: 700; color: #2d5a27;">
                        <span>Total Due</span>
                        <span>$${total.toFixed(2)}</span>
                    </div>
                </div>
            </div>

            <!-- Payment Info -->
            ${invoice.paymentStatus === 'paid' ? `
            <div style="background: #d1fae5; border: 1px solid #10b981; border-radius: 12px; padding: 20px; margin: 28px 0; text-align: center;">
                <h4 style="margin: 0 0 4px 0; color: #065f46; font-size: 20px;">PAID</h4>
                <p style="margin: 4px 0; color: #047857; font-size: 14px;">Thank you — no further action needed.</p>
            </div>
            ` : `
            <div style="background: #fffbeb; border: 1px solid #fcd34d; border-radius: 12px; padding: 20px; margin: 28px 0;">
                <h4 style="margin: 0 0 12px 0; color: #92400e;">Payment Options</h4>
                ${showPayNow ? `
                <div style="text-align: center; margin: 16px 0 20px 0;">
                    <a href="${payNowRedirectUrl}" style="display: inline-block; background: #2d5a27; color: #ffffff; text-decoration: none; padding: 14px 32px; border-radius: 8px; font-size: 16px; font-weight: 700; letter-spacing: 0.5px;">Pay Now &rarr;</a>
                    <p style="margin: 10px 0 0 0; font-size: 12px; color: #78350f;">You'll choose ACH (free) or card (3.5% convenience fee) on the next page. Secure payment via Stripe.</p>
                </div>
                <div style="text-align: center; color: #78350f; font-size: 13px; margin: 12px 0;">&mdash; or &mdash;</div>
                ` : ''}
                <p style="margin: 4px 0; color: #78350f; font-size: 14px;">Pay by check or manual ACH transfer:</p>
                <div style="margin-top: 12px; padding: 12px; background: rgba(255,255,255,0.7); border-radius: 8px;">
                    <p style="margin: 0; font-weight: 700;">AcreProfit LLC</p>
                    <p style="margin: 4px 0; font-size: 14px; color: #666;">34549 HWY 59</p>
                    <p style="margin: 4px 0; font-size: 14px; color: #666;">Haxtun, CO 80731</p>
                </div>
            </div>
            ${showPayNow ? `
            <!-- First-time payer help + anti-phishing + rep contact note. Shown
                 whenever Pay Now is offered; harmless to show to repeat payers
                 since it's quick to skim. -->
            <div style="background: #f8f9fa; border: 1px solid #e0e0e0; border-radius: 10px; padding: 16px 18px; margin: 24px 0; font-size: 13.5px; line-height: 1.55; color: #333;">
                <p style="margin: 0 0 8px 0; font-weight: 600; color: #2d5a27;">First time paying us through Stripe?</p>
                <p style="margin: 0 0 8px 0;">Card = seconds, 3.5% fee. ACH = free, 1–2 business days. For ACH, most banks support instant verification — you log in through Stripe's secure window on the pay page.</p>
                <p style="margin: 0 0 8px 0;">If your bank doesn't support instant verification, Stripe falls back to a one-time micro-deposit flow: a $0.01 lands in your account the next business day, you find a 6-digit code starting with <strong>SM</strong> in the transaction description on your statement, enter it on Stripe's verification page. Future payments to AcreProfit skip this step.</p>
                <div style="margin-top: 10px; padding: 8px 10px; background: #fff8e1; border-left: 3px solid #f59e0b; border-radius: 3px;">
                    <p style="margin: 0; font-size: 12.5px; color: #78350f;"><strong>⚠️ Phishing &amp; fraud:</strong> Stripe only emails you about verifying a bank account <em>after you've started a payment yourself</em>. If you get a "Verify your bank account for AcreProfit" email you didn't initiate, don't click — <strong>contact your AcreProfit sales rep right away</strong> or forward the email to contact@acreprofit.com.</p>
                </div>
                <p style="margin: 10px 0 0 0; font-size: 12.5px; color: #555;"><strong>Any questions about this invoice or the payment process — contact your AcreProfit sales rep first.</strong> They'll get you a straight answer or loop in Kyle direct at 970-571-1015.</p>
            </div>
            ` : ''}
            `}

            <!-- Footer -->
            <div style="text-align: center; padding-top: 20px; border-top: 2px solid #e0e0e0;">
                <p style="margin: 4px 0; color: #2d5a27; font-weight: 600;">Thank you for your business!</p>
                <p style="margin: 4px 0; color: #666; font-size: 14px;">Questions? Contact us at contact@acreprofit.com</p>
            </div>
        </div>

        <!-- Bottom Bar -->
        <div style="background-color: #2d5a27; padding: 16px; text-align: center;">
            <p style="margin: 0; color: rgba(255,255,255,0.8); font-size: 12px;">&copy; ${new Date().getFullYear()} Acre Profit LLC. All rights reserved.</p>
        </div>
    </div>
</body>
</html>`;

        // Send email
        const transporter = createEmailTransporter();
        if (transporter) {
            const sendResult = await transporter.sendMail({
                from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                to: customerEmail,
                subject: `Invoice ${invoice.invoiceNumber} from Acre Profit - $${total.toFixed(2)} Due`,
                html: emailHtml
            });

            invoice.status = 'sent';
            invoice.sentAt = new Date();
            invoice.sentBy = req.user._id;
            // Store the SendGrid message id so the event webhook can correlate
            // 'open' events back to this invoice. Reset the prior open stamp so
            // "opened" tracks the most recent send, not a stale earlier one.
            invoice.emailMessageId = sendResult?.messageId || null;
            invoice.emailOpenedAt = null;
            await invoice.save();

            res.json({ message: 'Invoice sent successfully', invoice });
        } else {
            // No email transporter configured, just update status
            invoice.status = 'sent';
            invoice.sentAt = new Date();
            invoice.sentBy = req.user._id;
            invoice.emailMessageId = null;
            invoice.emailOpenedAt = null;
            await invoice.save();

            res.json({
                message: 'Invoice marked as sent (email not configured)',
                invoice,
                warning: 'Email transporter not configured. Please set up SMTP or Gmail credentials.'
            });
        }
    } catch (error) {
        console.error('Error sending invoice:', error);
        res.status(400).json({ error: error.message });
    }
});

// ============ PROGRAM QUOTE ROUTES ============
// Create a program quote snapshot for a customer and send it via email.
// Distributors can only quote their own customers. Admins/superadmins can
// quote anyone. Quote is stored with status='sent' once the email leaves —
// draft is a transient internal state used only if transporter is null.
app.post('/api/admin/quotes', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const {
            customerId, programId, programName, crop, totalAcres,
            items, subtotal, total, costPerAcre, sprayParams, notes
        } = req.body;

        if (!customerId || !Array.isArray(items) || items.length === 0) {
            return res.status(400).json({ error: 'customerId and non-empty items[] required' });
        }

        const customer = await User.findById(customerId);
        if (!customer || customer.role !== 'customer') {
            return res.status(404).json({ error: 'Customer not found' });
        }

        // Distributors scoped to their own customers
        if (isDistributor(req.user) && String(customer.representative) !== String(req.user._id)) {
            return res.status(403).json({ error: 'Customer is not assigned to you' });
        }

        const quoteNumber = await generateQuoteNumber();
        const expiresAt = new Date(Date.now() + 30 * 24 * 60 * 60 * 1000); // 30 days

        const quote = new ProgramQuote({
            quoteNumber,
            customerId: customer._id,
            createdBy: req.user._id,
            representativeId: customer.representative || req.user._id,
            programId: programId || null,
            programName: programName || '',
            crop: crop || '',
            totalAcres: totalAcres || 0,
            items: items.map(i => ({
                chemicalId: i.chemicalId || null,
                productName: i.productName || '',
                packSize: i.packSize || '',
                unit: i.unit || '',
                quantity: i.quantity || 0,
                unitPrice: i.unitPrice || 0,
                totalPrice: i.totalPrice || (i.quantity || 0) * (i.unitPrice || 0),
                acres: i.acres || 0,
                rate: i.rate || 0,
                rateUnit: i.rateUnit || '',
                calculatedAmount: i.calculatedAmount || 0
            })),
            subtotal: subtotal || 0,
            total: total || 0,
            costPerAcre: costPerAcre || 0,
            sprayParams: sprayParams || {},
            notes: notes || '',
            expiresAt,
            status: 'draft'
        });

        await quote.save();

        // Send the quote email. Same transporter pattern as password-reset
        // (server/index.js:4259) — null transporter fails silently and the
        // quote stays at status='draft' for manual resend.
        const transporter = createEmailTransporter();
        const loginUrl = `${process.env.FRONTEND_URL || 'https://acreprofit.com'}/login.html`;
        const expiresStr = expiresAt.toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });

        const itemsRows = quote.items.map(it => `
            <tr>
                <td style="padding:10px 12px; border-bottom:1px solid #e5e7eb;">${it.productName}</td>
                <td style="padding:10px 12px; border-bottom:1px solid #e5e7eb; text-align:center;">${it.rate || '—'} ${it.rateUnit || ''}</td>
                <td style="padding:10px 12px; border-bottom:1px solid #e5e7eb; text-align:center;">${it.quantity} × ${it.packSize || ''}</td>
                <td style="padding:10px 12px; border-bottom:1px solid #e5e7eb; text-align:right; font-weight:600;">$${(it.totalPrice || 0).toFixed(2)}</td>
            </tr>
        `).join('');

        if (transporter && customer.email) {
            try {
                await transporter.sendMail({
                    from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                    to: customer.email,
                    subject: `Program Quote ${quote.quoteNumber} — ${quote.programName || 'AcreProfit'}`,
                    html: `
                        <div style="font-family:Arial,sans-serif; max-width:640px; margin:0 auto;">
                            <div style="background:#2d5a27; padding:24px; text-align:center;">
                                <h1 style="color:white; margin:0; font-size:22px;">Acre Profit</h1>
                                <div style="color:rgba(255,255,255,0.85); font-size:13px; margin-top:4px;">Program Estimate</div>
                            </div>
                            <div style="padding:28px; background:#f9f9f9; color:#333; line-height:1.55;">
                                <p>Hi ${customer.name.split(' ')[0]},</p>
                                <p>Here's a program estimate for your <strong>${quote.crop || 'field'}</strong> acres based on standard rates. Prices are estimated and subject to change until your order is placed.</p>

                                <div style="background:white; border:1px solid #e5e7eb; border-radius:8px; padding:16px; margin:16px 0;">
                                    <div style="font-weight:700; color:#2d5a27; margin-bottom:4px;">${quote.programName || 'Custom program'}</div>
                                    <div style="color:#666; font-size:13px;">${quote.totalAcres} acres · Quote #${quote.quoteNumber}</div>
                                </div>

                                <table width="100%" style="border-collapse:collapse; background:white; border:1px solid #e5e7eb; border-radius:8px; overflow:hidden;">
                                    <thead>
                                        <tr style="background:#2d5a27; color:white;">
                                            <th style="padding:10px 12px; text-align:left;">Product</th>
                                            <th style="padding:10px 12px; text-align:center;">Rate / Acre</th>
                                            <th style="padding:10px 12px; text-align:center;">Qty</th>
                                            <th style="padding:10px 12px; text-align:right;">Estimated Cost</th>
                                        </tr>
                                    </thead>
                                    <tbody>${itemsRows}</tbody>
                                    <tfoot>
                                        <tr style="background:#f0f7ef; font-weight:700;">
                                            <td colspan="3" style="padding:12px; text-align:right;">Estimated Total</td>
                                            <td style="padding:12px; text-align:right; color:#2d5a27;">$${(quote.total || 0).toFixed(2)}</td>
                                        </tr>
                                        <tr style="background:#f0f7ef;">
                                            <td colspan="3" style="padding:8px 12px; text-align:right; color:#666; font-size:13px;">Estimated Cost Per Acre</td>
                                            <td style="padding:8px 12px; text-align:right; color:#2d5a27; font-weight:600;">$${(quote.costPerAcre || 0).toFixed(2)}</td>
                                        </tr>
                                    </tfoot>
                                </table>

                                <p style="margin-top:24px;">Want to adjust rates or quantities? <strong>Log in to AcreProfit to build your own order</strong> — you control the rates, we handle the sourcing.</p>

                                <div style="text-align:center; margin:28px 0;">
                                    <a href="${loginUrl}" style="background:#d4a017; color:white; padding:14px 28px; text-decoration:none; border-radius:6px; font-weight:bold; display:inline-block;">
                                        Log In & Build Your Order
                                    </a>
                                </div>

                                <p style="color:#666; font-size:13px;">Ready to order at these rates? Reply to this email or contact your rep.</p>
                                <hr style="border:none; border-top:1px solid #ddd; margin:24px 0;">
                                <p style="color:#999; font-size:12px;">Quote expires: ${expiresStr}. Prices subject to change.</p>
                            </div>
                        </div>
                    `
                });
                quote.status = 'sent';
                quote.sentAt = new Date();
                await quote.save();
            } catch (mailErr) {
                console.error('Quote email send failed:', mailErr.message);
                // Leave status='draft' so admin can resend from the customer card.
            }
        }

        res.json({ quote });
    } catch (error) {
        console.error('POST /api/admin/quotes error:', error);
        res.status(400).json({ error: error.message });
    }
});

// List program quotes for a customer. Distributors see only their own
// customers' quotes; admins/superadmins see all.
app.get('/api/admin/quotes/customer/:customerId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const customer = await User.findById(req.params.customerId);
        if (!customer) return res.status(404).json({ error: 'Customer not found' });

        if (isDistributor(req.user) && String(customer.representative) !== String(req.user._id)) {
            return res.status(403).json({ error: 'Customer is not assigned to you' });
        }

        const quotes = await ProgramQuote.find({ customerId: customer._id })
            .sort({ createdAt: -1 })
            .lean();
        res.json(quotes);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Convert a sent quote into an Invoice and trigger the existing invoice
// flow. Quote items snapshot is copied verbatim — invoice re-computes
// subtotal/total inline. Quote transitions to 'converted' with a pointer
// to the new invoice for audit.
app.post('/api/admin/quotes/:id/convert', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const quote = await ProgramQuote.findById(req.params.id);
        if (!quote) return res.status(404).json({ error: 'Quote not found' });
        if (quote.status === 'converted') {
            return res.status(400).json({ error: 'Quote already converted', convertedToInvoiceId: quote.convertedToInvoiceId });
        }

        const customer = await User.findById(quote.customerId);
        if (!customer) return res.status(404).json({ error: 'Customer not found' });

        if (isDistributor(req.user) && String(customer.representative) !== String(req.user._id)) {
            return res.status(403).json({ error: 'Customer is not assigned to you' });
        }

        const invoiceNumber = await generateInvoiceNumber();
        const items = quote.items.map(it => ({
            productName: it.productName,
            description: it.productName,
            quantity: it.quantity,
            unitPrice: it.unitPrice,
            totalPrice: (it.quantity || 0) * (it.unitPrice || 0)
        }));
        const subtotal = Number(items.reduce((sum, it) => sum.plus(new Decimal(it.totalPrice || 0)), new Decimal(0)).toFixed(2));

        // Representative: superadmin may override via body, else quote rep,
        // else customer's rep, else the converter.
        let repId = quote.representativeId || customer.representative || req.user._id;
        if (req.user.role === 'superadmin' && req.body.representativeId) {
            repId = req.body.representativeId;
        }

        const invoice = new Invoice({
            invoiceNumber,
            customerId: customer._id,
            customerName: customer.name,
            customerEmail: customer.email,
            customerPhone: customer.phone,
            customerAddress: customer.address,
            representativeId: repId,
            items,
            subtotal,
            discount: 0,
            total: subtotal,
            notes: `Converted from quote ${quote.quoteNumber}`,
            dueDate: new Date(Date.now() + 30 * 24 * 60 * 60 * 1000)
        });
        await invoice.save();

        quote.status = 'converted';
        quote.convertedAt = new Date();
        quote.convertedToInvoiceId = invoice._id;
        await quote.save();

        res.json({ invoice, quote });
    } catch (error) {
        console.error('POST /api/admin/quotes/:id/convert error:', error);
        res.status(400).json({ error: error.message });
    }
});

// Record payment on invoice
app.post('/api/admin/invoices/:id/payment', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { amount, method, notes } = req.body;

        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        // Server-side guard (the gate; the client check is only UX). Reject a
        // non-numeric, non-finite, non-positive, or over-payment amount before
        // it can be recorded against the invoice.
        if (typeof amount !== 'number' || !Number.isFinite(amount) || amount <= 0) {
            return res.status(400).json({ error: 'Payment amount must be a positive number' });
        }
        const outstanding = Number(new Decimal(invoice.total || 0).minus(invoice.amountPaid || 0).toFixed(2));
        if (amount > outstanding) {
            return res.status(400).json({ error: `Payment amount ($${amount.toFixed(2)}) exceeds the amount due ($${outstanding.toFixed(2)})` });
        }

        const newAmountPaid = (invoice.amountPaid || 0) + amount;
        invoice.amountPaid = newAmountPaid;
        invoice.amountDue = Number(new Decimal(invoice.total).minus(newAmountPaid).toFixed(2));
        invoice.paymentMethod = method;
        invoice.paymentDate = new Date();

        // Record individual payment in audit trail
        if (!invoice.payments) invoice.payments = [];
        invoice.payments.push({
            amount,
            method: method || 'check',
            checkNumber: req.body.checkNumber,
            reference: req.body.reference,
            notes: notes || '',
            date: new Date(),
            recordedBy: req.user._id,
            recordedByName: req.user.name || req.user.email
        });

        if (newAmountPaid >= invoice.total) {
            invoice.paymentStatus = 'paid';
            invoice.status = 'paid';
            invoice.paidAt = new Date();
        } else {
            invoice.paymentStatus = 'partial';
        }

        if (notes) {
            invoice.notes = (invoice.notes || '') + '\n' + `Payment of $${amount} received via ${method}. ${notes}`;
        }

        invoice.updatedAt = new Date();

        // Deduct inventory when invoice is fully paid (if not already deducted)
        if (invoice.paymentStatus === 'paid' && !invoice.inventoryDeducted) {
            try {
                const items = invoice.items || [];
                for (const item of items) {
                    if (!item.chemicalId) continue;
                    const qty = Number(item.quantity) || 0;
                    // Audit finding D fix (2026-11-29): pick the real warehouse
                    // the stock lives in, not always 'main'.
                    const pickedLocation = await _resolveSellLocation({
                        chemicalId: item.chemicalId, quantity: qty,
                        hintedLocation: item.location
                    });
                    const inv = await Inventory.findOne({ chemicalId: item.chemicalId, location: pickedLocation });
                    if (inv) {
                        const prevQty = inv.quantityOnHand;
                        if (prevQty < qty) {
                            console.warn(`[OVERSELL] Invoice ${invoice.invoiceNumber} deducting ${qty} ${item.unit || ''} of ${item.productName} from ${prevQty} on hand at ${pickedLocation}`);
                        }
                        const prevReserved = Number(inv.quantityReserved) || 0;
                        const releaseQty = Math.min(qty, prevReserved);
                        inv.quantityOnHand = prevQty - qty;
                        inv.quantityReserved = prevReserved - releaseQty;
                        inv.quantityAvailable = inv.quantityOnHand - inv.quantityReserved;
                        inv.lastSoldDate = new Date();
                        inv.updatedAt = new Date();
                        await inv.save();

                        await new InventoryTransaction({
                            inventoryId: inv._id,
                            chemicalId: item.chemicalId,
                            productName: item.productName,
                            type: 'sale',
                            quantityChange: -(item.quantity || 0),
                            previousQuantity: prevQty,
                            newQuantity: inv.quantityOnHand,
                            referenceType: 'ChemicalOrder',
                            referenceId: invoice.orderId || invoice._id,
                            referenceNumber: invoice.invoiceNumber,
                            location: 'main',
                            notes: `Sold to ${invoice.customerName} - ${invoice.invoiceNumber}`,
                            createdBy: req.user._id
                        }).save();
                    }
                }
                invoice.inventoryDeducted = true;
            } catch (invErr) {
                console.error('Inventory deduction error on payment:', invErr.message);
            }
        }

        await invoice.save();

        res.json({ message: 'Payment recorded', invoice });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ DELIVERY CONFIRMATION ENDPOINTS ============

// Update delivery status with signature
app.post('/api/admin/invoices/:id/delivery', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { deliveryStatus, deliveryDate, deliveryLocation, deliverySignature, deliverySignedBy, deliveryNotes } = req.body;

        const invoice = await Invoice.findById(req.params.id);
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        invoice.deliveryStatus = deliveryStatus;
        if (deliveryDate) invoice.deliveryDate = new Date(deliveryDate);
        if (deliveryLocation) invoice.deliveryLocation = deliveryLocation;
        if (deliverySignature) invoice.deliverySignature = deliverySignature;
        if (deliverySignedBy) invoice.deliverySignedBy = deliverySignedBy;
        if (deliveryStatus === 'signed') {
            invoice.deliverySignedAt = new Date();
        }
        if (deliveryNotes) invoice.deliveryNotes = deliveryNotes;

        invoice.updatedAt = new Date();
        await invoice.save();

        // If delivered and signed, deduct inventory (with idempotency guard)
        if (deliveryStatus === 'signed' && !invoice.inventoryDeducted) {
            try {
                if (invoice.orderId) {
                    // Order-based invoice: deduct from order items
                    const order = await ChemicalOrder.findById(invoice.orderId);
                    if (order) {
                        for (const item of order.items) {
                            if (item.chemicalId) {
                                const pickedLocation = await _resolveSellLocation({
                                    chemicalId: item.chemicalId, quantity: item.quantity,
                                    hintedLocation: item.location
                                });
                                await deductInventory({
                                    chemicalId: item.chemicalId,
                                    quantity: item.quantity,
                                    location: pickedLocation,
                                    orderId: order._id,
                                    orderNumber: order.orderNumber,
                                    userId: req.user._id,
                                    notes: `Delivered from ${pickedLocation} — Invoice ${invoice.invoiceNumber}`
                                });
                            }
                        }
                        order.status = 'delivered';
                        order.deliveredAt = new Date();
                        await order.save();
                    }
                } else {
                    // Standalone invoice: deduct from invoice items directly
                    for (const item of (invoice.items || [])) {
                        if (item.chemicalId) {
                            const qty = Number(item.quantity) || 0;
                            const pickedLocation = await _resolveSellLocation({
                                chemicalId: item.chemicalId, quantity: qty,
                                hintedLocation: item.location
                            });
                            const inv = await Inventory.findOne({ chemicalId: item.chemicalId, location: pickedLocation });
                            if (inv) {
                                const prevQty = inv.quantityOnHand;
                                if (prevQty < qty) {
                                    console.warn(`[OVERSELL] Standalone invoice ${invoice.invoiceNumber} deducting ${qty} ${item.unit || ''} of ${item.productName} from ${prevQty} on hand at ${pickedLocation}`);
                                }
                                const prevReserved = Number(inv.quantityReserved) || 0;
                                const releaseQty = Math.min(qty, prevReserved);
                                inv.quantityOnHand = prevQty - qty;
                                inv.quantityReserved = prevReserved - releaseQty;
                                inv.quantityAvailable = inv.quantityOnHand - inv.quantityReserved;
                                inv.lastSoldDate = new Date();
                                inv.updatedAt = new Date();
                                await inv.save();
                                await new InventoryTransaction({
                                    inventoryId: inv._id, chemicalId: item.chemicalId,
                                    productName: item.productName, type: 'sale',
                                    quantityChange: -qty,
                                    previousQuantity: prevQty, newQuantity: inv.quantityOnHand,
                                    referenceType: 'ChemicalOrder', referenceId: invoice._id,
                                    referenceNumber: invoice.invoiceNumber, location: pickedLocation,
                                    notes: `Delivered from ${pickedLocation} to ${invoice.customerName} - ${invoice.invoiceNumber}`,
                                    createdBy: req.user._id
                                }).save();
                            }
                        }
                    }
                }
                invoice.inventoryDeducted = true;
                await invoice.save();
            } catch (invError) {
                console.error('Inventory deduction error:', invError.message);
            }
        }

        res.json({ message: 'Delivery confirmed', invoice });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Customer-facing: Confirm delivery with signature
app.post('/api/orders/:id/confirm-delivery', authMiddleware, async (req, res) => {
    try {
        const { signature, signedBy } = req.body;

        const invoice = await Invoice.findOne({ orderId: req.params.id, customerId: req.user._id });
        if (!invoice) {
            return res.status(404).json({ error: 'Invoice not found' });
        }

        invoice.deliveryStatus = 'signed';
        invoice.deliverySignature = signature;
        invoice.deliverySignedBy = signedBy || req.user.name;
        invoice.deliverySignedAt = new Date();
        invoice.updatedAt = new Date();

        // Deduct inventory on customer delivery confirmation (with idempotency guard)
        if (!invoice.inventoryDeducted) {
            try {
                if (invoice.orderId) {
                    const order = await ChemicalOrder.findById(invoice.orderId);
                    if (order) {
                        for (const item of order.items) {
                            if (item.chemicalId) {
                                const pickedLocation = await _resolveSellLocation({
                                    chemicalId: item.chemicalId, quantity: item.quantity,
                                    hintedLocation: item.location
                                });
                                await deductInventory({
                                    chemicalId: item.chemicalId,
                                    quantity: item.quantity,
                                    location: pickedLocation,
                                    orderId: order._id,
                                    orderNumber: order.orderNumber,
                                    userId: req.user._id,
                                    notes: `Customer confirmed delivery from ${pickedLocation} - ${invoice.invoiceNumber}`
                                });
                            }
                        }
                        order.status = 'delivered';
                        order.deliveredAt = new Date();
                        await order.save();
                    }
                } else {
                    for (const item of (invoice.items || [])) {
                        if (item.chemicalId) {
                            const qty = Number(item.quantity) || 0;
                            const pickedLocation = await _resolveSellLocation({
                                chemicalId: item.chemicalId, quantity: qty,
                                hintedLocation: item.location
                            });
                            const inv = await Inventory.findOne({ chemicalId: item.chemicalId, location: pickedLocation });
                            if (inv) {
                                const prevQty = inv.quantityOnHand;
                                if (prevQty < qty) {
                                    console.warn(`[OVERSELL] Invoice ${invoice.invoiceNumber} deducting ${qty} ${item.unit || ''} of ${item.productName} from ${prevQty} on hand at ${pickedLocation}`);
                                }
                                const prevReserved = Number(inv.quantityReserved) || 0;
                                const releaseQty = Math.min(qty, prevReserved);
                                inv.quantityOnHand = prevQty - qty;
                                inv.quantityReserved = prevReserved - releaseQty;
                                inv.quantityAvailable = inv.quantityOnHand - inv.quantityReserved;
                                inv.lastSoldDate = new Date();
                                inv.updatedAt = new Date();
                                await inv.save();
                                await new InventoryTransaction({
                                    inventoryId: inv._id, chemicalId: item.chemicalId,
                                    productName: item.productName, type: 'sale',
                                    quantityChange: -qty,
                                    previousQuantity: prevQty, newQuantity: inv.quantityOnHand,
                                    referenceType: 'ChemicalOrder', referenceId: invoice._id,
                                    referenceNumber: invoice.invoiceNumber, location: pickedLocation,
                                    notes: `Customer delivery confirmed from ${pickedLocation} - ${invoice.invoiceNumber}`,
                                    createdBy: req.user._id
                                }).save();
                            }
                        }
                    }
                }
                invoice.inventoryDeducted = true;
            } catch (invError) {
                console.error('Inventory deduction error on customer delivery:', invError.message);
            }
        }

        await invoice.save();

        res.json({ message: 'Delivery confirmed', invoice });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ SHAREPOINT/EXCEL PRICE SYNC ============

// Price Sync Log Model - Track sync history
const priceSyncLogSchema = new mongoose.Schema({
    syncDate: { type: Date, default: Date.now },
    source: { type: String, default: 'sharepoint' },
    fileName: String,
    productsUpdated: { type: Number, default: 0 },
    productsAdded: { type: Number, default: 0 },
    productsSkipped: { type: Number, default: 0 },
    errors: [String],
    status: { type: String, enum: ['success', 'partial', 'failed'], default: 'success' },
    syncedBy: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
    details: mongoose.Schema.Types.Mixed
});

const PriceSyncLog = mongoose.model('PriceSyncLog', priceSyncLogSchema);

// Initialize Microsoft Graph client
let graphClient = null;

function initGraphClient() {
    if (!Client || !ClientSecretCredential) {
        console.log('Microsoft Graph SDK not available');
        return null;
    }

    const clientId = process.env.MICROSOFT_CLIENT_ID;
    const clientSecret = process.env.MICROSOFT_CLIENT_SECRET;
    const tenantId = process.env.MICROSOFT_TENANT_ID;

    if (!clientId || !clientSecret || !tenantId) {
        console.log('Microsoft Graph credentials not configured');
        return null;
    }

    try {
        const credential = new ClientSecretCredential(tenantId, clientId, clientSecret);

        graphClient = Client.initWithMiddleware({
            authProvider: {
                getAccessToken: async () => {
                    const token = await credential.getToken(['https://graph.microsoft.com/.default']);
                    return token.token;
                }
            }
        });

        console.log('Microsoft Graph client initialized');
        return graphClient;
    } catch (error) {
        console.error('Failed to initialize Graph client:', error.message);
        return null;
    }
}

// Parse Excel data and update prices
async function syncPricesFromExcel(fileBuffer, userId) {
    if (!XLSX) {
        throw new Error('XLSX library not available');
    }

    const workbook = XLSX.read(fileBuffer, { type: 'buffer' });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(sheet);

    const log = {
        productsUpdated: 0,
        productsAdded: 0,
        productsSkipped: 0,
        errors: [],
        details: []
    };

    for (const row of data) {
        try {
            // Expected columns: Product Name, Pack Size, Cost Price, Sell Price
            // Adjust column names based on actual spreadsheet
            const productName = row['Product Name'] || row['Product'] || row['Name'];
            const packSize = row['Pack Size'] || row['Size'] || row['Package'];
            const costPrice = parseFloat(row['Cost Price'] || row['Cost'] || row['Wholesale'] || 0);
            const sellPrice = parseFloat(row['Sell Price'] || row['Price'] || row['Retail'] || 0);
            const supplier = row['Supplier'] || row['Source'] || 'JABCO';

            if (!productName) {
                log.productsSkipped++;
                continue;
            }

            // Find existing product
            let chemical = await Chemical.findOne({
                productName: { $regex: new RegExp(`^${productName.trim()}$`, 'i') },
                packSize: packSize ? { $regex: new RegExp(packSize.trim(), 'i') } : undefined
            });

            if (chemical) {
                // Update existing
                const oldCost = chemical.costPrice;
                const oldSell = chemical.sellPrice;

                if (costPrice > 0) chemical.costPrice = costPrice;
                if (sellPrice > 0) chemical.sellPrice = sellPrice;
                chemical.updatedAt = new Date();

                // Record price history
                if (costPrice !== oldCost || sellPrice !== oldSell) {
                    const history = new ChemicalPriceHistory({
                        chemicalId: chemical._id,
                        productName: chemical.productName,
                        sourceSupplier: chemical.sourceSupplier,
                        packSize: chemical.packSize,
                        costPrice,
                        sellPrice,
                        priceVersion: 'sync-' + new Date().toISOString().slice(0, 10),
                        changedBy: userId
                    });
                    await history.save();
                }

                await chemical.save();
                log.productsUpdated++;
                log.details.push({ product: productName, action: 'updated', oldCost, newCost: costPrice, oldSell, newSell: sellPrice });
            } else if (costPrice > 0 || sellPrice > 0) {
                // Create new product
                chemical = new Chemical({
                    productName: productName.trim(),
                    sourceSupplier: supplier,
                    packSize: packSize || 'Unknown',
                    unit: 'gl',
                    costPrice: costPrice || 0,
                    sellPrice: sellPrice || costPrice * 1.15, // 15% default markup
                    category: 'herbicide',
                    isActive: true,
                    availableForOrder: true,
                    createdBy: userId
                });
                await chemical.save();
                log.productsAdded++;
                log.details.push({ product: productName, action: 'added', cost: costPrice, sell: sellPrice });
            } else {
                log.productsSkipped++;
            }
        } catch (error) {
            log.errors.push(`Row error: ${error.message}`);
            log.productsSkipped++;
        }
    }

    return log;
}

// Fetch file from SharePoint and sync prices
async function syncFromSharePoint(userId) {
    if (!graphClient) {
        graphClient = initGraphClient();
    }

    if (!graphClient) {
        throw new Error('Microsoft Graph client not configured. Check MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET, and MICROSOFT_TENANT_ID.');
    }

    const siteId = process.env.SHAREPOINT_SITE_ID;
    const filePath = process.env.SHAREPOINT_FILE_PATH;

    if (!siteId || !filePath) {
        throw new Error('SharePoint site ID or file path not configured');
    }

    try {
        // Get the file content
        // For personal OneDrive: /users/{user-id}/drive/root:/{path}:/content
        // For SharePoint: /sites/{site-id}/drive/root:/{path}:/content

        let fileBuffer;

        // Try OneDrive personal path first
        try {
            const response = await graphClient
                .api(`/users/jeff@cropprotectdirect.com/drive/root:${filePath}:/content`)
                .get();
            fileBuffer = Buffer.from(response);
        } catch (e) {
            // Try SharePoint site path
            const response = await graphClient
                .api(`/sites/${siteId}/drive/root:${filePath}:/content`)
                .get();
            fileBuffer = Buffer.from(response);
        }

        const result = await syncPricesFromExcel(fileBuffer, userId);

        // Save sync log
        const syncLog = new PriceSyncLog({
            source: 'sharepoint',
            fileName: filePath.split('/').pop(),
            ...result,
            status: result.errors.length === 0 ? 'success' : (result.productsUpdated > 0 ? 'partial' : 'failed'),
            syncedBy: userId
        });
        await syncLog.save();

        return { success: true, ...result };
    } catch (error) {
        console.error('SharePoint sync error:', error);

        // Save failed sync log
        const syncLog = new PriceSyncLog({
            source: 'sharepoint',
            status: 'failed',
            errors: [error.message],
            syncedBy: userId
        });
        await syncLog.save();

        throw error;
    }
}

// API Endpoints for price sync

// Manual sync trigger (admin only)
app.post('/api/admin/sync-prices/sharepoint', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can trigger price sync' });
        }

        const result = await syncFromSharePoint(req.user._id);
        res.json({
            message: 'Price sync completed',
            ...result
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Upload Excel file manually for sync
app.post('/api/admin/sync-prices/upload', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can upload price files' });
        }

        // Expect base64 encoded file in request body
        const { fileData, fileName } = req.body;

        if (!fileData) {
            return res.status(400).json({ error: 'No file data provided' });
        }

        const fileBuffer = Buffer.from(fileData, 'base64');
        const result = await syncPricesFromExcel(fileBuffer, req.user._id);

        // Save sync log
        const syncLog = new PriceSyncLog({
            source: 'upload',
            fileName: fileName || 'uploaded-file.xlsx',
            ...result,
            status: result.errors.length === 0 ? 'success' : 'partial',
            syncedBy: req.user._id
        });
        await syncLog.save();

        res.json({
            message: 'Price sync from upload completed',
            ...result
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get sync history
app.get('/api/admin/sync-prices/history', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const logs = await PriceSyncLog.find()
            .populate('syncedBy', 'name email')
            .sort({ syncDate: -1 })
            .limit(50);

        res.json(logs);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get sync status/config
app.get('/api/admin/sync-prices/status', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const lastSync = await PriceSyncLog.findOne().sort({ syncDate: -1 });

        const configured = !!(
            process.env.MICROSOFT_CLIENT_ID &&
            process.env.MICROSOFT_CLIENT_SECRET &&
            process.env.MICROSOFT_TENANT_ID
        );

        res.json({
            configured,
            lastSync: lastSync ? {
                date: lastSync.syncDate,
                status: lastSync.status,
                productsUpdated: lastSync.productsUpdated,
                productsAdded: lastSync.productsAdded
            } : null,
            cronSchedule: process.env.PRICE_SYNC_CRON || '0 6 */3 * *'
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ PURCHASE ORDER DOCUMENT UPLOADS ============

// Configure multer for file uploads
// S7: UPLOAD_DIR points at a Render persistent disk mount in production
// (e.g. /var/data/purchase-orders). Falls back to a repo-root relative path
// for local dev. License uploads go to a sibling dir - route not wired yet,
// but the directory is pre-created so the future upload endpoint just drops in.
const poDocumentsPath = process.env.UPLOAD_DIR || path.join(__dirname, '..', 'purchase-orders');
const licensesPath = process.env.LICENSES_UPLOAD_DIR || path.join(path.dirname(poDocumentsPath), 'licenses');
// Business docs (Articles of Incorporation, reseller licenses, bylaws, insurance COIs,
// EIN letter, etc.) — partner-tier only. Uses the same persistent-disk root as POs.
const businessDocsPath = process.env.BUSINESS_DOCS_DIR || path.join(path.dirname(poDocumentsPath), 'business-docs');

// Ensure upload directories exist
for (const dir of [poDocumentsPath, licensesPath, businessDocsPath]) {
    try {
        if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
    } catch (e) {
        console.error(`Failed to create upload dir ${dir}: ${e.message}`);
    }
}

// ---- SEED PARTNER DOCUMENTS ON FIRST BOOT ----
// Articles, Operating Agreement, EIN letter, Dealer License etc. ship in the
// repo at server/business-docs-seed/. On first boot (or whenever a slot is
// empty), copy the seed file onto the persistent disk and record it in
// business.json so Ty sees it immediately without manual upload. Idempotent:
// if a slot already has a file (seeded or user-uploaded), skip it. A seed
// file that is missing on disk is silently skipped — not every slot needs
// one.
function seedPartnerDocuments() {
    const seedDir = path.join(__dirname, 'business-docs-seed');
    if (!fs.existsSync(seedDir)) return; // no seed set bundled

    // slot → filename in seedDir. Keep in sync with PARTNER_DOC_SLOTS above.
    const SEED_MAP = {
        'articles':                     'articles-of-organization.pdf',
        'operatingAgreement':           'operating-agreement.pdf',
        'operatingAgreementAmendment':  'operating-agreement-amendment-1.pdf',
        'einLetter':                    'ein-letter-cp575.pdf',
        'pesticideDealerLicense':       'pesticide-dealer-license.pdf'
    };

    let b;
    try {
        b = JSON.parse(fs.readFileSync(BUSINESS_JSON_PATH, 'utf8'));
    } catch (err) {
        console.error('[seedPartnerDocuments] cannot read business.json:', err.message);
        return;
    }
    if (!b.partnerDocuments) b.partnerDocuments = {};

    let changed = false;
    for (const [slot, seedFile] of Object.entries(SEED_MAP)) {
        if (b.partnerDocuments[slot] && b.partnerDocuments[slot].storedName) continue; // already filled
        const src = path.join(seedDir, seedFile);
        if (!fs.existsSync(src)) continue;
        try {
            const ts = Date.now();
            const storedName = `${slot}-seed-${ts}.pdf`;
            const dest = path.join(businessDocsPath, storedName);
            fs.copyFileSync(src, dest);
            const stat = fs.statSync(dest);
            b.partnerDocuments[slot] = {
                originalName: seedFile,
                storedName: storedName,
                mimeType: 'application/pdf',
                size: stat.size,
                uploadedBy: 'system (seeded from repo)',
                uploadedAt: new Date().toISOString()
            };
            changed = true;
            console.log(`[seedPartnerDocuments] seeded ${slot} from ${seedFile}`);
        } catch (err) {
            console.error(`[seedPartnerDocuments] failed to seed ${slot}: ${err.message}`);
        }
    }

    if (changed) {
        try {
            if (b._meta) {
                b._meta.lastUpdated = new Date().toISOString().slice(0, 10);
                b._meta.editedBy = 'system (seeded from repo)';
            }
            fs.writeFileSync(BUSINESS_JSON_PATH, JSON.stringify(b, null, 2));
        } catch (err) {
            console.error('[seedPartnerDocuments] cannot write business.json:', err.message);
        }
    }
}

try { seedPartnerDocuments(); } catch (err) {
    console.error('[seedPartnerDocuments] crashed:', err.message);
}

let uploadPO;
if (multer) {
    const poStorage = multer.diskStorage({
        destination: (req, file, cb) => {
            cb(null, poDocumentsPath);
        },
        filename: (req, file, cb) => {
            // Generate filename: PO-2026-00001-invoice-timestamp.pdf
            const ext = path.extname(file.originalname);
            const poNumber = req.params.poNumber || 'unknown';
            const docType = req.body.documentType || 'document';
            const timestamp = Date.now();
            cb(null, `${poNumber}-${docType}-${timestamp}${ext}`);
        }
    });

    uploadPO = multer({
        storage: poStorage,
        limits: { fileSize: 10 * 1024 * 1024 }, // 10MB max
        fileFilter: (req, file, cb) => {
            const allowedTypes = [
                'application/pdf',
                'image/jpeg',
                'image/png',
                'image/gif',
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', // xlsx
                'application/vnd.ms-excel' // xls
            ];
            if (allowedTypes.includes(file.mimetype)) {
                cb(null, true);
            } else {
                cb(new Error('Invalid file type. Allowed: PDF, JPEG, PNG, GIF, Excel'));
            }
        }
    });
}

// Upload document to a purchase order
app.post('/api/admin/purchase-orders/:id/documents', authMiddleware, adminMiddleware, (req, res, next) => {
    if (!uploadPO) {
        return res.status(500).json({ error: 'File upload not configured' });
    }
    next();
}, async (req, res) => {
    try {
        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        // Set poNumber for filename generation
        req.params.poNumber = po.poNumber;

        // Handle file upload
        uploadPO.single('document')(req, res, async (err) => {
            if (err) {
                return res.status(400).json({ error: err.message });
            }

            if (!req.file) {
                return res.status(400).json({ error: 'No file uploaded' });
            }

            // Add document to PO
            const doc = {
                fileName: req.file.originalname,
                storedName: req.file.filename,
                fileType: req.file.mimetype,
                fileSize: req.file.size,
                documentType: req.body.documentType || 'invoice',
                uploadedBy: req.user._id,
                uploadedAt: new Date(),
                notes: req.body.notes || ''
            };

            po.documents.push(doc);
            po.updatedAt = new Date();
            po.updatedBy = req.user._id;
            await po.save();

            res.json({
                message: 'Document uploaded successfully',
                document: doc,
                purchaseOrder: po
            });
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get/download document from purchase order
app.get('/api/admin/purchase-orders/:id/documents/:docId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        const doc = po.documents.id(req.params.docId);
        if (!doc) {
            return res.status(404).json({ error: 'Document not found' });
        }

        const filePath = path.join(poDocumentsPath, doc.storedName);

        if (!fs.existsSync(filePath)) {
            return res.status(404).json({ error: 'File not found on server' });
        }

        res.setHeader('Content-Type', doc.fileType);
        res.setHeader('Content-Disposition', `inline; filename="${doc.fileName}"`);
        res.sendFile(filePath);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Download document (force download)
app.get('/api/admin/purchase-orders/:id/documents/:docId/download', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        const doc = po.documents.id(req.params.docId);
        if (!doc) {
            return res.status(404).json({ error: 'Document not found' });
        }

        const filePath = path.join(poDocumentsPath, doc.storedName);

        if (!fs.existsSync(filePath)) {
            return res.status(404).json({ error: 'File not found on server' });
        }

        res.download(filePath, doc.fileName);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete document from purchase order
app.delete('/api/admin/purchase-orders/:id/documents/:docId', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Only superadmin can delete documents
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can delete documents' });
        }

        const po = await PurchaseOrder.findById(req.params.id);
        if (!po) {
            return res.status(404).json({ error: 'Purchase order not found' });
        }

        const doc = po.documents.id(req.params.docId);
        if (!doc) {
            return res.status(404).json({ error: 'Document not found' });
        }

        // Delete file from disk
        const filePath = path.join(poDocumentsPath, doc.storedName);
        if (fs.existsSync(filePath)) {
            fs.unlinkSync(filePath);
        }

        // Remove from PO
        po.documents.pull(req.params.docId);
        po.updatedAt = new Date();
        po.updatedBy = req.user._id;
        await po.save();

        res.json({ message: 'Document deleted', purchaseOrder: po });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// List all PO documents (superadmin only - for browsing the folder)
app.get('/api/admin/purchase-order-documents', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can view all documents' });
        }

        // Get all POs with documents
        const pos = await PurchaseOrder.find({ 'documents.0': { $exists: true } })
            .select('poNumber supplier.name documents status orderDate')
            .sort({ orderDate: -1 });

        const result = pos.map(po => ({
            poId: po._id,
            poNumber: po.poNumber,
            supplier: po.supplier.name,
            status: po.status,
            orderDate: po.orderDate,
            documents: po.documents.map(d => ({
                _id: d._id,
                fileName: d.fileName,
                documentType: d.documentType,
                fileSize: d.fileSize,
                uploadedAt: d.uploadedAt
            }))
        }));

        res.json(result);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Serve static files from purchase-orders folder (authenticated)
app.use('/purchase-orders', authMiddleware, adminMiddleware, express.static(poDocumentsPath));

// ============ LLC INFORMATION + DOCUMENTS (superadmin only) ============
// Shown under AcreProfit Business > Company Settings. Stored on the single
// CompanySettings document (llcInfo + llcDocuments). Files are written to a
// sibling of the PO upload dir, so on Render they land on the same disk
// (e.g. /var/data/llc-documents) when UPLOAD_DIR points at it.

const llcDocumentsPath = process.env.LLC_DOCS_UPLOAD_DIR || path.join(path.dirname(poDocumentsPath), 'llc-documents');
try {
    if (!fs.existsSync(llcDocumentsPath)) fs.mkdirSync(llcDocumentsPath, { recursive: true });
} catch (e) {
    console.error(`Failed to create upload dir ${llcDocumentsPath}: ${e.message}`);
}
// True only when an upload dir is explicitly configured (persistent disk).
// Without it, files land in the build directory and are lost on redeploy.
const llcStoragePersistent = !!(process.env.LLC_DOCS_UPLOAD_DIR || process.env.UPLOAD_DIR);

const LLC_DOC_TYPES = ['articles_of_organization', 'operating_agreement', 'amendment', 'statement_of_change',
    'periodic_report', 'ein_letter', 'certificate_of_good_standing', 'membership_assignment', 'other'];
const LLC_DOC_STATUSES = ['draft', 'executed', 'filed'];

// Public-record starting values (Colorado SOS) used only until the first save.
// EIN and anything not on the public record is intentionally left blank.
function defaultLlcInfo() {
    return {
        legalName: 'AcreProfit LLC',
        entityType: 'Limited Liability Company',
        stateOfFormation: 'Colorado',
        sosId: '20261301277',
        principalOffice: { street: '34549 HWY 59', city: 'Haxtun', state: 'CO', zip: '80731' },
        members: [{ name: 'Kyle McConnell', ownershipPercent: 100, role: 'Member', status: 'active' }]
    };
}

function maskEin(ein) {
    if (!ein) return ein;
    const digits = String(ein).replace(/\D/g, '');
    return digits.length >= 4 ? `**-***${digits.slice(-4)}` : '****';
}

function llcInfoForAudit(info) {
    if (!info) return info;
    const copy = JSON.parse(JSON.stringify(info));
    if (copy.ein) copy.ein = maskEin(copy.ein);
    return copy;
}

function cleanAddress(a, withName) {
    if (!a || typeof a !== 'object') return undefined;
    const out = {
        street: String(a.street || '').trim(),
        city: String(a.city || '').trim(),
        state: String(a.state || '').trim(),
        zip: String(a.zip || '').trim()
    };
    if (withName) out.name = String(a.name || '').trim();
    return out;
}

function parseOptionalDate(v, field) {
    if (v === undefined || v === null || v === '') return null;
    const d = new Date(v);
    if (isNaN(d.getTime())) throw new Error(`${field} is not a valid date`);
    return d;
}

// Validates and normalizes a PUT body into an llcInfo object. Throws on bad input.
function buildLlcInfo(body) {
    const str = (v) => (v === undefined || v === null) ? '' : String(v).trim();
    const info = {
        legalName: str(body.legalName),
        entityType: str(body.entityType),
        stateOfFormation: str(body.stateOfFormation),
        sosId: str(body.sosId),
        formationDate: parseOptionalDate(body.formationDate, 'Formation date'),
        sosStatus: str(body.sosStatus),
        periodicReportMonth: str(body.periodicReportMonth),
        ein: str(body.ein),
        principalOffice: cleanAddress(body.principalOffice),
        mailingAddress: cleanAddress(body.mailingAddress),
        registeredAgent: cleanAddress(body.registeredAgent, true),
        managementStructure: str(body.managementStructure),
        taxClassification: str(body.taxClassification),
        fiscalYearEnd: str(body.fiscalYearEnd),
        notes: str(body.notes)
    };

    if (!info.legalName) throw new Error('Legal name is required');
    if (info.ein && !/^\d{2}-\d{7}$/.test(info.ein)) throw new Error('EIN must be in the format 12-3456789');
    if (!['', 'member-managed', 'manager-managed'].includes(info.managementStructure)) throw new Error('Invalid management structure');
    if (!['', 'disregarded-entity', 'partnership', 's-corp', 'c-corp'].includes(info.taxClassification)) throw new Error('Invalid tax classification');

    const members = Array.isArray(body.members) ? body.members : [];
    info.members = members.map((m, i) => {
        const name = str(m && m.name);
        if (!name) throw new Error(`Member ${i + 1}: name is required`);
        const pct = Number(m.ownershipPercent);
        if (!Number.isFinite(pct) || pct < 0 || pct > 100) throw new Error(`Member ${name}: ownership % must be 0-100`);
        const status = str(m.status) || 'active';
        if (!['active', 'pending', 'former'].includes(status)) throw new Error(`Member ${name}: invalid status`);
        return {
            name,
            ownershipPercent: Math.round(pct * 100) / 100,
            role: str(m.role),
            address: str(m.address),
            admittedDate: parseOptionalDate(m.admittedDate, `Member ${name} admitted date`),
            status
        };
    });

    const seen = new Set();
    for (const m of info.members) {
        const key = m.name.toLowerCase();
        if (seen.has(key)) throw new Error(`Member ${m.name} is listed more than once`);
        seen.add(key);
    }

    // Active ownership must total exactly 100%. Pending members (e.g. an
    // unsigned operating agreement) are recorded but not counted.
    const active = info.members.filter(m => m.status === 'active');
    if (active.length === 0) throw new Error('At least one active member is required');
    const total = active.reduce((s, m) => s + m.ownershipPercent, 0);
    if (Math.abs(total - 100) > 0.01) throw new Error(`Active member ownership totals ${total}% - it must equal 100%`);

    return info;
}

function serializeLlcDoc(d) {
    return {
        _id: d._id,
        title: d.title,
        docType: d.docType,
        status: d.status,
        effectiveDate: d.effectiveDate,
        fileName: d.fileName,
        fileType: d.fileType,
        fileSize: d.fileSize,
        notes: d.notes,
        archived: !!d.archived,
        uploadedAt: d.uploadedAt
    };
}

let uploadLlcDoc;
if (multer) {
    uploadLlcDoc = multer({
        storage: multer.diskStorage({
            destination: (req, file, cb) => cb(null, llcDocumentsPath),
            filename: (req, file, cb) => {
                const ext = path.extname(file.originalname).toLowerCase().replace(/[^.a-z0-9]/g, '');
                cb(null, `llc-${Date.now()}-${crypto.randomBytes(6).toString('hex')}${ext}`);
            }
        }),
        limits: { fileSize: 15 * 1024 * 1024 }, // 15MB
        fileFilter: (req, file, cb) => {
            if (['application/pdf', 'image/jpeg', 'image/png'].includes(file.mimetype)) cb(null, true);
            else cb(new Error('Invalid file type. Allowed: PDF, JPEG, PNG'));
        }
    });
}

// Get LLC info + documents
app.get('/api/admin/llc-info', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const settings = await CompanySettings.findOne();
        const stored = settings && settings.llcInfo && settings.llcInfo.legalName ? settings.toObject().llcInfo : null;
        const includeArchived = req.query.includeArchived === 'true';
        const documents = ((settings && settings.llcDocuments) || [])
            .filter(d => includeArchived || !d.archived)
            .map(serializeLlcDoc)
            .sort((a, b) => new Date(b.uploadedAt) - new Date(a.uploadedAt));

        res.json({
            llcInfo: stored || defaultLlcInfo(),
            isDefault: !stored,
            documents,
            storagePersistent: llcStoragePersistent
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Save LLC info (full replace of llcInfo, validated)
app.put('/api/admin/llc-info', authMiddleware, superAdminMiddleware, async (req, res) => {
    let info;
    try {
        info = buildLlcInfo(req.body || {});
    } catch (e) {
        return res.status(400).json({ error: e.message });
    }
    try {
        let settings = await CompanySettings.findOne();
        if (!settings) settings = new CompanySettings();

        const before = settings.llcInfo && settings.llcInfo.legalName ? llcInfoForAudit(settings.toObject().llcInfo) : null;
        settings.llcInfo = info;
        settings.updatedAt = new Date();
        settings.updatedBy = req.user._id;
        await settings.save();

        await logAudit({
            action: 'llc_info_change',
            req,
            entityType: 'CompanySettings',
            entityId: settings._id,
            entityRef: 'llcInfo',
            before,
            after: llcInfoForAudit(settings.toObject().llcInfo)
        });

        res.json({ message: 'LLC information saved', llcInfo: settings.llcInfo });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Upload an LLC document (multipart: document, title, docType, status, effectiveDate, notes)
app.post('/api/admin/llc-info/documents', authMiddleware, superAdminMiddleware, (req, res) => {
    if (!uploadLlcDoc) return res.status(500).json({ error: 'File upload not configured' });

    uploadLlcDoc.single('document')(req, res, async (err) => {
        const discard = () => { if (req.file) fs.unlink(req.file.path, () => {}); };
        if (err) return res.status(400).json({ error: err.message });
        if (!req.file) return res.status(400).json({ error: 'No file uploaded' });

        try {
            const title = String(req.body.title || '').trim();
            const docType = String(req.body.docType || 'other');
            const status = String(req.body.status || 'filed');
            if (!title) { discard(); return res.status(400).json({ error: 'Title is required' }); }
            if (!LLC_DOC_TYPES.includes(docType)) { discard(); return res.status(400).json({ error: 'Invalid document type' }); }
            if (!LLC_DOC_STATUSES.includes(status)) { discard(); return res.status(400).json({ error: 'Invalid status' }); }
            let effectiveDate;
            try { effectiveDate = parseOptionalDate(req.body.effectiveDate, 'Effective date'); }
            catch (e) { discard(); return res.status(400).json({ error: e.message }); }

            let settings = await CompanySettings.findOne();
            if (!settings) settings = new CompanySettings();

            settings.llcDocuments.push({
                title,
                docType,
                status,
                effectiveDate,
                fileName: req.file.originalname,
                storedName: req.file.filename,
                fileType: req.file.mimetype,
                fileSize: req.file.size,
                notes: String(req.body.notes || '').trim(),
                uploadedBy: req.user._id,
                uploadedAt: new Date()
            });
            settings.updatedAt = new Date();
            settings.updatedBy = req.user._id;
            await settings.save();

            const doc = settings.llcDocuments[settings.llcDocuments.length - 1];
            await logAudit({
                action: 'llc_document_upload',
                req,
                entityType: 'CompanySettings',
                entityId: settings._id,
                entityRef: `llcDocuments/${doc._id}`,
                after: serializeLlcDoc(doc)
            });

            res.json({ message: 'Document uploaded', document: serializeLlcDoc(doc) });
        } catch (error) {
            discard();
            res.status(500).json({ error: error.message });
        }
    });
});

// View an LLC document (inline). Fetched with the Bearer token, not a bare link.
app.get('/api/admin/llc-info/documents/:docId/file', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const settings = await CompanySettings.findOne();
        const doc = settings && settings.llcDocuments.id(req.params.docId);
        if (!doc) return res.status(404).json({ error: 'Document not found' });

        const filePath = path.join(llcDocumentsPath, path.basename(doc.storedName));
        if (!fs.existsSync(filePath)) return res.status(404).json({ error: 'File not found on server' });

        const safeName = String(doc.fileName || 'document').replace(/["\r\n]/g, '');
        res.setHeader('Content-Type', doc.fileType);
        res.setHeader('Content-Disposition', `inline; filename="${safeName}"`);
        res.setHeader('Cache-Control', 'no-store');
        res.sendFile(filePath);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update LLC document metadata / archive. No hard delete for legal records.
app.patch('/api/admin/llc-info/documents/:docId', authMiddleware, superAdminMiddleware, async (req, res) => {
    try {
        const settings = await CompanySettings.findOne();
        const doc = settings && settings.llcDocuments.id(req.params.docId);
        if (!doc) return res.status(404).json({ error: 'Document not found' });

        const before = serializeLlcDoc(doc);
        const b = req.body || {};
        if (b.title !== undefined) {
            const t = String(b.title).trim();
            if (!t) return res.status(400).json({ error: 'Title is required' });
            doc.title = t;
        }
        if (b.docType !== undefined) {
            if (!LLC_DOC_TYPES.includes(b.docType)) return res.status(400).json({ error: 'Invalid document type' });
            doc.docType = b.docType;
        }
        if (b.status !== undefined) {
            if (!LLC_DOC_STATUSES.includes(b.status)) return res.status(400).json({ error: 'Invalid status' });
            doc.status = b.status;
        }
        if (b.effectiveDate !== undefined) {
            try { doc.effectiveDate = parseOptionalDate(b.effectiveDate, 'Effective date'); }
            catch (e) { return res.status(400).json({ error: e.message }); }
        }
        if (b.notes !== undefined) doc.notes = String(b.notes).trim();
        if (b.archived !== undefined) doc.archived = !!b.archived;

        settings.updatedAt = new Date();
        settings.updatedBy = req.user._id;
        await settings.save();

        await logAudit({
            action: 'llc_document_change',
            req,
            entityType: 'CompanySettings',
            entityId: settings._id,
            entityRef: `llcDocuments/${doc._id}`,
            before,
            after: serializeLlcDoc(doc)
        });

        res.json({ message: 'Document updated', document: serializeLlcDoc(doc) });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ============ DISTRIBUTOR PRICING ENDPOINTS ============

// Get products for distributor pricing (hides wholesale prices)
app.get('/api/distributor/products', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        // Only distributors and admins can access
        if (!['distributor', 'admin', 'superadmin'].includes(req.user.role)) {
            return res.status(403).json({ error: 'Access denied' });
        }

        const chemicals = await Chemical.find({ isActive: true })
            .select('productName sourceSupplier category packSize unit costPrice adminPrice sellPrice adminMarginDollars marginDollars')
            .sort({ productName: 1 });

        // Get this distributor's custom pricing
        const distributorPricing = await DistributorPricing.find({ distributorId: req.user._id });
        const pricingMap = {};
        distributorPricing.forEach(p => {
            pricingMap[p.chemicalId.toString()] = p;
        });

        // Build response
        const products = chemicals.map(c => {
            const customPrice = pricingMap[c._id.toString()];
            return {
                _id: c._id,
                productName: c.productName,
                sourceSupplier: c.sourceSupplier,
                category: c.category,
                packSize: c.packSize,
                unit: c.unit,
                costPrice: serializeMoney(c.costPrice),
                adminPrice: serializeMoney(c.adminPrice),
                sellPrice: serializeMoney(c.sellPrice),
                price: serializeMoney(customPrice?.retailPrice || c.sellPrice),
                isAvailable: customPrice?.isAvailable !== false,
                notes: customPrice?.notes || ''
            };
        });

        res.json(products);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Set distributor's retail price for a product
app.put('/api/distributor/products/:chemicalId/price', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (!['distributor', 'admin', 'superadmin'].includes(req.user.role)) {
            return res.status(403).json({ error: 'Access denied' });
        }

        const { retailPrice, isAvailable, notes } = req.body;

        if (retailPrice === undefined || retailPrice < 0) {
            return res.status(400).json({ error: 'Valid retail price required' });
        }

        // Find or create distributor pricing
        let pricing = await DistributorPricing.findOne({
            distributorId: req.user._id,
            chemicalId: req.params.chemicalId
        });

        if (pricing) {
            pricing.retailPrice = retailPrice;
            if (isAvailable !== undefined) pricing.isAvailable = isAvailable;
            if (notes !== undefined) pricing.notes = notes;
            pricing.updatedAt = new Date();
            pricing.updatedBy = req.user._id;
        } else {
            pricing = new DistributorPricing({
                distributorId: req.user._id,
                chemicalId: req.params.chemicalId,
                retailPrice,
                isAvailable: isAvailable !== false,
                notes: notes || '',
                updatedBy: req.user._id
            });
        }

        await pricing.save();

        res.json({ message: 'Price updated', pricing });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Bulk update distributor prices
app.put('/api/distributor/products/bulk-price', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (!['distributor', 'admin', 'superadmin'].includes(req.user.role)) {
            return res.status(403).json({ error: 'Access denied' });
        }

        const { prices } = req.body;
        // prices: [{ chemicalId, retailPrice }, ...]

        if (!Array.isArray(prices)) {
            return res.status(400).json({ error: 'prices array required' });
        }

        let updated = 0;
        for (const item of prices) {
            if (!item.chemicalId || item.retailPrice === undefined) continue;

            await DistributorPricing.findOneAndUpdate(
                { distributorId: req.user._id, chemicalId: item.chemicalId },
                {
                    retailPrice: item.retailPrice,
                    updatedAt: new Date(),
                    updatedBy: req.user._id
                },
                { upsert: true }
            );
            updated++;
        }

        res.json({ message: `${updated} prices updated` });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all distributor pricing (superadmin only - to view all distributors' prices)
app.get('/api/admin/distributor-pricing', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        if (req.user.role !== 'superadmin') {
            return res.status(403).json({ error: 'Only superadmin can view all distributor pricing' });
        }

        const pricing = await DistributorPricing.find()
            .populate('distributorId', 'name email')
            .populate('chemicalId', 'productName packSize sellPrice costPrice')
            .sort({ 'distributorId': 1 });

        res.json(pricing);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ QUOTE REQUEST / SUBMIT QUANTITY FOR BID ============

// Submit a quote request (customer or admin on behalf of customer)
app.post('/api/quote-requests', authMiddleware, async (req, res) => {
    try {
        const { items, customerNotes, deliveryLocation, preferredDeliveryDate, customerId, crop, timing, acres, gallonsPerAcre } = req.body;

        if (!items || items.length === 0) {
            return res.status(400).json({ error: 'At least one item is required' });
        }

        // Determine customer
        let targetCustomerId = req.user._id;
        let customerName = req.user.name;
        let customerEmail = req.user.email;
        let customerPhone = req.user.phone;

        // Admin / distributor / partner can submit on behalf of a customer
        if (customerId && (req.user.role === 'admin' || req.user.role === 'superadmin' || req.user.role === 'distributor' || req.user.role === 'partner')) {
            const customer = await User.findById(customerId);
            if (customer) {
                targetCustomerId = customer._id;
                customerName = customer.name;
                customerEmail = customer.email;
                customerPhone = customer.phone;
            }
        }

        const quoteRequest = new QuoteRequest({
            customerId: targetCustomerId,
            customerName,
            customerEmail,
            customerPhone,
            representativeId: req.user.role === 'customer' ? req.user.representativeId : req.user._id,
            crop,
            timing,
            acres,
            gallonsPerAcre: gallonsPerAcre || 15,
            items: items.map(item => ({
                productName: item.productName,
                chemicalId: item.chemicalId,
                category: item.category,
                packSize: item.packSize,
                unit: item.unit,
                quantityNeeded: item.quantityNeeded,
                isPriced: false
            })),
            customerNotes,
            deliveryLocation,
            preferredDeliveryDate,
            status: 'submitted',
            createdBy: req.user._id
        });

        await quoteRequest.save();

        res.status(201).json(quoteRequest);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get quote requests (customer sees their own, admin sees all)
app.get('/api/quote-requests', authMiddleware, async (req, res) => {
    try {
        let query = {};

        if (req.user.role === 'customer') {
            query.customerId = req.user._id;
        } else if (isDistributor(req.user)) {
            // Distributors see quotes from their customers
            query.representativeId = req.user._id;
        }
        // Superadmin sees all

        const quotes = await QuoteRequest.find(query)
            .populate('customerId', 'name email')
            .populate('representativeId', 'name')
            .sort({ submittedAt: -1 });

        res.json(quotes);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single quote request
app.get('/api/quote-requests/:id', authMiddleware, async (req, res) => {
    try {
        const quote = await QuoteRequest.findById(req.params.id)
            .populate('customerId', 'name email phone')
            .populate('representativeId', 'name')
            .populate('items.chemicalId', 'productName packSize unit costPrice sellPrice');

        if (!quote) {
            return res.status(404).json({ error: 'Quote request not found' });
        }

        // Check access
        if (req.user.role === 'customer' && quote.customerId._id.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Access denied' });
        }

        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Add pricing to quote request items
app.put('/api/admin/quote-requests/:id/price', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { items, adminNotes, expiresAt } = req.body;

        const quote = await QuoteRequest.findById(req.params.id);
        if (!quote) {
            return res.status(404).json({ error: 'Quote request not found' });
        }

        // Update pricing for each item
        let estimatedTotalDec = new Decimal(0);
        for (const updatedItem of items) {
            const item = quote.items.id(updatedItem._id);
            if (item) {
                item.costPrice = updatedItem.costPrice;
                item.adminPrice = updatedItem.adminPrice;
                item.sellPrice = updatedItem.sellPrice;
                item.totalPrice = Number(new Decimal(updatedItem.sellPrice || 0).times(item.quantityNeeded).toFixed(2));
                item.priceNotes = updatedItem.priceNotes;
                item.isPriced = updatedItem.sellPrice > 0;
                estimatedTotalDec = estimatedTotalDec.plus(item.totalPrice);
            }
        }

        quote.estimatedTotal = Number(estimatedTotalDec.toFixed(2));
        quote.status = 'pricing';
        quote.pricedAt = new Date();
        quote.adminNotes = adminNotes;
        quote.updatedBy = req.user._id;
        quote.updatedAt = new Date();

        if (expiresAt) {
            quote.expiresAt = new Date(expiresAt);
        }

        await quote.save();

        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Send quote to customer
app.put('/api/admin/quote-requests/:id/send', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const quote = await QuoteRequest.findById(req.params.id);
        if (!quote) {
            return res.status(404).json({ error: 'Quote request not found' });
        }

        // Ensure all items are priced
        const unpricedItems = quote.items.filter(i => !i.isPriced);
        if (unpricedItems.length > 0) {
            return res.status(400).json({ error: `${unpricedItems.length} item(s) still need pricing` });
        }

        quote.status = 'quoted';
        quote.quotedAt = new Date();
        quote.expiresAt = quote.expiresAt || new Date(Date.now() + 7 * 24 * 60 * 60 * 1000); // 7 days default
        quote.updatedBy = req.user._id;
        quote.updatedAt = new Date();

        await quote.save();

        // TODO: Send email notification to customer

        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Customer: Accept or decline quote
app.put('/api/quote-requests/:id/respond', authMiddleware, async (req, res) => {
    try {
        const { response } = req.body; // 'accept' or 'decline'

        const quote = await QuoteRequest.findById(req.params.id);
        if (!quote) {
            return res.status(404).json({ error: 'Quote request not found' });
        }

        // Verify customer owns this quote
        if (req.user.role === 'customer' && quote.customerId.toString() !== req.user._id.toString()) {
            return res.status(403).json({ error: 'Access denied' });
        }

        if (quote.status !== 'quoted') {
            return res.status(400).json({ error: 'Quote is not in a state that can be responded to' });
        }

        // Check expiration
        if (quote.expiresAt && new Date() > quote.expiresAt) {
            quote.status = 'expired';
            await quote.save();
            return res.status(400).json({ error: 'Quote has expired' });
        }

        if (response === 'accept') {
            quote.status = 'accepted';
            quote.respondedAt = new Date();
            // Quote can now be converted to an order
        } else if (response === 'decline') {
            quote.status = 'declined';
            quote.respondedAt = new Date();
        } else {
            return res.status(400).json({ error: 'Invalid response. Use "accept" or "decline"' });
        }

        quote.updatedAt = new Date();
        await quote.save();

        res.json(quote);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Convert accepted quote to order
app.post('/api/admin/quote-requests/:id/convert-to-order', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const quote = await QuoteRequest.findById(req.params.id)
            .populate('customerId');

        if (!quote) {
            return res.status(404).json({ error: 'Quote request not found' });
        }

        if (quote.status !== 'accepted') {
            return res.status(400).json({ error: 'Quote must be accepted before converting to order' });
        }

        // Create order from quote
        const order = new Order({
            userId: quote.customerId._id,
            representativeId: quote.representativeId,
            crop: 'Quote Order',
            acres: 0,
            chemicals: quote.items.map(item => ({
                name: item.productName,
                chemicalId: item.chemicalId,
                qty: item.quantityNeeded,
                packSize: item.packSize,
                unit: item.unit,
                pricePerUnit: item.sellPrice,
                totalPrice: item.totalPrice,
                sourceSupplier: 'Quote'
            })),
            totalCost: quote.estimatedTotal,
            status: 'payment_pending',
            paymentStatus: 'pending',
            deliveryAddress: { notes: quote.deliveryLocation },
            notes: `Converted from Quote ${quote.quoteNumber}`
        });

        await order.save();

        // Update quote
        quote.status = 'converted';
        quote.convertedToOrderId = order._id;
        quote.convertedAt = new Date();
        quote.updatedBy = req.user._id;
        quote.updatedAt = new Date();
        await quote.save();

        res.json({ quote, order });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Admin: Get all quote requests with filters
app.get('/api/admin/quote-requests', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status, repId } = req.query;

        let query = {};
        if (status) query.status = status;

        if (isDistributor(req.user)) {
            query.representativeId = req.user._id;
        } else if (repId) {
            query.representativeId = repId;
        }

        const quotes = await QuoteRequest.find(query)
            .populate('customerId', 'name email')
            .populate('representativeId', 'name')
            .sort({ submittedAt: -1 });

        res.json(quotes);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ CHEMICAL VOLUME AGGREGATOR ============

// Get aggregated volume needs across all pending orders and quotes
app.get('/api/admin/chemical-volume-needs', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { includeOrders = true, includeQuotes = true } = req.query;

        const volumeNeeds = {};

        // Aggregate from pending/confirmed orders
        if (includeOrders === 'true' || includeOrders === true) {
            const orderStatuses = ['pending', 'payment_pending', 'payment_secured', 'manufacturer_ordered'];
            let orderQuery = { status: { $in: orderStatuses } };

            if (isDistributor(req.user)) {
                orderQuery.representativeId = req.user._id;
            }

            const orders = await Order.find(orderQuery).select('chemicals');

            for (const order of orders) {
                for (const chem of order.chemicals || []) {
                    const key = `${chem.name || chem.productName}|${chem.packSize || 'N/A'}|${chem.unit || 'unit'}`;
                    if (!volumeNeeds[key]) {
                        volumeNeeds[key] = {
                            productName: chem.name || chem.productName,
                            packSize: chem.packSize || 'N/A',
                            unit: chem.unit || 'unit',
                            chemicalId: chem.chemicalId,
                            totalQuantityOrders: 0,
                            totalQuantityQuotes: 0,
                            orderCount: 0,
                            quoteCount: 0
                        };
                    }
                    volumeNeeds[key].totalQuantityOrders += (chem.qty || chem.quantity || chem.packagesNeeded || 0);
                    volumeNeeds[key].orderCount++;
                }
            }
        }

        // Aggregate from submitted/pricing quotes
        if (includeQuotes === 'true' || includeQuotes === true) {
            const quoteStatuses = ['submitted', 'pricing', 'quoted', 'accepted'];
            let quoteQuery = { status: { $in: quoteStatuses } };

            if (isDistributor(req.user)) {
                quoteQuery.representativeId = req.user._id;
            }

            const quotes = await QuoteRequest.find(quoteQuery).select('items');

            for (const quote of quotes) {
                for (const item of quote.items || []) {
                    const key = `${item.productName}|${item.packSize || 'N/A'}|${item.unit || 'unit'}`;
                    if (!volumeNeeds[key]) {
                        volumeNeeds[key] = {
                            productName: item.productName,
                            packSize: item.packSize || 'N/A',
                            unit: item.unit || 'unit',
                            chemicalId: item.chemicalId,
                            totalQuantityOrders: 0,
                            totalQuantityQuotes: 0,
                            orderCount: 0,
                            quoteCount: 0
                        };
                    }
                    volumeNeeds[key].totalQuantityQuotes += (item.quantityNeeded || 0);
                    volumeNeeds[key].quoteCount++;
                }
            }
        }

        // Convert to array and add totals
        const result = Object.values(volumeNeeds).map(item => ({
            ...item,
            totalQuantity: item.totalQuantityOrders + item.totalQuantityQuotes,
            sources: `${item.orderCount} orders, ${item.quoteCount} quotes`
        }));

        // Sort by total quantity descending
        result.sort((a, b) => b.totalQuantity - a.totalQuantity);

        res.json(result);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ============ SUPPLIER BID SHEETS ============

// Create a bid sheet from volume needs
app.post('/api/admin/bid-sheets', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { title, description, items, invitedSuppliers, responseDueDate } = req.body;

        if (!items || items.length === 0) {
            return res.status(400).json({ error: 'At least one item is required' });
        }

        const bidSheet = new SupplierBidSheet({
            title: title || `Bid Request - ${new Date().toLocaleDateString()}`,
            description,
            items: items.map(item => ({
                productName: item.productName,
                chemicalId: item.chemicalId,
                category: item.category,
                packSize: item.packSize,
                unit: item.unit,
                quantityNeeded: item.quantityNeeded,
                notes: item.notes
            })),
            invitedSuppliers: (invitedSuppliers || []).map(s => ({
                supplierId: s.supplierId,
                supplierName: s.supplierName,
                contactEmail: s.contactEmail,
                contactPhone: s.contactPhone,
                status: 'invited'
            })),
            responseDueDate: responseDueDate ? new Date(responseDueDate) : new Date(Date.now() + 7 * 24 * 60 * 60 * 1000),
            status: 'draft',
            createdBy: req.user._id
        });

        await bidSheet.save();
        res.status(201).json(bidSheet);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create bid sheet from aggregated volume needs
app.post('/api/admin/bid-sheets/from-volume-needs', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { title, description, invitedSuppliers, responseDueDate } = req.body;

        // Default: aggregate only requests needed within the next 14 days.
        // Override with ?withinDays=N (0 or 'all' disables the date filter).
        const rawWithin = req.query.withinDays;
        const withinDays = (rawWithin === 'all' || rawWithin === '0')
            ? null
            : (rawWithin !== undefined ? parseInt(rawWithin, 10) : 14);
        const dateHorizon = withinDays && withinDays > 0
            ? new Date(Date.now() + withinDays * 24 * 60 * 60 * 1000)
            : null;

        // Product-name normalization: fold free-text customer requests onto
        // canonical catalog entries. Case-insensitive match; fallback to raw.
        const catalog = await Chemical.find({ isActive: true })
            .select('productName packSize unit')
            .lean();
        const catalogByName = {};
        catalog.forEach(c => {
            if (c.productName) catalogByName[c.productName.toLowerCase().trim()] = c;
        });
        const normalize = (rawName) => {
            if (!rawName) return null;
            const match = catalogByName[String(rawName).toLowerCase().trim()];
            if (match) return { productName: match.productName, packSize: match.packSize, unit: match.unit };
            return { productName: String(rawName).trim(), packSize: null, unit: null };
        };

        const volumeNeeds = {};
        const addToBucket = (rawName, packSize, unit, chemicalId, quantity) => {
            if (!rawName || !(quantity > 0)) return;
            const norm = normalize(rawName);
            if (!norm) return;
            const finalPackSize = norm.packSize || packSize || 'N/A';
            const finalUnit = norm.unit || unit || 'unit';
            const key = `${norm.productName}|${finalPackSize}|${finalUnit}`;
            if (!volumeNeeds[key]) {
                volumeNeeds[key] = {
                    productName: norm.productName,
                    packSize: finalPackSize,
                    unit: finalUnit,
                    chemicalId: chemicalId || null,
                    quantityNeeded: 0
                };
            }
            volumeNeeds[key].quantityNeeded += quantity;
            if (!volumeNeeds[key].chemicalId && chemicalId) {
                volumeNeeds[key].chemicalId = chemicalId;
            }
        };

        // Source 1: ChemicalOrder (modern customer-placed orders)
        const chemicalOrderStatuses = ['submitted', 'confirmed', 'ordered_from_supplier', 'received', 'ready_for_pickup', 'payment_pending', 'payment_secured'];
        const chemOrders = await ChemicalOrder.find({ status: { $in: chemicalOrderStatuses } })
            .select('items')
            .lean();
        for (const order of chemOrders) {
            for (const item of order.items || []) {
                addToBucket(item.productName, item.packSize, item.unit, item.chemicalId, item.quantity || 0);
            }
        }

        // Source 2: Legacy Order (admin-created via for-customer route).
        // Keep-alive until the pricing refactor retires this write path.
        const legacyOrderStatuses = ['pending', 'payment_pending', 'payment_secured', 'manufacturer_ordered'];
        const legacyOrders = await Order.find({ status: { $in: legacyOrderStatuses } })
            .select('chemicals')
            .lean();
        for (const order of legacyOrders) {
            for (const chem of order.chemicals || []) {
                const qty = chem.qty || chem.quantity || chem.packagesNeeded || 0;
                addToBucket(chem.name || chem.productName, chem.packSize, chem.unit, chem.chemicalId, qty);
            }
        }

        // Source 3: PriceMiningQuote (customer 2-week-out requests, not yet orders).
        // Filtered by neededBy when present; records without neededBy fall through
        // (can't filter them without losing legacy data).
        const pmqQuery = { status: 'open' };
        if (dateHorizon) {
            pmqQuery.$or = [
                { neededBy: { $lte: dateHorizon } },
                { neededBy: null },
                { neededBy: { $exists: false } }
            ];
        }
        const pmQuotes = await PriceMiningQuote.find(pmqQuery)
            .select('lines product supplier')
            .lean();
        for (const quote of pmQuotes) {
            if (Array.isArray(quote.lines) && quote.lines.length > 0) {
                for (const line of quote.lines) {
                    const qty = parseFloat(line.quantity) || 0;
                    addToBucket(line.product, null, null, null, qty);
                }
            } else if (quote.product) {
                // Legacy single-line shape: quantity was stuffed into 'supplier'
                addToBucket(quote.product, null, null, null, parseFloat(quote.supplier) || 0);
            }
        }

        // Source 4: QuoteRequest (kept from original aggregation)
        const quoteStatuses = ['submitted', 'pricing', 'quoted', 'accepted'];
        const quotes = await QuoteRequest.find({ status: { $in: quoteStatuses } })
            .select('items')
            .lean();
        for (const q of quotes) {
            for (const item of q.items || []) {
                addToBucket(item.productName, item.packSize, item.unit, item.chemicalId, item.quantityNeeded || 0);
            }
        }

        const items = Object.values(volumeNeeds).filter(i => i.quantityNeeded > 0);

        if (items.length === 0) {
            return res.status(400).json({ error: 'No pending volume needs found' });
        }

        const horizonNote = withinDays
            ? ` (within ${withinDays} days)`
            : '';
        const bidSheet = new SupplierBidSheet({
            title: title || `Volume Needs Bid - ${new Date().toLocaleDateString()}`,
            description: description || `Auto-generated from pending orders, quote requests, and price mining submissions${horizonNote}`,
            items,
            invitedSuppliers: (invitedSuppliers || []).map(s => ({
                supplierId: s.supplierId,
                supplierName: s.supplierName,
                contactEmail: s.contactEmail,
                contactPhone: s.contactPhone,
                status: 'invited'
            })),
            responseDueDate: responseDueDate ? new Date(responseDueDate) : new Date(Date.now() + 7 * 24 * 60 * 60 * 1000),
            status: 'draft',
            createdBy: req.user._id
        });

        await bidSheet.save();
        res.status(201).json(bidSheet);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get all bid sheets
app.get('/api/admin/bid-sheets', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { status } = req.query;
        let query = {};
        if (status) query.status = status;

        const bidSheets = await SupplierBidSheet.find(query)
            .sort({ createdAt: -1 })
            .populate('createdBy', 'name');

        res.json(bidSheets);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get single bid sheet
app.get('/api/admin/bid-sheets/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const bidSheet = await SupplierBidSheet.findById(req.params.id)
            .populate('createdBy', 'name')
            .populate('items.chemicalId', 'productName costPrice sellPrice');

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        res.json(bidSheet);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update bid sheet items (draft only). Only quantityNeeded is mutable
// — all other item fields are preserved. Blocks edits on any non-draft
// status so suppliers can't have the contractual quantities shifted
// under them after the sheet was sent.
app.put('/api/admin/bid-sheets/:id', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { items } = req.body;
        const sheet = await SupplierBidSheet.findById(req.params.id);
        if (!sheet) return res.status(404).json({ error: 'Bid sheet not found' });
        if (sheet.status !== 'draft') {
            return res.status(400).json({ error: 'Only draft bid sheets can be edited. Create a new bid sheet to change quantities after sending.' });
        }
        if (!Array.isArray(items) || items.length === 0) {
            return res.status(400).json({ error: 'Items array required' });
        }
        // Only update quantityNeeded — preserve all other item fields
        sheet.items = sheet.items.map((item) => {
            const updated = items.find(i =>
                (i._id && item._id && i._id.toString() === item._id.toString()) ||
                i.productName === item.productName
            );
            if (updated && updated.quantityNeeded !== undefined) {
                item.quantityNeeded = parseFloat(updated.quantityNeeded) || item.quantityNeeded;
            }
            return item;
        });
        sheet.updatedAt = new Date();
        await sheet.save();
        res.json({ message: 'Bid sheet updated', sheet });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Add suppliers to bid sheet
app.put('/api/admin/bid-sheets/:id/suppliers', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { suppliers } = req.body;
        const bidSheet = await SupplierBidSheet.findById(req.params.id);

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        // Add new suppliers
        for (const s of suppliers) {
            const exists = bidSheet.invitedSuppliers.find(
                inv => inv.supplierName === s.supplierName || inv.supplierId?.toString() === s.supplierId
            );
            if (!exists) {
                bidSheet.invitedSuppliers.push({
                    supplierId: s.supplierId,
                    supplierName: s.supplierName,
                    contactEmail: s.contactEmail,
                    contactPhone: s.contactPhone,
                    status: 'invited'
                });
            }
        }

        bidSheet.updatedAt = new Date();
        bidSheet.updatedBy = req.user._id;
        await bidSheet.save();

        res.json(bidSheet);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Send bid sheet to suppliers - actually emails each invited supplier with the
// bid request. Skips placeholder @acreprofit.com emails (Sims until Kyle sources
// a real contact). Partial success: one failed email doesn't abort the batch.
app.put('/api/admin/bid-sheets/:id/send', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const bidSheet = await SupplierBidSheet.findById(req.params.id);

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        if (!bidSheet.invitedSuppliers || bidSheet.invitedSuppliers.length === 0) {
            return res.status(400).json({ error: 'No suppliers invited to bid' });
        }

        // Freshen contact info from the supplier User doc in case email/name
        // drifted since the bid sheet was created
        const supplierIds = bidSheet.invitedSuppliers
            .map(s => s.supplierId)
            .filter(Boolean);
        const freshSuppliers = supplierIds.length > 0
            ? await User.find({ _id: { $in: supplierIds }, role: 'supplier' })
                .select('email name companyName bidEligible')
                .lean()
            : [];
        const freshMap = {};
        freshSuppliers.forEach(s => { freshMap[s._id.toString()] = s; });

        // Build the bid items block once - same HTML used in every supplier email
        const itemsHtml = (bidSheet.items || []).map(i => `
            <tr>
                <td style="padding:8px; border-bottom:1px solid #eee;"><strong>${i.productName}</strong></td>
                <td style="padding:8px; border-bottom:1px solid #eee;">${i.packSize || '-'}</td>
                <td style="padding:8px; border-bottom:1px solid #eee; text-align:right;">${i.quantityNeeded || 0} ${i.unit || ''}</td>
                <td style="padding:8px; border-bottom:1px solid #eee; color:#666; font-size:0.9em;">${i.notes || ''}</td>
            </tr>
        `).join('');

        const responseDueStr = bidSheet.responseDueDate
            ? new Date(bidSheet.responseDueDate).toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' })
            : '7 days from now';
        const frontendUrl = process.env.FRONTEND_URL || 'https://acreprofit.com';

        const transporter = createEmailTransporter();
        const sendResults = { sent: 0, skipped: 0, failed: 0, details: [] };

        for (const invited of bidSheet.invitedSuppliers) {
            // Use freshest email from supplier User doc when available
            const fresh = invited.supplierId ? freshMap[invited.supplierId.toString()] : null;
            const email = (fresh?.email || invited.contactEmail || '').toLowerCase().trim();
            const displayName = fresh?.companyName || invited.supplierName || 'Supplier';

            // Placeholder-email skip: any @acreprofit.com address means mail
            // forwarding isn't set up for this supplier yet. Mark as skipped
            // rather than sending mail that will never route anywhere.
            if (!email || email.endsWith('@acreprofit.com')) {
                invited.lastEmailError = 'skipped: placeholder or missing email';
                sendResults.skipped++;
                sendResults.details.push({ supplier: displayName, result: 'skipped', reason: 'placeholder email' });
                console.warn(`Bid ${bidSheet.bidNumber}: skipped ${displayName} - ${invited.lastEmailError}`);
                continue;
            }

            if (!transporter) {
                invited.lastEmailError = 'skipped: email transporter not configured (SMTP env vars missing)';
                sendResults.skipped++;
                sendResults.details.push({ supplier: displayName, result: 'skipped', reason: 'SMTP not configured' });
                continue;
            }

            const mailBody = `
                <div style="font-family: Arial, sans-serif; max-width: 680px; margin: 0 auto;">
                    <div style="background:#2d5a27; color:white; padding:18px 24px;">
                        <h1 style="margin:0; font-size:1.4rem;">Acre Profit — Bid Request</h1>
                        <div style="font-size:0.95rem; opacity:0.9; margin-top:4px;">${bidSheet.bidNumber} · ${bidSheet.title}</div>
                    </div>
                    <div style="padding:20px 24px; background:#f9f9f9;">
                        <p>Hi ${displayName},</p>
                        <p>We're pooling orders across our farmers and requesting quotes on the following products.
                        ${bidSheet.description ? `<br><em>${bidSheet.description}</em>` : ''}</p>

                        <div style="background:#fff; padding:14px; border-radius:6px; margin:16px 0;">
                            <div style="font-weight:700; color:#2d5a27; margin-bottom:8px;">Please respond by: ${responseDueStr}</div>
                            <div style="color:#666; font-size:0.9em;">Reply to this email with your per-unit pricing, availability, lead time, and any freight/payment terms.</div>
                        </div>

                        <table style="width:100%; border-collapse:collapse; background:#fff; margin-bottom:16px;">
                            <thead>
                                <tr style="background:#f1f5f0;">
                                    <th style="padding:10px; text-align:left; border-bottom:2px solid #2d5a27;">Product</th>
                                    <th style="padding:10px; text-align:left; border-bottom:2px solid #2d5a27;">Pack Size</th>
                                    <th style="padding:10px; text-align:right; border-bottom:2px solid #2d5a27;">Quantity Needed</th>
                                    <th style="padding:10px; text-align:left; border-bottom:2px solid #2d5a27;">Notes</th>
                                </tr>
                            </thead>
                            <tbody>${itemsHtml}</tbody>
                        </table>

                        <p style="color:#666; font-size:0.9em;">
                            Questions: reply to this email or contact ${req.user.name || 'our team'} directly.<br>
                            Acre Profit · ${frontendUrl}
                        </p>
                    </div>
                </div>
            `;

            try {
                await transporter.sendMail({
                    from: process.env.EMAIL_FROM || '"Acre Profit" <contact@acreprofit.com>',
                    to: email,
                    subject: `Bid Request ${bidSheet.bidNumber} — ${bidSheet.title}`,
                    html: mailBody
                });
                invited.emailedAt = new Date();
                invited.lastEmailError = undefined;
                sendResults.sent++;
                sendResults.details.push({ supplier: displayName, result: 'sent', email });
                console.log(`Bid ${bidSheet.bidNumber} sent to ${displayName} at ${email}`);
            } catch (err) {
                invited.lastEmailError = err.message;
                sendResults.failed++;
                sendResults.details.push({ supplier: displayName, result: 'failed', reason: err.message });
                console.error(`Bid ${bidSheet.bidNumber}: send failed for ${displayName}: ${err.message}`);
            }

            invited.invitedAt = invited.invitedAt || new Date();
        }

        bidSheet.status = 'sent';
        bidSheet.sentAt = new Date();
        bidSheet.updatedAt = new Date();
        bidSheet.updatedBy = req.user._id;
        // Mongoose's nested array change detection is unreliable when modifying
        // sub-document fields in a loop. Force the dirty flag to guarantee writes.
        bidSheet.markModified('invitedSuppliers');

        await bidSheet.save();

        await logAudit({
            action: 'bid_sheet_sent',
            req,
            entityType: 'SupplierBidSheet',
            entityId: bidSheet._id,
            entityRef: bidSheet.bidNumber,
            reason: `Sent bid ${bidSheet.bidNumber} to suppliers`,
            after: sendResults
        });

        res.json({
            message: `Bid sheet ${bidSheet.bidNumber} processed: ${sendResults.sent} sent, ${sendResults.skipped} skipped, ${sendResults.failed} failed`,
            results: sendResults,
            bidSheet
        });
    } catch (error) {
        console.error('Bid sheet send error:', error);
        res.status(400).json({ error: error.message });
    }
});

// Record a supplier's bid response
app.post('/api/admin/bid-sheets/:id/responses', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { supplierName, supplierId, itemPricing, freight, validUntil, paymentTerms, deliveryTerms, bidNotes } = req.body;

        const bidSheet = await SupplierBidSheet.findById(req.params.id);

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        // Calculate totals
        let subtotalDec = new Decimal(0);
        const pricedItems = itemPricing.map((ip, idx) => {
            const item = bidSheet.items[ip.itemIndex] || bidSheet.items[idx];
            const totalPrice = Number(new Decimal(ip.pricePerUnit || 0).times(item?.quantityNeeded || ip.quantity || 0).toFixed(2));
            subtotalDec = subtotalDec.plus(totalPrice);
            return {
                productName: item?.productName || ip.productName,
                itemIndex: ip.itemIndex ?? idx,
                pricePerUnit: ip.pricePerUnit,
                totalPrice,
                availableQuantity: ip.availableQuantity,
                leadTimeDays: ip.leadTimeDays,
                notes: ip.notes
            };
        });

        const subtotal = Number(subtotalDec.toFixed(2));
        const totalBid = Number(subtotalDec.plus(freight || 0).toFixed(2));

        // Add or update supplier response
        const existingBidIdx = bidSheet.supplierBids.findIndex(
            b => b.supplierName === supplierName || b.supplierId?.toString() === supplierId
        );

        const bidResponse = {
            supplierId,
            supplierName,
            receivedAt: new Date(),
            itemPricing: pricedItems,
            subtotal,
            freight: freight || 0,
            totalBid,
            validUntil: validUntil ? new Date(validUntil) : new Date(Date.now() + 14 * 24 * 60 * 60 * 1000),
            paymentTerms,
            deliveryTerms,
            bidNotes,
            isSelected: false
        };

        if (existingBidIdx >= 0) {
            bidSheet.supplierBids[existingBidIdx] = bidResponse;
        } else {
            bidSheet.supplierBids.push(bidResponse);
        }

        // Update invited supplier status
        const invitedIdx = bidSheet.invitedSuppliers.findIndex(
            s => s.supplierName === supplierName || s.supplierId?.toString() === supplierId
        );
        if (invitedIdx >= 0) {
            bidSheet.invitedSuppliers[invitedIdx].status = 'responded';
        }

        // Update bid sheet status
        if (bidSheet.status === 'sent') {
            bidSheet.status = 'responses_received';
        }

        bidSheet.updatedAt = new Date();
        bidSheet.updatedBy = req.user._id;
        await bidSheet.save();

        res.json(bidSheet);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Award bid to a supplier
app.put('/api/admin/bid-sheets/:id/award', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { supplierBidId, supplierName } = req.body;

        const bidSheet = await SupplierBidSheet.findById(req.params.id);

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        // Find the winning bid
        const winningBid = bidSheet.supplierBids.find(
            b => b._id.toString() === supplierBidId || b.supplierName === supplierName
        );

        if (!winningBid) {
            return res.status(400).json({ error: 'Supplier bid not found' });
        }

        // Mark as selected
        bidSheet.supplierBids.forEach(b => {
            b.isSelected = false;
        });
        winningBid.isSelected = true;
        winningBid.selectedAt = new Date();

        bidSheet.status = 'awarded';
        bidSheet.awardedAt = new Date();
        bidSheet.awardedSupplierId = winningBid.supplierId;
        bidSheet.awardedSupplierName = winningBid.supplierName;
        bidSheet.updatedAt = new Date();
        bidSheet.updatedBy = req.user._id;

        await bidSheet.save();

        res.json({ message: `Bid awarded to ${winningBid.supplierName}`, bidSheet });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Create PO from awarded bid
app.post('/api/admin/bid-sheets/:id/create-po', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const bidSheet = await SupplierBidSheet.findById(req.params.id);

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        if (bidSheet.status !== 'awarded') {
            return res.status(400).json({ error: 'Bid must be awarded before creating PO' });
        }

        const winningBid = bidSheet.supplierBids.find(b => b.isSelected);
        if (!winningBid) {
            return res.status(400).json({ error: 'No winning bid found' });
        }

        // Create PO from winning bid
        const poItems = winningBid.itemPricing.map((ip, idx) => {
            const bidItem = bidSheet.items[ip.itemIndex] || bidSheet.items[idx];
            return {
                productName: bidItem?.productName || ip.productName,
                chemicalId: bidItem?.chemicalId,
                packSize: bidItem?.packSize,
                unit: bidItem?.unit,
                quantityOrdered: bidItem?.quantityNeeded || ip.availableQuantity,
                pricePerUnit: ip.pricePerUnit,
                totalPrice: ip.totalPrice
            };
        });

        const po = new PurchaseOrder({
            supplier: {
                name: winningBid.supplierName,
                contact: '',
                phone: '',
                email: ''
            },
            items: poItems,
            subtotal: winningBid.subtotal,
            freight: winningBid.freight,
            totalCost: winningBid.totalBid,
            status: 'draft',
            orderDate: new Date(),
            notes: `Created from Bid Sheet ${bidSheet.bidNumber}`,
            createdBy: req.user._id
        });

        await po.save();

        // Update bid sheet
        bidSheet.status = 'po_created';
        bidSheet.purchaseOrderId = po._id;
        bidSheet.updatedAt = new Date();
        bidSheet.updatedBy = req.user._id;
        await bidSheet.save();

        res.json({ message: 'Purchase Order created', purchaseOrder: po, bidSheet });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Compare supplier bids (returns ranked comparison)
app.get('/api/admin/bid-sheets/:id/compare', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const bidSheet = await SupplierBidSheet.findById(req.params.id);

        if (!bidSheet) {
            return res.status(404).json({ error: 'Bid sheet not found' });
        }

        if (bidSheet.supplierBids.length === 0) {
            return res.json({ message: 'No supplier bids to compare', comparison: [] });
        }

        // Rank by total bid (lowest first)
        const ranked = bidSheet.supplierBids
            .map(bid => ({
                supplierName: bid.supplierName,
                totalBid: bid.totalBid,
                subtotal: bid.subtotal,
                freight: bid.freight,
                itemCount: bid.itemPricing.length,
                avgPricePerItem: bid.subtotal / bid.itemPricing.length,
                validUntil: bid.validUntil,
                paymentTerms: bid.paymentTerms,
                isSelected: bid.isSelected,
                receivedAt: bid.receivedAt
            }))
            .sort((a, b) => a.totalBid - b.totalBid);

        // Add rank and savings info
        const lowestBid = ranked[0]?.totalBid || 0;
        ranked.forEach((bid, idx) => {
            bid.rank = idx + 1;
            bid.savingsVsHighest = ranked[ranked.length - 1].totalBid - bid.totalBid;
            bid.percentAboveLowest = lowestBid > 0 ? ((bid.totalBid - lowestBid) / lowestBid * 100).toFixed(1) : 0;
        });

        res.json({
            bidNumber: bidSheet.bidNumber,
            itemCount: bidSheet.items.length,
            supplierCount: bidSheet.supplierBids.length,
            comparison: ranked
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// ---- CHEMICAL MIX RECIPE BOOK ROUTES ----

// Get all public mixes (recipe book browse)
app.get('/api/mixes', async (req, res) => {
    try {
        const {
            crop,
            timing,
            search,
            tags,
            sort = 'popular',
            page = 1,
            limit = 20
        } = req.query;

        const query = { status: 'published', isPublic: true };

        if (crop) query.crop = crop;
        if (timing) query.timing = timing;
        if (tags) query.tags = { $in: tags.split(',') };

        // Text search
        if (search) {
            query.$text = { $search: search };
        }

        // Sorting options
        let sortOption = {};
        switch (sort) {
            case 'popular':
                sortOption = { totalOrders: -1, averageRating: -1 };
                break;
            case 'rating':
                sortOption = { averageRating: -1, totalRatings: -1 };
                break;
            case 'newest':
                sortOption = { publishedAt: -1 };
                break;
            case 'views':
                sortOption = { totalViews: -1 };
                break;
            default:
                sortOption = { totalOrders: -1 };
        }

        const skip = (parseInt(page) - 1) * parseInt(limit);

        const [mixes, total] = await Promise.all([
            ChemicalMix.find(query)
                .sort(sortOption)
                .skip(skip)
                .limit(parseInt(limit))
                .populate('ingredients.chemicalId', 'productName category sellPrice packSize unit')
                .lean(),
            ChemicalMix.countDocuments(query)
        ]);

        // Hide creator info for anonymous mixes
        const safeMixes = mixes.map(mix => {
            if (mix.isAnonymous) {
                delete mix.createdBy;
            }
            return mix;
        });

        res.json({
            mixes: safeMixes,
            pagination: {
                page: parseInt(page),
                limit: parseInt(limit),
                total,
                pages: Math.ceil(total / parseInt(limit))
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get single mix by slug or ID
app.get('/api/mixes/:identifier', async (req, res) => {
    try {
        const { identifier } = req.params;

        // Try to find by slug first, then by ID
        let mix = await ChemicalMix.findOne({ slug: identifier })
            .populate('ingredients.chemicalId', 'productName category sellPrice packSize unit epaRegistrationNumber isRestrictedUse signalWord activeIngredients')
            .populate('createdBy', 'name farm.name');

        if (!mix && mongoose.Types.ObjectId.isValid(identifier)) {
            mix = await ChemicalMix.findById(identifier)
                .populate('ingredients.chemicalId', 'productName category sellPrice packSize unit epaRegistrationNumber isRestrictedUse signalWord activeIngredients')
                .populate('createdBy', 'name farm.name');
        }

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        // Increment view count
        await ChemicalMix.findByIdAndUpdate(mix._id, { $inc: { totalViews: 1 } });

        // Convert to object and handle anonymity
        const mixObj = mix.toObject();
        if (mixObj.isAnonymous) {
            mixObj.createdBy = mixObj.creatorDisplayName ? { name: mixObj.creatorDisplayName } : { name: 'Anonymous Farmer' };
        }

        res.json(mixObj);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get my mixes (authenticated)
app.get('/api/my-mixes', authMiddleware, async (req, res) => {
    try {
        const mixes = await ChemicalMix.find({ createdBy: req.user._id })
            .sort({ updatedAt: -1 })
            .populate('ingredients.chemicalId', 'productName category sellPrice packSize unit')
            .lean();

        res.json(mixes);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Create a new mix
app.post('/api/mixes', authMiddleware, async (req, res) => {
    try {
        let {
            name,
            crop,
            timing,
            timingNotes,
            ingredients,
            gallonsPerAcre,
            description,
            story,
            tips,
            tags,
            isAnonymous,
            creatorDisplayName,
            status,
            groundType,
            rotationRestrictions,
            grazingRestrictions,
            applications,
            visibility,
            sprayParams,
            basedOn
        } = req.body;

        // If frontend sent an "applications" array (from Build a Recipe / Save Custom Recipe),
        // flatten it into ingredients + timing
        if ((!ingredients || ingredients.length === 0) && applications && applications.length > 0) {
            timing = applications[0].timing || applications[0].name || 'Custom';
            ingredients = [];
            applications.forEach(app => {
                (app.chemicals || []).forEach(c => {
                    ingredients.push({
                        productName: c.productName,
                        rate: c.rate,
                        rateUnit: c.rateUnit,
                        timing: app.name,
                        packSize: c.packSize,
                        unit: c.unit,
                        unitsPerPack: c.unitsPerPack
                    });
                });
            });
            if (sprayParams?.gallonsPerAcre) gallonsPerAcre = sprayParams.gallonsPerAcre;
            if (basedOn && !description) description = `Based on ${basedOn}`;
        }

        // Map visibility to isPublic
        const isPublic = visibility === 'public';

        if (!name || !crop || !timing || !ingredients || ingredients.length === 0) {
            return res.status(400).json({ error: 'Name, crop, timing, and at least one ingredient are required' });
        }

        // Validate and populate ingredient names
        const populatedIngredients = await Promise.all(
            ingredients.map(async (ing) => {
                if (ing.chemicalId) {
                    const chemical = await Chemical.findById(ing.chemicalId);
                    if (chemical) {
                        return {
                            ...ing,
                            productName: chemical.productName,
                            category: chemical.category
                        };
                    }
                }
                return ing;
            })
        );

        // Auto-generate restrictions if not provided by the user
        let autoGroundType = groundType || null;
        let autoRotation = rotationRestrictions || null;
        let autoGrazing = grazingRestrictions || null;

        if (!autoGroundType || !autoRotation || !autoGrazing) {
            const generated = generateRecipeRestrictions(populatedIngredients);
            if (!autoGroundType) autoGroundType = generated.groundType;
            if (!autoRotation) autoRotation = generated.rotationRestrictions;
            if (!autoGrazing) autoGrazing = generated.grazingRestrictions;
        }

        const mix = new ChemicalMix({
            name,
            crop,
            timing,
            timingNotes,
            ingredients: populatedIngredients,
            gallonsPerAcre: gallonsPerAcre || 15,
            description,
            story,
            tips,
            tags: tags || [],
            isAnonymous: isAnonymous !== false, // Default to anonymous
            isPublic,
            creatorDisplayName,
            createdBy: req.user._id,
            status: status || (isPublic ? 'published' : 'draft'),
            publishedAt: (status === 'published' || isPublic) ? new Date() : null,
            groundType: autoGroundType,
            rotationRestrictions: autoRotation,
            grazingRestrictions: autoGrazing
        });

        await mix.save();
        res.status(201).json(mix);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Update a mix
app.put('/api/mixes/:id', authMiddleware, async (req, res) => {
    try {
        const mix = await ChemicalMix.findById(req.params.id);

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        // Only creator can edit (or admin)
        if (mix.createdBy.toString() !== req.user._id.toString() && !isAdminLevel(req.user)) {
            return res.status(403).json({ error: 'Not authorized to edit this mix' });
        }

        const updates = req.body;

        // If changing to published, set publishedAt
        if (updates.status === 'published' && mix.status !== 'published') {
            updates.publishedAt = new Date();
        }

        // Re-populate ingredient names if ingredients changed
        if (updates.ingredients) {
            updates.ingredients = await Promise.all(
                updates.ingredients.map(async (ing) => {
                    if (ing.chemicalId) {
                        const chemical = await Chemical.findById(ing.chemicalId);
                        if (chemical) {
                            return {
                                ...ing,
                                productName: chemical.productName,
                                category: chemical.category
                            };
                        }
                    }
                    return ing;
                })
            );
        }

        Object.assign(mix, updates);
        await mix.save();

        res.json(mix);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Delete a mix
app.delete('/api/mixes/:id', authMiddleware, async (req, res) => {
    try {
        const mix = await ChemicalMix.findById(req.params.id);

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        // Only creator can delete (or admin)
        if (mix.createdBy.toString() !== req.user._id.toString() && !isAdminLevel(req.user)) {
            return res.status(403).json({ error: 'Not authorized to delete this mix' });
        }

        await ChemicalMix.findByIdAndDelete(req.params.id);
        await ChemicalMixRating.deleteMany({ mixId: req.params.id });

        res.json({ message: 'Mix deleted successfully' });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Add yield data to a mix
app.post('/api/mixes/:id/yield-data', authMiddleware, async (req, res) => {
    try {
        const mix = await ChemicalMix.findById(req.params.id);

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        if (mix.createdBy.toString() !== req.user._id.toString() && !isAdminLevel(req.user)) {
            return res.status(403).json({ error: 'Not authorized' });
        }

        const yieldEntry = {
            year: req.body.year || new Date().getFullYear(),
            crop: req.body.crop || mix.crop,
            acres: req.body.acres,
            yieldPerAcre: req.body.yieldPerAcre,
            yieldUnit: req.body.yieldUnit || 'bu/acre',
            location: req.body.location,
            notes: req.body.notes,
            imageUrl: req.body.imageUrl
        };

        mix.yieldData.push(yieldEntry);
        await mix.save();

        res.json(mix);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Add images to a mix
app.post('/api/mixes/:id/images', authMiddleware, async (req, res) => {
    try {
        const mix = await ChemicalMix.findById(req.params.id);

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        if (mix.createdBy.toString() !== req.user._id.toString() && !isAdminLevel(req.user)) {
            return res.status(403).json({ error: 'Not authorized' });
        }

        const { url, caption } = req.body;

        if (!url) {
            return res.status(400).json({ error: 'Image URL is required' });
        }

        mix.images.push({ url, caption, uploadedAt: new Date() });
        await mix.save();

        res.json(mix);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Rate a mix
app.post('/api/mixes/:id/ratings', authMiddleware, async (req, res) => {
    try {
        const { rating, review, usedOnCrop, usedOnAcres, yieldResult, yieldUnit, wouldRecommend, madeModifications, modifications, images } = req.body;

        if (!rating || rating < 1 || rating > 5) {
            return res.status(400).json({ error: 'Rating must be between 1 and 5' });
        }

        const mix = await ChemicalMix.findById(req.params.id);
        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        // Check for existing rating
        let existingRating = await ChemicalMixRating.findOne({
            mixId: req.params.id,
            userId: req.user._id
        });

        if (existingRating) {
            // Update existing rating
            existingRating.rating = rating;
            existingRating.review = review;
            existingRating.usedOnCrop = usedOnCrop;
            existingRating.usedOnAcres = usedOnAcres;
            existingRating.yieldResult = yieldResult;
            existingRating.yieldUnit = yieldUnit;
            existingRating.wouldRecommend = wouldRecommend;
            existingRating.madeModifications = madeModifications;
            existingRating.modifications = modifications;
            existingRating.images = images || [];
            await existingRating.save();
        } else {
            // Create new rating
            existingRating = new ChemicalMixRating({
                mixId: req.params.id,
                userId: req.user._id,
                rating,
                review,
                usedOnCrop,
                usedOnAcres,
                yieldResult,
                yieldUnit,
                wouldRecommend,
                madeModifications,
                modifications,
                images: images || []
            });
            await existingRating.save();
        }

        // Update mix stats
        await updateMixRatingStats(req.params.id);

        res.json(existingRating);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get ratings for a mix
app.get('/api/mixes/:id/ratings', async (req, res) => {
    try {
        const { page = 1, limit = 10 } = req.query;
        const skip = (parseInt(page) - 1) * parseInt(limit);

        const [ratings, total] = await Promise.all([
            ChemicalMixRating.find({ mixId: req.params.id })
                .sort({ helpfulVotes: -1, createdAt: -1 })
                .skip(skip)
                .limit(parseInt(limit))
                .populate('userId', 'name farm.state')
                .lean(),
            ChemicalMixRating.countDocuments({ mixId: req.params.id })
        ]);

        res.json({
            ratings,
            pagination: {
                page: parseInt(page),
                limit: parseInt(limit),
                total,
                pages: Math.ceil(total / parseInt(limit))
            }
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Vote a rating as helpful
app.post('/api/ratings/:id/helpful', authMiddleware, async (req, res) => {
    try {
        const rating = await ChemicalMixRating.findByIdAndUpdate(
            req.params.id,
            { $inc: { helpfulVotes: 1 } },
            { new: true }
        );

        if (!rating) {
            return res.status(404).json({ error: 'Rating not found' });
        }

        res.json(rating);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Order ingredients from a mix (create order from mix)
app.post('/api/mixes/:id/order', authMiddleware, async (req, res) => {
    try {
        const { acres, gallonsPerAcre } = req.body;

        if (!acres || acres <= 0) {
            return res.status(400).json({ error: 'Acres is required' });
        }

        const mix = await ChemicalMix.findById(req.params.id)
            .populate('ingredients.chemicalId');

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        // Calculate quantities needed for each ingredient
        const orderItems = mix.ingredients.map(ing => {
            const chemical = ing.chemicalId;
            if (!chemical) {
                return null; // Chemical no longer exists
            }

            // Calculate total needed based on rate and acres
            const ratePerAcre = ing.rate;
            const totalNeeded = ratePerAcre * acres;

            // Convert to packages based on pack size
            const unitsPerPack = chemical.unitsPerPack || 1;
            const packagesNeeded = Math.ceil(totalNeeded / unitsPerPack);

            return {
                chemicalId: chemical._id,
                productName: chemical.productName,
                category: chemical.category,
                rate: ing.rate,
                rateUnit: ing.rateUnit,
                totalNeeded,
                packagesNeeded,
                packSize: chemical.packSize,
                unit: chemical.unit,
                pricePerPackage: chemical.sellPrice,
                lineTotal: packagesNeeded * chemical.sellPrice
            };
        }).filter(item => item !== null);

        // Increment mix order count
        await ChemicalMix.findByIdAndUpdate(mix._id, { $inc: { totalOrders: 1 } });

        // Return order summary (user can proceed to checkout)
        res.json({
            mix: {
                id: mix._id,
                name: mix.name,
                crop: mix.crop,
                timing: mix.timing
            },
            acres,
            gallonsPerAcre: gallonsPerAcre || mix.gallonsPerAcre,
            totalWaterVolume: (gallonsPerAcre || mix.gallonsPerAcre) * acres,
            items: orderItems,
            subtotal: Number(orderItems.reduce((sum, item) => sum.plus(new Decimal(item.lineTotal || 0)), new Decimal(0)).toFixed(2))
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// AI Analysis - Analyze mix for restrictions, compatibility, etc.
app.post('/api/mixes/:id/analyze', authMiddleware, async (req, res) => {
    try {
        const mix = await ChemicalMix.findById(req.params.id)
            .populate('ingredients.chemicalId', 'productName category activeIngredients isRestrictedUse signalWord hazardClassifications requiredCertifications sdsUrl labelUrl');

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        // Build analysis data from chemicals
        const ingredientData = mix.ingredients.map(ing => {
            const chem = ing.chemicalId;
            if (!chem) return { productName: ing.productName, rate: ing.rate, rateUnit: ing.rateUnit };

            return {
                productName: chem.productName,
                category: chem.category,
                rate: ing.rate,
                rateUnit: ing.rateUnit,
                activeIngredients: chem.activeIngredients,
                isRestrictedUse: chem.isRestrictedUse,
                signalWord: chem.signalWord,
                hazardClassifications: chem.hazardClassifications,
                requiredCertifications: chem.requiredCertifications
            };
        });

        // Extract modes of action from active ingredients
        const modesOfAction = [];
        const activeIngredientsList = [];

        ingredientData.forEach(ing => {
            if (ing.activeIngredients) {
                ing.activeIngredients.forEach(ai => {
                    if (ai.name && !activeIngredientsList.includes(ai.name)) {
                        activeIngredientsList.push(ai.name);
                    }
                });
            }
        });

        // Check for restricted use products
        const hasRestrictedUse = ingredientData.some(ing => ing.isRestrictedUse);

        // Check required certifications
        const requiredCerts = new Set();
        ingredientData.forEach(ing => {
            if (ing.requiredCertifications) {
                ing.requiredCertifications.forEach(cert => requiredCerts.add(cert));
            }
        });

        // Build analysis object
        const analysis = {
            lastAnalyzedAt: new Date(),
            modesOfAction: modesOfAction,
            warnings: [],
            compatibility: 'Analysis based on product labels. Always refer to product labels for tank mix compatibility.',
            restrictions: hasRestrictedUse ? 'This mix contains Restricted Use Pesticides (RUP). Applicator certification required.' : 'No restricted use products in this mix.',
            ppeRequired: 'Refer to individual product labels for PPE requirements. Use the most restrictive PPE when tank mixing.',
            fullAnalysis: JSON.stringify({
                ingredients: ingredientData,
                activeIngredients: activeIngredientsList,
                requiredCertifications: Array.from(requiredCerts),
                hasRestrictedUse,
                analyzedAt: new Date().toISOString()
            }, null, 2)
        };

        if (hasRestrictedUse) {
            analysis.warnings.push('Contains Restricted Use Pesticide(s) - Applicator license required');
        }

        if (requiredCerts.has('dicamba_training')) {
            analysis.warnings.push('Contains Dicamba product - Annual training certification required');
        }

        if (requiredCerts.has('paraquat_training')) {
            analysis.warnings.push('Contains Paraquat - EPA Paraquat training certification required');
        }

        // Save analysis to mix
        mix.aiAnalysis = analysis;
        await mix.save();

        res.json({
            message: 'Analysis complete',
            analysis,
            ingredientDetails: ingredientData
        });
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get featured mixes
app.get('/api/mixes-featured', async (req, res) => {
    try {
        const featured = await ChemicalMix.find({
            status: 'published',
            isPublic: true,
            isFeatured: true
        })
            .sort({ averageRating: -1 })
            .limit(6)
            .populate('ingredients.chemicalId', 'productName category')
            .lean();

        res.json(featured);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Get top mixes by crop
app.get('/api/mixes-by-crop/:crop', async (req, res) => {
    try {
        const { timing } = req.query;
        const query = {
            status: 'published',
            isPublic: true,
            crop: req.params.crop.toLowerCase()
        };

        if (timing) query.timing = timing;

        const mixes = await ChemicalMix.find(query)
            .sort({ averageRating: -1, totalOrders: -1 })
            .limit(20)
            .populate('ingredients.chemicalId', 'productName category')
            .lean();

        res.json(mixes);
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// Admin: Feature/unfeature a mix
app.put('/api/admin/mixes/:id/feature', authMiddleware, adminMiddleware, async (req, res) => {
    try {
        const { isFeatured } = req.body;

        const mix = await ChemicalMix.findByIdAndUpdate(
            req.params.id,
            { isFeatured: !!isFeatured },
            { new: true }
        );

        if (!mix) {
            return res.status(404).json({ error: 'Mix not found' });
        }

        res.json(mix);
    } catch (error) {
        res.status(400).json({ error: error.message });
    }
});

// Get available crops and timings for filtering
app.get('/api/mixes-filters', async (req, res) => {
    try {
        const [crops, tags] = await Promise.all([
            ChemicalMix.distinct('crop', { status: 'published', isPublic: true }),
            ChemicalMix.distinct('tags', { status: 'published', isPublic: true })
        ]);

        res.json({
            crops: crops.sort(),
            timings: [
                { value: 'burndown', label: 'Burndown', description: 'Pre-plant weed control' },
                { value: 'pre-emerge', label: 'Pre-Emerge', description: 'After planting, before crop emerges' },
                { value: 'early-post', label: 'Early Post', description: 'V1-V3 corn / VC-V2 beans' },
                { value: 'post-emerge', label: 'Post-Emerge', description: 'General post-emergence' },
                { value: 'v4-v6', label: 'V4-V6 Window', description: 'Mid-season corn window' },
                { value: 'v6-plus', label: 'V6+ / Late Post', description: 'Late post applications' },
                { value: 'r1-r3', label: 'R1-R3 (Beans)', description: 'Reproductive stage soybeans' },
                { value: 'layby', label: 'Layby', description: 'Last app before canopy closes' },
                { value: 'tassel', label: 'Tassel', description: 'At or around tasseling' },
                { value: 'harvest-aid', label: 'Harvest Aid', description: 'Pre-harvest desiccant' },
                { value: 'fall-application', label: 'Fall Application', description: 'Post-harvest' },
                { value: 'cover-crop', label: 'Cover Crop', description: 'Cover crop termination' },
                { value: 'other', label: 'Other', description: 'Other timing' }
            ],
            tags: tags.sort(),
            defaultCrops: ['corn', 'soybeans', 'wheat', 'sorghum', 'cotton', 'sunflowers', 'dry-beans', 'sugar-beets']
        });
    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

// ============ START SERVER ============

// Migration: Fix customers without representative ObjectId
async function migrateCustomerRepresentatives() {
    const repEmails = {
        kyle: 'office@togoag.com',
        ty: 'tymollohan77@gmail.com',
        chad: 'ckbamford@yahoo.com',
        seth: 'seth@acreprofit.com'
    };

    // Find all customers without representative but with representativeId
    const customersToUpdate = await User.find({
        role: 'customer',
        representative: { $exists: false },
        representativeId: { $exists: true, $ne: null }
    });

    if (customersToUpdate.length === 0) {
        console.log('Customer representative migration: No customers need updating');
        return;
    }

    let updated = 0;
    for (const customer of customersToUpdate) {
        const repEmail = repEmails[customer.representativeId];
        if (repEmail) {
            const distributor = await User.findOne({ email: repEmail });
            if (distributor) {
                customer.representative = distributor._id;
                await customer.save();
                updated++;
            }
        }
    }
    console.log(`Customer representative migration: Updated ${updated} of ${customersToUpdate.length} customers`);
}

connectDB().then(async () => {
    // Run migrations
    await migrateCustomerRepresentatives();

    // Fix Shuttle/Tote unitsPerPack: 250 → 265
    try {
        const fixed = await Chemical.updateMany(
            { packSize: { $in: ['Shuttle', 'Tote'] }, unit: 'gal', unitsPerPack: 250 },
            { $set: { unitsPerPack: 265, updatedAt: new Date() } }
        );
        if (fixed.modifiedCount > 0) {
            console.log(`Fixed ${fixed.modifiedCount} Shuttle/Tote products: unitsPerPack 250 → 265`);
        }
    } catch (e) { console.error('Shuttle fix error:', e.message); }

    // Set label and SDS links for all products
    try {
        const labelData = [
            { name: /meso 4sc/i, epa: '101458-3',
              labelUrl: 'https://www3.epa.gov/pesticides/chem_search/ppls/101458-00003-20230608.pdf',
              sdsUrl: 'https://cropprotectdirect.com/products/meso-4sc/' },
            { name: /xsate.*glyphosate/i, epa: '88343-5',
              labelUrl: 'https://s3-us-west-1.amazonaws.com/agrian-cg-fs1-production/pdfs/XSATE_GLYPHOSATE_53.8_Label.pdf',
              sdsUrl: 'https://s3-us-west-1.amazonaws.com/agrian-cg-fs1-production/pdfs/XSATE_GLYPHOSATE_53.8_MSDS.pdf' },
            { name: /dicamba 49/i, epa: '85678-46',
              labelUrl: 'https://www.redeagleinternational.com/wp-content/uploads/2018/10/Dicamba-48.6-SL-EM-30Oct18.pdf',
              sdsUrl: 'https://www.redeagleinternational.com/wp-content/uploads/2018/12/Dicamba_49.8_SL-SDS-20Nov18.pdf' },
            { name: /flumioxazin/i, epa: '85678-34',
              labelUrl: 'https://s3-us-west-1.amazonaws.com/agrian-cg-fs1-production/pdfs/Flumioxazin_51_WDG_Label.pdf',
              sdsUrl: 'https://assets.greenbook.net/18-40-26-28-05-2019-Ms_384_RedEagle_Flumioxazin_51__WDG.pdf' },
            { name: /defy lv/i, epa: '66222-220',
              labelUrl: 'https://s3-us-west-1.amazonaws.com/agrian-cg-fs1-production/pdfs/Defy_LV-6_Label1g.pdf',
              sdsUrl: 'https://www.adama.com/us/en/products/herbicide/defy-lv-6' },
            { name: /sulfentrazone/i, epa: '85678-59',
              labelUrl: 'https://www.redeagleinternational.com/wp-content/uploads/2018/10/Sulfentrazone-39.6-SC-EM15Aug18.pdf',
              sdsUrl: 'https://www.redeagleinternational.com/wp-content/uploads/2021/04/SDS_Sulfentrazone_39.6_SC.pdf' },
            { name: /atrazine 4l/i, epa: '35915-4',
              labelUrl: 'https://www.sipcam.com/downloads/10890/2648/ATRIZINE_4L_bilingual.pdf',
              sdsUrl: 'https://www.sipcam.com/us/en/agriculture/agrochemicals/atrazine-4l' },
            { name: /rancor/i, epa: '91234-73',
              labelUrl: 'https://atticusllc.com/wp-content/uploads/2020/08/Rancor-4-F-Specimen.pdf',
              sdsUrl: 'https://atticusllc.com/wp-content/uploads/2020/08/Rancor-4-F-SDS-v1.1.pdf' },
            { name: /hydrovant/i, epa: '',
              labelUrl: 'https://hydrovant.com/wp-content/uploads/sites/2/2021/08/Hydrovant-fA-English-Specimen-Label-082021.pdf',
              sdsUrl: 'https://hydrovant.com/wp-content/uploads/sites/2/2021/08/HYDROVANT-fA-SDS-ENGLISH-082021.pdf' },
            { name: /dicamba.*tigris/i, epa: '92647-11',
              labelUrl: 'https://assets.greenbook.net/23-09-54-31-05-2024-Tigris_Dicamba_DMA_-_label.pdf',
              sdsUrl: 'https://tigrisag.com/wp-content/uploads/2022/08/TIGRIS0519_SDS_DicambaDMA_v0r1.pdf' },
            { name: /lv6 de-ester/i, epa: '19713-655',
              labelUrl: 'https://s3-us-west-1.amazonaws.com/agrian-cg-fs1-production/pdfs/Drexel_De-EsterTM_LV6_Label.pdf',
              sdsUrl: 'https://www.drexchem.com/products/de-ester-lv6/' },
            { name: /anthem nxt/i, epa: '279-9674',
              labelUrl: 'https://ag.fmc.com/us/en/herbicides/anthem-nxt-herbicide',
              sdsUrl: 'https://ag.fmc.com/us/en/herbicides/anthem-nxt-herbicide' },
            { name: /mivum/i, epa: '83529-89',
              labelUrl: 'https://www.shardausa.com/product/mivum',
              sdsUrl: 'https://www.shardausa.com/product/mivum' },
        ];

        let labelCount = 0;
        for (const ld of labelData) {
            if (!ld.labelUrl && !ld.sdsUrl && !ld.epa) continue;
            const chems = await Chemical.find({ productName: ld.name });
            for (const chem of chems) {
                let changed = false;
                if (ld.labelUrl && !chem.labelUrl) { chem.labelUrl = ld.labelUrl; changed = true; }
                if (ld.sdsUrl && !chem.sdsUrl) { chem.sdsUrl = ld.sdsUrl; changed = true; }
                if (ld.epa && !chem.epaRegistrationNumber) { chem.epaRegistrationNumber = ld.epa; changed = true; }
                if (changed) { await chem.save(); labelCount++; }
            }
        }
        if (labelCount > 0) console.log(`Set label/SDS links on ${labelCount} products`);
    } catch (e) { console.error('Label link error:', e.message); }

    // Rename products to match actual label names
    try {
        const renames = [
            { old: 'Dicamba DMA', new: 'Dicamba 49.8% SL', manufacturer: 'Red Eagle Agricultural Chemicals' },
            { old: 'CPD Mesotrione', new: 'Meso 4SC', manufacturer: 'JABCO LLC (Crop Protect Direct)' },
            { old: '2,4-D LV6', new: 'Defy LV-6', manufacturer: 'ADAMA Essentials' },
            { old: 'Flumioxazin 51%', new: 'Flumioxazin 51% WDG', manufacturer: 'Red Eagle Agricultural Chemicals' },
            { old: 'Sulfentrazone 4SC', new: 'Sulfentrazone 39.6% SC', manufacturer: '' },
            { old: 'Sulfentrazone', new: 'Sulfentrazone 39.6% SC', manufacturer: '' },
            { old: 'Hydrovant', new: 'Hydrovant fA', manufacturer: 'Corbet Scientific, LLC' },
        ];

        for (const r of renames) {
            const updated = await Chemical.updateMany(
                { productName: r.old },
                { $set: { productName: r.new, ...(r.manufacturer ? { manufacturer: r.manufacturer } : {}), updatedAt: new Date() } }
            );
            if (updated.modifiedCount > 0) {
                console.log(`Renamed "${r.old}" → "${r.new}" (${updated.modifiedCount} records)`);
                // Also update inventory records
                await Inventory.updateMany({ productName: r.old }, { $set: { productName: r.new, updatedAt: new Date() } });
                await InventoryBatch.updateMany({ productName: r.old }, { $set: { productName: r.new } });
            }
        }
    } catch (e) { console.error('Product rename error:', e.message); }

    // Ensure Flumioxazin 51% WDG has inventory (from JABCO-SO2129: 1440 lb)
    try {
        const flumi = await Chemical.findOne({ productName: /flumioxazin/i });
        if (flumi) {
            const inv = await Inventory.findOne({ chemicalId: flumi._id, location: 'main' });
            if (!inv) {
                await receiveInventory({
                    chemicalId: flumi._id,
                    productName: flumi.productName,
                    packSize: flumi.packSize,
                    unit: flumi.unit || 'lb',
                    quantity: 1440,
                    unitCost: 14.00,
                    location: 'main',
                    poNumber: 'JABCO-SO2129',
                    lotNumber: 'jabco-so2129-flumi',
                    supplierName: 'JABCO',
                    userId: null
                });
                console.log('Created Flumioxazin 51% inventory: 1,440 lb @ $14.00/lb');
            }
            // Ensure it's available for order
            if (!flumi.availableForOrder) {
                flumi.availableForOrder = true;
                flumi.isActive = true;
                await flumi.save();
            }
        }
    } catch (e) { console.error('Flumioxazin inventory fix error:', e.message); }

    // Paraquat RUP flag migration — original seed used isRUP (not a schema field)
    // so Mongoose dropped it silently. Production Paraquat docs had no
    // isRestrictedUse flag and no requiredCertifications, meaning the RUP
    // compliance check never fired on them. Backfill any existing Paraquat
    // records and verify the flag is set so I5 auto-creation catches them.
    try {
        const paraquatResult = await Chemical.updateMany(
            {
                productName: /paraquat/i,
                $or: [
                    { isRestrictedUse: { $ne: true } },
                    { requiredCertifications: { $size: 0 } },
                    { requiredCertifications: { $exists: false } }
                ]
            },
            {
                $set: {
                    isRestrictedUse: true,
                    requiredCertifications: ['private_applicator', 'paraquat_training']
                }
            }
        );
        if (paraquatResult.modifiedCount > 0) {
            console.log(`Paraquat RUP flag migration: fixed ${paraquatResult.modifiedCount} record(s)`);
        } else {
            console.log(`Paraquat RUP flag migration: matched ${paraquatResult.matchedCount}, modified 0 (nothing to fix)`);
        }
    } catch (e) { console.error('Paraquat RUP flag migration error:', e.message); }

    // Add Rancor 4F (Metribuzin 4F) - JABCO Invoice 1622, SO# 2131: 180 gal @ $45.50
    try {
        let rancor = await Chemical.findOne({ productName: /rancor/i });
        if (!rancor) {
            rancor = await Chemical.create({
                productName: 'Rancor 4F',
                packSize: '2x2.5 gal',
                unit: 'gal',
                unitsPerPack: 5,
                costPrice: 45.50,
                adminMarginDollars: 0,
                adminPrice: 45.50,
                marginDollars: 0,
                sellPrice: 45.50,
                category: 'herbicide',
                sourceSupplier: 'JABCO',
                manufacturer: 'Crop Protect Direct',
                signalWord: 'CAUTION',
                notes: 'Metribuzin 4F herbicide',
                activeIngredients: [{ name: 'Metribuzin', percentage: 39.6 }],
                isActive: true,
                availableForOrder: true
            });
            console.log('Created Rancor 4F product');
        }

        const rancorInv = await Inventory.findOne({ chemicalId: rancor._id, location: 'main' });
        if (!rancorInv) {
            await receiveInventory({
                chemicalId: rancor._id,
                productName: 'Rancor 4F',
                packSize: '2x2.5 gal',
                unit: 'gal',
                quantity: 180,
                unitCost: 45.50,
                location: 'main',
                poNumber: 'JABCO-SO2131',
                lotNumber: 'jabco-so2131-rancor',
                supplierName: 'JABCO',
                userId: null
            });
            console.log('Added Rancor 4F inventory: 180 gal @ $45.50/gal ($8,190)');
        }
    } catch (e) { console.error('Rancor 4F setup error:', e.message); }

    // Rename CPD → JABCO in all existing records
    try {
        const chemFixed = await Chemical.updateMany(
            { sourceSupplier: { $in: ['CPD', 'Crop Protect Direct'] } },
            { $set: { sourceSupplier: 'JABCO' } }
        );
        if (chemFixed.modifiedCount > 0) console.log(`Renamed ${chemFixed.modifiedCount} products: CPD → JABCO`);
    } catch (e) { console.error('CPD rename error:', e.message); }

    // CLEAN LEDGER: Wipe old confusing entries and create simple loan entries
    // Kyle loaned AP $167,987 to buy JABCO + Hydrovant inventory
    // Ty loaned AP $146,445 to buy Sims inventory
    // AP owns all inventory. AP pays them back as customers pay.
    try {
        const kyle = await User.findOne({ email: 'office@togoag.com' });
        const ty = await User.findOne({ email: 'tymollohan77@gmail.com' });

        if (kyle && ty) {
            // Check if clean ledger already set up (v7 - loans only, no transfer entries)
            // Wipe if v5 transfer entries exist (force clean rebuild)
            const hasOldTransferEntries = await LedgerEntry.findOne({ description: { $regex: /^\(v5\) Transfer/ } });
            const cleanV7Marker = await LedgerEntry.findOne({ description: '(v7) Ledger initialized - loans only' });
            if (!cleanV7Marker || hasOldTransferEntries) {
                // Wipe all old seed ledger entries
                await LedgerEntry.deleteMany({});
                console.log('Cleared old ledger entries for v5 product-line rebuild');

                // Kyle's loans - ONE LINE PER PRODUCT - total $167,987
                const kyleProducts = [
                    { product: 'XSATE Glyphosate 53.8%', qty: 4240, unit: 'gal', cost: 13.25, amount: 56180.00, po: 'JABCO-2119' },
                    { product: 'Meso 4SC', qty: 720, unit: 'gal', cost: 45.75, amount: 32940.00, po: 'JABCO SO# 2129' },
                    { product: 'Flumioxazin 51% WDG', qty: 1440, unit: 'lb', cost: 14.00, amount: 20160.00, po: 'JABCO SO# 2129' },
                    { product: 'Sulfentrazone 39.6% SC', qty: 180, unit: 'gal', cost: 71.50, amount: 12870.00, po: 'JABCO SO# 2129' },
                    { product: 'Dicamba 49.8% SL', qty: 180, unit: 'gal', cost: 30.25, amount: 5445.00, po: 'JABCO SO# 2129' },
                    { product: 'Defy LV-6', qty: 180, unit: 'gal', cost: 28.90, amount: 5202.00, po: 'JABCO SO# 2129' },
                    { product: 'Rancor 4F', qty: 180, unit: 'gal', cost: 45.50, amount: 8190.00, po: 'JABCO SO# 2131' },
                    { product: 'Hydrovant fA', qty: 360, unit: 'gal', cost: 75.00, amount: 27000.00, po: 'Direct purchase' }
                ];

                for (const p of kyleProducts) {
                    await createLedgerEntry({
                        representativeId: kyle._id,
                        description: `(v5) ${p.product} - ${p.qty.toLocaleString()} ${p.unit}`,
                        amount: p.amount,
                        type: 'credit',
                        category: 'supplier_payment',
                        referenceType: 'Manual',
                        notes: `${p.po} | ${p.qty.toLocaleString()} ${p.unit} @ $${p.cost.toFixed(2)}/${p.unit} | Kyle funded`
                    });
                }

                // Ty's loans - ONE LINE PER PRODUCT - total $146,445
                const tyProducts = [
                    { product: 'Atrazine 4L', qty: 4240, unit: 'gal', cost: 12.50, amount: 53000.00, po: 'Sims #103849' },
                    { product: 'Dicamba DMA (Tigris)', qty: 1060, unit: 'gal', cost: 25.50, amount: 27030.00, po: 'Sims #103850' },
                    { product: 'LV6 De-Ester (Drexel)', qty: 1060, unit: 'gal', cost: 22.75, amount: 24115.00, po: 'Sims #103850' },
                    { product: 'Anthem NXT', qty: 90, unit: 'gal', cost: 430.00, amount: 38700.00, po: 'Sims #103850' },
                    { product: 'Mivum', qty: 1600, unit: 'oz', cost: 2.25, amount: 3600.00, po: 'Sims #103850' }
                ];

                for (const p of tyProducts) {
                    await createLedgerEntry({
                        representativeId: ty._id,
                        description: `(v5) ${p.product} - ${p.qty.toLocaleString()} ${p.unit}`,
                        amount: p.amount,
                        type: 'credit',
                        category: 'supplier_payment',
                        referenceType: 'Manual',
                        notes: `${p.po} | ${p.qty.toLocaleString()} ${p.unit} @ $${p.cost.toFixed(2)}/${p.unit} | Ty funded`
                    });
                }

                // Marker entry to prevent re-seed
                await createLedgerEntry({
                    representativeId: kyle._id,
                    description: '(v7) Ledger initialized - loans only',
                    amount: 0,
                    type: 'debit',
                    category: 'adjustment',
                    referenceType: 'Manual',
                    notes: 'System marker - safe to ignore. Created when ledger was cleaned and initialized with loan entries only.'
                });

                // Mark PO payment status - who paid which supplier invoice
                const jabcoKyle = ['JABCO-2119', 'JABCO-SO2129', 'JABCO-SO2131'];
                const simsTy = ['SIMS-103849', 'SIMS-103850'];

                for (const poNum of jabcoKyle) {
                    await PurchaseOrder.updateMany(
                        { poNumber: poNum },
                        { $set: { paidBy: kyle._id, paymentStatus: 'paid', paidDate: new Date('2026-03-30'), paymentMethod: 'check' } }
                    );
                }
                for (const poNum of simsTy) {
                    await PurchaseOrder.updateMany(
                        { poNumber: poNum },
                        { $set: { paidBy: ty._id, paymentStatus: 'paid', paidDate: new Date('2026-03-30'), paymentMethod: 'check' } }
                    );
                }
                console.log('PO payment status updated: JABCO=Kyle, Sims=Ty');

                console.log(`Clean v5 ledger: Kyle ${kyleProducts.length} product lines ($167,987), Ty ${tyProducts.length} product lines ($146,445) - Total AP debt: $314,432`);

                // NOTE: Inventory transfers between Kyle and Ty (Rancor/Flumi/Meso/Sulf/Hydrovant
                // to Ty, Atrazine to Kyle) are tracked in Inventory records, NOT the ledger.
                // AP's loan debt stays at $314,432 until AP writes checks to pay them back.
                // Transfers create debts BETWEEN Kyle and Ty (not with AP) - handled separately.
            }
        }

        // Clean up any stale JABCO vendor entries from previous version
        const jabcoVendor = await User.findOne({ email: 'vendor-jabco@acreprofit.com' });
        if (jabcoVendor) {
            await LedgerEntry.deleteMany({ representativeId: jabcoVendor._id });
        }
    } catch (e) { console.error('Clean ledger setup error:', e.message); }

    // Correct inventory quantities to match physical count
    // Kyle has: Meso 180, XSATE 4240, Dicamba 180, Defy LV-6 180, Hydrovant 180, Flumi 720
    // Ty has: Rancor 180, Meso 360, Flumi 720, Sulfentrazone 180, Hydrovant 180
    // Plus Ty's Sims: Atrazine, Dicamba Tigris, LV6 Drexel, Anthem NXT, Mivum
    try {
        const kyle = await User.findOne({ email: 'office@togoag.com' });
        const ty = await User.findOne({ email: 'tymollohan77@gmail.com' });
        if (kyle && ty) {
            // Kyle's JABCO inventory - correct quantities
            // Kyle's inventory (JABCO products + 6 totes Atrazine from Sims)
            const kyleProducts = [
                { name: /meso 4sc/i, qty: 360, owner: kyle._id },
                { name: /xsate/i, qty: 4240, owner: kyle._id },
                { name: /dicamba 49/i, qty: 180, owner: kyle._id },
                { name: /defy lv/i, qty: 180, owner: kyle._id },
                { name: /hydrovant/i, qty: 180, owner: kyle._id },
                { name: /flumioxazin/i, qty: 720, owner: kyle._id },
                { name: /atrazine 4l/i, qty: 1590, owner: kyle._id },
            ];
            // Ty's JABCO products (transferred from Kyle)
            const tyJabcoProducts = [
                { name: /rancor/i, qty: 180, owner: ty._id },
                { name: /meso 4sc/i, qty: 360, owner: ty._id },
                { name: /flumioxazin/i, qty: 720, owner: ty._id },
                { name: /sulfentrazone/i, qty: 180, owner: ty._id },
                { name: /hydrovant/i, qty: 180, owner: ty._id },
            ];
            // Ty's Sims products (Ty paid for all of these)
            const tySimsProducts = [
                { name: /atrazine 4l/i, qty: 2650, owner: ty._id },
                { name: /dicamba.*tigris/i, qty: 1060, owner: ty._id },
                { name: /lv6 de-ester/i, qty: 1060, owner: ty._id },
                { name: /anthem nxt/i, qty: 90, owner: ty._id },
                { name: /mivum/i, qty: 1600, owner: ty._id },
            ];

            // Set Kyle's quantities
            for (const p of kyleProducts) {
                const chem = await Chemical.findOne({ productName: p.name });
                if (chem) {
                    const inv = await Inventory.findOne({ chemicalId: chem._id, location: 'main' });
                    if (inv) {
                        inv.quantityOnHand = p.qty;
                        inv.quantityAvailable = p.qty - inv.quantityReserved;
                        inv.distributorId = p.owner;
                        inv.updatedAt = new Date();
                        await inv.save();
                    }
                }
            }

            // Create separate inventory records for Ty's JABCO products
            for (const p of tyJabcoProducts) {
                const chem = await Chemical.findOne({ productName: p.name });
                if (chem) {
                    let inv = await Inventory.findOne({ chemicalId: chem._id, location: 'ty' });
                    if (!inv) {
                        inv = new Inventory({
                            chemicalId: chem._id,
                            productName: chem.productName,
                            packSize: chem.packSize,
                            unit: chem.unit,
                            location: 'ty',
                            quantityOnHand: p.qty,
                            quantityReserved: 0,
                            quantityAvailable: p.qty,
                            distributorId: p.owner,
                            averageCost: chem.costPrice,
                            lastCost: chem.costPrice
                        });
                        await inv.save();
                    } else {
                        inv.quantityOnHand = p.qty;
                        inv.quantityAvailable = p.qty - inv.quantityReserved;
                        inv.distributorId = p.owner;
                        inv.updatedAt = new Date();
                        await inv.save();
                    }
                }
            }

            // Set Ty's Sims inventory
            for (const p of tySimsProducts) {
                const chem = await Chemical.findOne({ productName: p.name });
                if (chem) {
                    let inv = await Inventory.findOne({ chemicalId: chem._id, location: 'ty' });
                    if (!inv) {
                        // Check if there's a 'main' record and reassign it
                        inv = await Inventory.findOne({ chemicalId: chem._id, location: 'main' });
                        if (inv) {
                            inv.location = 'ty';
                            inv.quantityOnHand = p.qty;
                            inv.quantityAvailable = p.qty - inv.quantityReserved;
                            inv.distributorId = p.owner;
                            inv.updatedAt = new Date();
                            await inv.save();
                        } else {
                            inv = new Inventory({
                                chemicalId: chem._id,
                                productName: chem.productName,
                                packSize: chem.packSize,
                                unit: chem.unit,
                                location: 'ty',
                                quantityOnHand: p.qty,
                                quantityReserved: 0,
                                quantityAvailable: p.qty,
                                distributorId: p.owner,
                                averageCost: chem.costPrice,
                                lastCost: chem.costPrice
                            });
                            await inv.save();
                        }
                    } else {
                        inv.quantityOnHand = p.qty;
                        inv.quantityAvailable = p.qty - inv.quantityReserved;
                        inv.distributorId = p.owner;
                        inv.updatedAt = new Date();
                        await inv.save();
                    }
                }
            }
            console.log('Inventory quantities corrected to match physical count');
        }
    } catch (e) { console.error('Inventory correction error:', e.message); }

    // Assign inventory ownership: JABCO products → Kyle, Sims products → Ty
    try {
        const kyle = await User.findOne({ email: 'office@togoag.com' });
        const ty = await User.findOne({ email: 'tymollohan77@gmail.com' });

        if (kyle && ty) {
            // JABCO products belong to Kyle
            const jabcoChemicals = await Chemical.find({
                sourceSupplier: { $in: ['JABCO', 'Jabco', 'CPD', 'Crop Protect Direct'] }
            });
            for (const chem of jabcoChemicals) {
                await Inventory.updateMany(
                    { chemicalId: chem._id, distributorId: { $exists: false } },
                    { $set: { distributorId: kyle._id, updatedAt: new Date() } }
                );
                await Inventory.updateMany(
                    { chemicalId: chem._id, distributorId: null },
                    { $set: { distributorId: kyle._id, updatedAt: new Date() } }
                );
            }

            // Sims products belong to Ty
            const simsChemicals = await Chemical.find({
                sourceSupplier: { $in: ['Sims Fertilizer & Chemical', 'Sims', 'sims'] }
            });
            for (const chem of simsChemicals) {
                await Inventory.updateMany(
                    { chemicalId: chem._id, distributorId: { $exists: false } },
                    { $set: { distributorId: ty._id, updatedAt: new Date() } }
                );
                await Inventory.updateMany(
                    { chemicalId: chem._id, distributorId: null },
                    { $set: { distributorId: ty._id, updatedAt: new Date() } }
                );
            }

            // Hydrovant fA → Kyle (direct purchase)
            const hydrovant = await Chemical.findOne({ productName: /hydrovant/i });
            if (hydrovant) {
                await Inventory.updateMany(
                    { chemicalId: hydrovant._id, distributorId: null },
                    { $set: { distributorId: kyle._id, updatedAt: new Date() } }
                );
            }

            console.log('Inventory ownership assigned: JABCO/CPD → Kyle, Sims → Ty');
        }
    } catch (e) { console.error('Inventory ownership assignment error:', e.message); }

    app.listen(PORT, () => {
        console.log(`Acre Profit API running on port ${PORT}`);

        // Initialize Graph client if configured
        if (process.env.MICROSOFT_CLIENT_ID) {
            initGraphClient();
        }

        // Set up scheduled price sync if cron is available
        if (cron && process.env.MICROSOFT_CLIENT_ID) {
            const cronSchedule = process.env.PRICE_SYNC_CRON || '0 6 */3 * *';
            cron.schedule(cronSchedule, async () => {
                console.log('Running scheduled price sync...');
                try {
                    const result = await syncFromSharePoint(null);
                    console.log(`Scheduled sync completed: ${result.productsUpdated} updated, ${result.productsAdded} added`);
                } catch (error) {
                    console.error('Scheduled sync failed:', error.message);
                }
            });
            console.log(`Price sync scheduled: ${cronSchedule}`);
        }
    });
});
