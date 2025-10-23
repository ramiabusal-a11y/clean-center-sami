// FIX: Cannot find name 'React'. Import React and ReactDOM.
import * as React from 'react';
import ReactDOM from 'react-dom/client';

const { useState, useEffect, createContext, useContext, useCallback, StrictMode, useRef } = React;
// External Libraries (available globally from index.html)
declare const supabase: any;
declare const Chart: any;
declare const XLSX: any;

// --- Helper Functions & Types ---
interface Settings {
    supabaseUrl: string;
    supabaseAnonKey: string;
    cloudinaryCloudName: string;
    cloudinaryUploadPreset: string;
    openrouterApiKey: string;
    openrouterModel: string;
    storeName: string;
    storeProfileImageUrl: string;
    adMediaUrl: string;
    adMediaType: 'image' | 'video';
    adVideoAutoplay: boolean;
    adVideoLoop: boolean;
    adVideoMuted: boolean;
    whatsappNumber: string;
    whatsappMessage: string;
}
interface CartItem {
    id: string; // Unique ID for cart item, e.g., product.id + JSON.stringify(selectedVariants)
    product: any;
    quantity: number;
    selectedVariants: { [key: string]: string };
}
interface AppContextType {
    lang: string;
    changeLang: (lang: string) => void;
    theme: string;
    changeTheme: (theme: string) => void;
    settings: Settings;
    updateSettings: (newSettings: Partial<Settings>) => void;
    t: (key: keyof typeof translations['ar']) => string;
    dir: 'rtl' | 'ltr';
    user: any;
    setUser: (user: any) => void;
    supabaseClient: any;
    viewMode: 'storefront' | 'dashboard';
    setViewMode: (mode: 'storefront' | 'dashboard') => void;
    cart: CartItem[];
    addToCart: (product: any, quantity: number, selectedVariants: { [key: string]: string }) => void;
    removeFromCart: (cartItemId: string) => void;
    updateCartQuantity: (cartItemId: string, newQuantity: number) => void;
}

// --- Constants ---
const DB_NAME = 'EStoreDB';
const STORE_NAME = 'settings';
const CART_STORE_NAME = 'cart';

const LANGUAGES = {
    ar: { name: '🇸🇦 العربية', dir: 'rtl' },
    en: { name: '🇬🇧 English', dir: 'ltr' },
    he: { name: '🇮🇱 עברית', dir: 'rtl' },
};

const THEMES = {
    'dark-blue': { nameKey: 'themeDarkBlue', values: { h: 207, s: 90, l: 58, bg_h: 222, bg_s: 47, bg_l: 11 } },
    'light-blue': { nameKey: 'themeLightBlue', values: { h: 195, s: 86, l: 65, bg_h: 210, bg_s: 36, bg_l: 96 } },
    'lemon-yellow': { nameKey: 'themeLemonYellow', values: { h: 53, s: 98, l: 62, bg_h: 48, bg_s: 20, bg_l: 15 } },
    'apple-green': { nameKey: 'themeAppleGreen', values: { h: 145, s: 58, l: 52, bg_h: 150, bg_s: 15, bg_l: 10 } },
    'golden-black': { nameKey: 'themeGoldenBlack', values: { h: 45, s: 86, l: 62, bg_h: 0, bg_s: 0, bg_l: 8 } },
};

const translations = {
    ar: {
        appTitle: 'متجر إلكتروني متكامل',
        appDescription: 'مرحباً بك في لوحة التحكم. من هنا يمكنك إدارة كل شيء.',
        loading: 'جاري التحميل...',
        selectLanguage: 'اختر اللغة',
        selectTheme: 'اختر الثيم',
        themeDarkBlue: '🔵 أزرق غامق',
        themeLightBlue: '🔷 أزرق فاتح',
        themeLemonYellow: '🍋 أصفر ليموني',
        themeAppleGreen: '🍏 أخضر تفاحي',
        themeGoldenBlack: '🟡 ذهبي مع تسوّد',
        settings: 'الإعدادات',
        settingsTitle: 'إدارة إعدادات المتجر',
        settingsDescription: 'أدخل معلومات الاتصال بالخدمات الخارجية هنا. سيتم حفظ جميع الإعدادات تلقائيًا في متصفحك.',
        setupDescription: 'للبدء، الرجاء إدخال معلومات الاتصال بالخدمات المطلوبة. هذه المعلومات ضرورية لكي يعمل التطبيق.',
        supabaseSettings: 'Supabase',
        cloudinarySettings: 'Cloudinary',
        openrouterSettings: 'OpenRouter.ai (للذكاء الاصطناعي)',
        supabaseUrl: 'رابط المشروع (URL)',
        supabaseAnonKey: 'مفتاح Anon العام',
        cloudinaryCloudName: 'اسم السحابة (Cloud Name)',
        cloudinaryUploadPreset: 'إعداد الرفع المسبق (Upload Preset)',
        openrouterApiKey: 'مفتاح OpenRouter API',
        openrouterModel: 'نموذج الذكاء الاصطناعي (مثال: openai/gpt-3.5-turbo)',
        testConnection: 'اختبار الاتصال',
        testing: 'جاري الاختبار...',
        testSuccess: 'نجاح الاتصال!',
        testFailed: 'فشل الاتصال',
        saveSettings: 'حفظ الإعدادات',
        testAndContinue: 'اختبار ومتابعة',
        close: 'إغلاق',
        errorSupabaseClient: 'فشل إنشاء عميل Supabase. تحقق من الرابط والمفتاح.',
        errorSupabaseQuery: 'فشل الاستعلام من Supabase. تحقق من صلاحيات المفتاح.',
        errorCloudinaryUpload: 'فشل الرفع إلى Cloudinary. تحقق من اسم السحابة وإعداد الرفع.',
        errorOpenRouter: 'فشل الاتصال بـ OpenRouter. تحقق من المفتاح واسم النموذج.',
        loginTitle: 'تسجيل الدخول',
        loginDescription: 'استخدم بريدك الإلكتروني وكلمة المرور للوصول إلى لوحة التحكم.',
        email: 'البريد الإلكتروني',
        password: 'كلمة المرور',
        login: 'دخول',
        logout: 'تسجيل الخروج',
        loginFailed: 'فشل تسجيل الدخول. تحقق من بياناتك.',
        loginSuccess: 'تم تسجيل الدخول بنجاح!',
        dashboard: 'لوحة التحكم',
        products: 'المنتجات',
        categories: 'الأقسام',
        ads: 'المساحة الإعلانية',
        analytics: 'التحليلات والتقارير',
        storeIdentity: 'هوية المتجر',
        whatsapp: 'واتساب',
        manageCategories: 'إدارة الأقسام',
        addCategory: 'إضافة قسم جديد',
        editCategory: 'تعديل القسم',
        categoryName: 'اسم القسم',
        categoryImage: 'صورة القسم',
        manageProducts: 'إدارة المنتجات',
        addProduct: 'إضافة منتج جديد',
        editProduct: 'تعديل المنتج',
        productName: 'اسم المنتج',
        productPrice: 'السعر',
        productDescription: 'الوصف',
        productCategory: 'القسم',
        productImage: 'صورة المنتج',
        productVariants: 'خيارات المنتج (Variants)',
        addVariant: 'إضافة خيار',
        variantName: 'اسم الخيار (مثال: اللون)',
        variantValue: 'قيمة الخيار (مثال: أحمر)',
        generateDescription: 'توليد وصف بالذكاء الاصطناعي',
        generating: 'جاري التوليد...',
        save: 'حفظ',
        cancel: 'إلغاء',
        delete: 'حذف',
        edit: 'تعديل',
        areYouSureDelete: 'هل أنت متأكد أنك تريد الحذف؟ لا يمكن التراجع عن هذا الإجراء.',
        noCategoriesFound: 'لم يتم العثور على أقسام. أضف قسمًا أولاً.',
        noProductsFound: 'لم يتم العثور على منتجات.',
        selectCategory: 'اختر قسمًا',
        uploading: 'جاري الرفع...',
        image: 'صورة',
        name: 'الاسم',
        price: 'السعر',
        category: 'القسم',
        actions: 'الإجراءات',
        storefront: 'واجهة المتجر',
        previewStore: 'معاينة مباشرة',
        backToDashboard: 'العودة للوحة التحكم',
        allCategories: 'كل الأقسام',
        searchProducts: 'ابحث عن منتجات...',
        productDetails: 'تفاصيل المنتج',
        addToCart: 'أضف للسلة',
        storeName: 'اسم المتجر',
        storeProfileImage: 'صورة بروفايل المتجر',
        adMediaUrl: 'رابط الصورة/الفيديو الإعلاني',
        adMediaType: 'نوع الإعلان',
        imageType: 'صورة',
        videoType: 'فيديو',
        videoAutoplay: 'تشغيل تلقائي',
        videoLoop: 'تكرار',
        videoMuted: 'صامت',
        identityAndAds: 'الهوية والإعلانات',
        shoppingCart: 'سلة التسوق',
        emptyCart: 'سلة التسوق فارغة.',
        quantity: 'الكمية',
        total: 'الإجمالي',
        orderViaWhatsApp: 'اطلب عبر واتساب',
        whatsappNumber: 'رقم واتساب (مع رمز الدولة)',
        whatsappMessage: 'رسالة الطلب الافتراضية',
        itemAddedToCart: 'تمت إضافة المنتج إلى السلة!',
        selectOptions: 'الرجاء تحديد الخيارات',
        orderSummary: 'ملخص الطلب',
        orderMessageIntro: 'مرحبًا، أود طلب المنتجات التالية من متجر',
        reports: 'التقارير',
        dataManagement: 'إدارة البيانات',
        exportToExcel: 'تصدير إلى Excel',
        backupData: 'نسخ احتياطي (JSON)',
        restoreData: 'استعادة (JSON)',
        printReport: 'طباعة التقرير',
        restoreWarning: 'تحذير: هذه العملية ستحذف جميع المنتجات والأقسام الحالية وتستبدلها بالبيانات من الملف. هل أنت متأكد؟',
        restoreSuccess: 'تمت استعادة البيانات بنجاح.',
        restoreFailed: 'فشلت عملية الاستعادة.',
        salesOverTime: 'المبيعات عبر الزمن (بيانات وهمية)',
        topProducts: 'أفضل المنتجات مبيعًا (بيانات وهمية)',
        sales: 'مبيعات',
        setupLaterNote: 'يمكنك تغيير هذه الإعدادات وغيرها لاحقًا من لوحة التحكم.',
    },
    en: {
        appTitle: 'Integrated E-commerce Store',
        appDescription: 'Welcome to the dashboard. You can manage everything from here.',
        loading: 'Loading...',
        selectLanguage: 'Select Language',
        selectTheme: 'Select Theme',
        themeDarkBlue: '🔵 Dark Blue',
        themeLightBlue: '🔷 Light Blue',
        themeLemonYellow: '🍋 Lemon Yellow',
        themeAppleGreen: '🍏 Apple Green',
        themeGoldenBlack: '🟡 Golden Black',
        settings: 'Settings',
        settingsTitle: 'Manage Store Settings',
        settingsDescription: 'Enter your external service credentials here. All settings are saved automatically in your browser.',
        setupDescription: 'To get started, please enter the required service credentials. This is required for the application to function.',
        supabaseSettings: 'Supabase',
        cloudinarySettings: 'Cloudinary',
        openrouterSettings: 'OpenRouter.ai (for AI)',
        supabaseUrl: 'Project URL',
        supabaseAnonKey: 'Public Anon Key',
        cloudinaryCloudName: 'Cloud Name',
        cloudinaryUploadPreset: 'Upload Preset',
        openrouterApiKey: 'OpenRouter API Key',
        openrouterModel: 'AI Model (e.g., openai/gpt-3.5-turbo)',
        testConnection: 'Test Connection',
        testing: 'Testing...',
        testSuccess: 'Connection Successful!',
        testFailed: 'Connection Failed',
        saveSettings: 'Save Settings',
        testAndContinue: 'Test & Continue',
        close: 'Close',
        errorSupabaseClient: 'Failed to create Supabase client. Check URL and Key.',
        errorSupabaseQuery: 'Failed to query Supabase. Check key permissions.',
        errorCloudinaryUpload: 'Failed to upload to Cloudinary. Check Cloud Name and Upload Preset.',
        errorOpenRouter: 'Failed to connect to OpenRouter. Check Key and Model Name.',
        loginTitle: 'Login',
        loginDescription: 'Use your email and password to access the dashboard.',
        email: 'Email',
        password: 'Password',
        login: 'Login',
        logout: 'Logout',
        loginFailed: 'Login failed. Check your credentials.',
        loginSuccess: 'Logged in successfully!',
        dashboard: 'Dashboard',
        products: 'Products',
        categories: 'Categories',
        ads: 'Ad Space',
        analytics: 'Analytics & Reports',
        storeIdentity: 'Store Identity',
        whatsapp: 'WhatsApp',
        manageCategories: 'Manage Categories',
        addCategory: 'Add New Category',
        editCategory: 'Edit Category',
        categoryName: 'Category Name',
        categoryImage: 'Category Image',
        manageProducts: 'Manage Products',
        addProduct: 'Add New Product',
        editProduct: 'Edit Product',
        productName: 'Product Name',
        productPrice: 'Price',
        productDescription: 'Description',
        productCategory: 'Category',
        productImage: 'Product Image',
        productVariants: 'Product Variants',
        addVariant: 'Add Variant',
        variantName: 'Variant Name (e.g., Color)',
        variantValue: 'Variant Value (e.g., Red)',
        generateDescription: 'Generate with AI',
        generating: 'Generating...',
        save: 'Save',
        cancel: 'Cancel',
        delete: 'Delete',
        edit: 'Edit',
        areYouSureDelete: 'Are you sure you want to delete this? This action cannot be undone.',
        noCategoriesFound: 'No categories found. Please add a category first.',
        noProductsFound: 'No products found.',
        selectCategory: 'Select a category',
        uploading: 'Uploading...',
        image: 'Image',
        name: 'Name',
        price: 'Price',
        category: 'Category',
        actions: 'Actions',
        storefront: 'Storefront',
        previewStore: 'Live Preview',
        backToDashboard: 'Back to Dashboard',
        allCategories: 'All Categories',
        searchProducts: 'Search products...',
        productDetails: 'Product Details',
        addToCart: 'Add to Cart',
        storeName: 'Store Name',
        storeProfileImage: 'Store Profile Image',
        adMediaUrl: 'Ad Image/Video URL',
        adMediaType: 'Ad Media Type',
        imageType: 'Image',
        videoType: 'Video',
        videoAutoplay: 'Autoplay',
        videoLoop: 'Loop',
        videoMuted: 'Muted',
        identityAndAds: 'Identity & Ads',
        shoppingCart: 'Shopping Cart',
        emptyCart: 'Your shopping cart is empty.',
        quantity: 'Quantity',
        total: 'Total',
        orderViaWhatsApp: 'Order via WhatsApp',
        whatsappNumber: 'WhatsApp Number (with country code)',
        whatsappMessage: 'Default Order Message',
        itemAddedToCart: 'Item added to cart!',
        selectOptions: 'Please select options',
        orderSummary: 'Order Summary',
        orderMessageIntro: 'Hello, I would like to order the following from',
        reports: 'Reports',
        dataManagement: 'Data Management',
        exportToExcel: 'Export to Excel',
        backupData: 'Backup Data (JSON)',
        restoreData: 'Restore Data (JSON)',
        printReport: 'Print Report',
        restoreWarning: 'Warning: This will delete all current products and categories and replace them with data from the file. Are you sure?',
        restoreSuccess: 'Data restored successfully.',
        restoreFailed: 'Failed to restore data.',
        salesOverTime: 'Sales Over Time (Mock Data)',
        topProducts: 'Top Selling Products (Mock Data)',
        sales: 'Sales',
        setupLaterNote: 'You can change these and other settings later from the dashboard.',
    },
    he: {
        appTitle: 'חנות מסחר אלקטרוני משולבת',
        appDescription: 'ברוכים הבאים ללוח הבקרה. מכאן תוכלו לנהל הכל.',
        loading: 'טוען...',
        selectLanguage: 'בחר שפה',
        selectTheme: 'בחר ערכת נושא',
        themeDarkBlue: '🔵 כחול כהה',
        themeLightBlue: '🔷 תכלת',
        themeLemonYellow: '🍋 צהוב לימון',
        themeAppleGreen: '🍏 ירוק תפוח',
        themeGoldenBlack: '🟡 שחור זהב',
        settings: 'הגדרות',
        settingsTitle: 'נהל הגדרות חנות',
        settingsDescription: 'הזן כאן את אישורי השירות החיצוניים שלך. כל ההגדרות נשמרות אוטומטית בדפדפן שלך.',
        setupDescription: 'כדי להתחיל, אנא הזן את אישורי השירות הנדרשים. זה נדרש כדי שהאפליקציה תפעל.',
        supabaseSettings: 'Supabase',
        cloudinarySettings: 'Cloudinary',
        openrouterSettings: 'OpenRouter.ai (עבור AI)',
        supabaseUrl: 'כתובת אתר פרויקט',
        supabaseAnonKey: 'מפתח ציבורי של Anon',
        cloudinaryCloudName: 'שם ענן',
        cloudinaryUploadPreset: 'הגדרה מראש להעלאה',
        openrouterApiKey: 'מפתח API של OpenRouter',
        openrouterModel: 'מודל AI (למשל, openai/gpt-3.5-turbo)',
        testConnection: 'בדיקת חיבור',
        testing: 'בודק...',
        testSuccess: 'החיבור הצליח!',
        testFailed: 'החיבור נכשל',
        saveSettings: 'שמור הגדרות',
        testAndContinue: 'בדיקה והמשך',
        close: 'סגור',
        errorSupabaseClient: 'יצירת לקוח Supabase נכשלה. בדוק את כתובת האתר והמפתח.',
        errorSupabaseQuery: 'שאילתה מ-Supabase נכשלה. בדוק הרשאות מפתח.',
        errorCloudinaryUpload: 'העלאה ל-Cloudinary נכשלה. בדוק את שם הענן וההגדרה מראש.',
        errorOpenRouter: 'החיבור ל-OpenRouter נכשל. בדוק את המפתח ושם המודל.',
        loginTitle: 'התחברות',
        loginDescription: 'השתמש באימייל ובסיסמה שלך כדי לגשת ללוח הבקרה.',
        email: 'אימייל',
        password: 'סיסמה',
        login: 'התחבר',
        logout: 'התנתק',
        loginFailed: 'ההתחברות נכשלה. בדוק את פרטיך.',
        loginSuccess: 'התחברת בהצלחה!',
        dashboard: 'לוח בקרה',
        products: 'מוצרים',
        categories: 'קטגוריות',
        ads: 'שטח פרסום',
        analytics: 'ניתוחים ודוחות',
        storeIdentity: 'זהות החנות',
        whatsapp: 'וואטסאפ',
        manageCategories: 'ניהול קטגוריות',
        addCategory: 'הוסף קטגוריה חדשה',
        editCategory: 'ערוך קטגוריה',
        categoryName: 'שם קטגוריה',
        categoryImage: 'תמונת קטגוריה',
        manageProducts: 'ניהול מוצרים',
        addProduct: 'הוסף מוצר חדש',
        editProduct: 'ערוך מוצר',
        productName: 'שם מוצר',
        productPrice: 'מחיר',
        productDescription: 'תיאור',
        productCategory: 'קטגוריה',
        productImage: 'תמונת מוצר',
        productVariants: 'גרסאות מוצר',
        addVariant: 'הוסף גרסה',
        variantName: 'שם גרסה (למשל, צבע)',
        variantValue: 'ערך גרסה (למשל, אדום)',
        generateDescription: 'צור תיאור עם AI',
        generating: 'יוצר...',
        save: 'שמור',
        cancel: 'בטל',
        delete: 'מחק',
        edit: 'ערוך',
        areYouSureDelete: 'האם אתה בטוח שברצונך למחוק את זה? לא ניתן לבטל פעולה זו.',
        noCategoriesFound: 'לא נמצאו קטגוריות. אנא הוסף קטגוריה תחילה.',
        noProductsFound: 'לא נמצאו מוצרים.',
        selectCategory: 'בחר קטגוריה',
        uploading: 'מעלה...',
        image: 'תמונה',
        name: 'שם',
        price: 'מחיר',
        category: 'קטגוריה',
        actions: 'פעולות',
        storefront: 'חזית החנות',
        previewStore: 'תצוגה מקדימה חיה',
        backToDashboard: 'חזרה ללוח הבקרה',
        allCategories: 'כל הקטגוריות',
        searchProducts: 'חפש מוצרים...',
        productDetails: 'פרטי מוצר',
        addToCart: 'הוסף לסל',
        storeName: 'שם החנות',
        storeProfileImage: 'תמונת פרופיל החנות',
        adMediaUrl: 'כתובת תמונה/סרטון פרסומת',
        adMediaType: 'סוג המדיה לפרסומת',
        imageType: 'תמונה',
        videoType: 'וידאו',
        videoAutoplay: 'הפעלה אוטומטית',
        videoLoop: 'לולאה',
        videoMuted: 'מושתק',
        identityAndAds: 'זהות ופרסומות',
        shoppingCart: 'עגלת קניות',
        emptyCart: 'עגלת הקניות שלך ריקה.',
        quantity: 'כמות',
        total: 'סך הכל',
        orderViaWhatsApp: 'הזמן דרך וואטסאפ',
        whatsappNumber: 'מספר וואטסאפ (עם קידומת מדינה)',
        whatsappMessage: 'הודעת הזמנה ברירת מחדל',
        itemAddedToCart: 'המוצר נוסף לעגלה!',
        selectOptions: 'אנא בחר אפשרויות',
        orderSummary: 'סיכום הזמנה',
        orderMessageIntro: 'שלום, ברצוני להזמין את המוצרים הבאים מחנות',
        reports: 'דוחות',
        dataManagement: 'ניהול נתונים',
        exportToExcel: 'ייצוא ל-Excel',
        backupData: 'גיבוי נתונים (JSON)',
        restoreData: 'שחזור נתונים (JSON)',
        printReport: 'הדפס דוח',
        restoreWarning: 'אזהרה: פעולה זו תמחק את כל המוצרים והקטגוריות הנוכחיים ותחליף אותם בנתונים מהקובץ. האם אתה בטוח?',
        restoreSuccess: 'הנתונים שוחזרו בהצלחה.',
        restoreFailed: 'שחזור הנתונים נכשל.',
        salesOverTime: 'מכירות לאורך זמן (נתונים מדומים)',
        topProducts: 'המוצרים הנמכרים ביותר (נתונים מדומים)',
        sales: 'מכירות',
        setupLaterNote: 'תוכל לשנות הגדרות אלה ואחרות מאוחר יותר מלוח הבקרה.',
    },
};

// --- IndexedDB ---
const openDB = () => {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open(DB_NAME, 1);
        request.onupgradeneeded = () => {
            const db = request.result;
            if (!db.objectStoreNames.contains(STORE_NAME)) {
                db.createObjectStore(STORE_NAME, { keyPath: 'id' });
            }
            if (!db.objectStoreNames.contains(CART_STORE_NAME)) {
                db.createObjectStore(CART_STORE_NAME, { keyPath: 'id' });
            }
        };
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
    });
};

const dbAction = (storeName: string, type: 'get' | 'put' | 'delete' | 'getAll', data?: any) => {
    return new Promise(async (resolve, reject) => {
        const db: any = await openDB();
        const transaction = db.transaction(storeName, type === 'get' || type === 'getAll' ? 'readonly' : 'readwrite');
        const store = transaction.objectStore(storeName);
        const request = type === 'get' || type === 'delete'
            ? store[type](data)
            : store[type](data);

        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
    });
};

// --- App Context ---
const AppContext = createContext<AppContextType>(null!);
const useAppContext = () => useContext(AppContext);

// --- Main App Component ---
function App() {
    const [lang, setLang] = useState('ar');
    const [theme, setTheme] = useState('dark-blue');
    const [settings, setSettings] = useState<Settings>({
        supabaseUrl: '', supabaseAnonKey: '', cloudinaryCloudName: '', cloudinaryUploadPreset: '',
        openrouterApiKey: '', openrouterModel: 'openai/gpt-3.5-turbo',
        storeName: 'My Awesome Store',
        storeProfileImageUrl: 'https://via.placeholder.com/150', adMediaUrl: 'https://via.placeholder.com/800x200',
        adMediaType: 'image', adVideoAutoplay: true, adVideoLoop: true, adVideoMuted: true,
        whatsappNumber: '', whatsappMessage: '',
    });
    const [user, setUser] = useState(null);
    const [supabaseClient, setSupabaseClient] = useState<any>(null);
    const [viewMode, setViewMode] = useState<'storefront' | 'dashboard'>('dashboard');
    const [cart, setCart] = useState<CartItem[]>([]);
    const [isDbLoaded, setIsDbLoaded] = useState(false);
    const [needsSetup, setNeedsSetup] = useState(true);

    const dir = LANGUAGES[lang]?.dir || 'rtl';
    const t = useCallback((key: keyof typeof translations['ar']) => translations[lang]?.[key] || key, [lang]);

    const updateSettings = useCallback((newSettings: Partial<Settings>) => {
        setSettings(currentSettings => ({ ...currentSettings, ...newSettings }));
    }, []);

    useEffect(() => {
        const loadInitialData = async () => {
            const storedSettings: any = await dbAction(STORE_NAME, 'get', 'appSettings');
            if (storedSettings) {
                const s = storedSettings.value;
                updateSettings(s);
                setLang(s.lang || 'ar');
                setTheme(s.theme || 'dark-blue');
                if (s.supabaseUrl && s.supabaseAnonKey) {
                    setNeedsSetup(false);
                }
            }
            const storedCart: any = await dbAction(CART_STORE_NAME, 'getAll');
            if (storedCart) {
                setCart(storedCart);
            }
            setIsDbLoaded(true);
        };
        loadInitialData();
    }, [updateSettings]);

    useEffect(() => {
        document.documentElement.lang = lang;
        document.documentElement.dir = dir;
    }, [lang, dir]);

    useEffect(() => {
        const themeValues = THEMES[theme].values;
        const root = document.documentElement;
        Object.entries(themeValues).forEach(([key, value]) => {
            const [prop, unit] = key.split('_');
            root.style.setProperty(`--color-${prop === 'bg' ? 'background' : 'primary'}-${unit}`, `${value}${unit === 'l' || unit === 's' ? '%' : ''}`);
        });
    }, [theme]);

    useEffect(() => {
        if (isDbLoaded) {
            dbAction(STORE_NAME, 'put', { id: 'appSettings', value: { ...settings, lang, theme } });
        }
    }, [settings, lang, theme, isDbLoaded]);

    useEffect(() => {
        if (settings.supabaseUrl && settings.supabaseAnonKey) {
            try {
                const client = supabase.createClient(settings.supabaseUrl, settings.supabaseAnonKey);
                setSupabaseClient(client);

                const checkUser = async () => {
                    const { data: { session } } = await client.auth.getSession();
                    if (session?.user) {
                        setUser(session.user);
                    }
                };
                checkUser();

                const { data: authListener } = client.auth.onAuthStateChange((_event: any, session: any) => {
                    setUser(session?.user ?? null);
                });

                return () => {
                    authListener?.subscription.unsubscribe();
                };
            } catch (error) {
                console.error("Error creating Supabase client:", error);
                setSupabaseClient(null);
            }
        }
    }, [settings.supabaseUrl, settings.supabaseAnonKey]);
    
    // Cart Management
    const syncCartWithDB = (updatedCart: CartItem[]) => {
        // This is a bit naive, ideally we'd do individual updates
        // But for this simple app, clearing and re-adding is fine.
        const clearRequest = indexedDB.open(DB_NAME, 1);
        clearRequest.onsuccess = () => {
            const db = clearRequest.result;
            const transaction = db.transaction(CART_STORE_NAME, 'readwrite');
            const store = transaction.objectStore(CART_STORE_NAME);
            store.clear().onsuccess = () => {
                 updatedCart.forEach(item => {
                    db.transaction(CART_STORE_NAME, 'readwrite').objectStore(CART_STORE_NAME).put(item);
                });
            };
        };
    };

    const addToCart = (product: any, quantity: number, selectedVariants: { [key: string]: string }) => {
        const cartItemId = product.id + JSON.stringify(Object.values(selectedVariants).sort());
        setCart(currentCart => {
            const existingItem = currentCart.find(item => item.id === cartItemId);
            let newCart;
            if (existingItem) {
                newCart = currentCart.map(item =>
                    item.id === cartItemId ? { ...item, quantity: item.quantity + quantity } : item
                );
            } else {
                newCart = [...currentCart, { id: cartItemId, product, quantity, selectedVariants }];
            }
            syncCartWithDB(newCart);
            return newCart;
        });
    };
    
    const removeFromCart = (cartItemId: string) => {
        setCart(currentCart => {
            const newCart = currentCart.filter(item => item.id !== cartItemId);
            syncCartWithDB(newCart);
            return newCart;
        });
    };

    const updateCartQuantity = (cartItemId: string, newQuantity: number) => {
        if (newQuantity <= 0) {
            removeFromCart(cartItemId);
        } else {
            setCart(currentCart => {
                const newCart = currentCart.map(item =>
                    item.id === cartItemId ? { ...item, quantity: newQuantity } : item
                );
                syncCartWithDB(newCart);
                return newCart;
            });
        }
    };

    const appContextValue: AppContextType = {
        lang, changeLang: setLang,
        theme, changeTheme: setTheme,
        settings, updateSettings,
        t, dir,
        user, setUser,
        supabaseClient,
        viewMode, setViewMode,
        cart, addToCart, removeFromCart, updateCartQuantity
    };

    if (!isDbLoaded) {
        return <div className="flex items-center justify-center h-screen"><div className="text-xl">{t('loading')}</div></div>;
    }
    
    const renderContent = () => {
        if (needsSetup) {
            return <SetupScreen onSetupComplete={() => setNeedsSetup(false)} />;
        }
        return viewMode === 'storefront' ? <Storefront /> : (!user ? <LoginScreen /> : <Dashboard />);
    };

    return (
        <AppContext.Provider value={appContextValue}>
            {renderContent()}
        </AppContext.Provider>
    );
}

// --- Screens ---

function SetupScreen({ onSetupComplete }: { onSetupComplete: () => void }) {
    const { settings, updateSettings, t } = useAppContext();
    const [localSettings, setLocalSettings] = useState(settings);
    const [testStatus, setTestStatus] = useState<'idle' | 'testing' | 'success' | 'failed'>('idle');
    const [testError, setTestError] = useState('');
    const [isSaving, setIsSaving] = useState(false);

    const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const { name, value } = e.target;
        setLocalSettings(prev => ({ ...prev, [name]: value }));
    };

    const handleTestAndSave = async () => {
        setIsSaving(true);
        setTestStatus('testing');
        setTestError('');
        try {
            // Test Supabase
            if (!localSettings.supabaseUrl || !localSettings.supabaseAnonKey) {
                throw new Error(t('errorSupabaseClient'));
            }
            const testClient = supabase.createClient(localSettings.supabaseUrl, localSettings.supabaseAnonKey);
            const { error } = await testClient.from('categories').select('*', { head: true });
            if (error) {
                const detailedMessage = error.message ? ` (${error.message})` : '';
                throw new Error(t('errorSupabaseQuery') + detailedMessage);
            }
            
             // Test OpenRouter
            if (localSettings.openrouterApiKey) {
                const response = await fetch("https://openrouter.ai/api/v1/chat/completions", {
                    method: "POST",
                    headers: {
                        "Authorization": `Bearer ${localSettings.openrouterApiKey}`,
                        "Content-Type": "application/json"
                    },
                    body: JSON.stringify({ "model": localSettings.openrouterModel || 'openai/gpt-3.5-turbo', "messages": [{ "role": "user", "content": "Test" }] })
                });
                if (!response.ok) {
                     throw new Error(t('errorOpenRouter'));
                }
            }

            setTestStatus('success');
            updateSettings(localSettings);
            
            setTimeout(() => {
                onSetupComplete();
            }, 1000);

        } catch (err: any) {
            setTestStatus('failed');
            setTestError(err.message);
            setIsSaving(false);
        }
    };

    const isFormValid = localSettings.supabaseUrl && localSettings.supabaseAnonKey;

    const buttonText = () => {
        if (testStatus === 'testing') return t('testing');
        if (testStatus === 'success') return t('testSuccess');
        return t('testAndContinue');
    };

    return (
        <div className="flex items-center justify-center min-h-screen">
            <div className="w-full max-w-lg p-8 space-y-6 glass-card rounded-xl shadow-lg">
                <h1 className="text-3xl font-bold text-center text-primary">{t('appTitle')} - {t('settings')}</h1>
                <p className="text-center">{t('setupDescription')}</p>
                
                <div className="space-y-4 p-4 border border-white/20 rounded-lg">
                    <h3 className="text-lg font-semibold">{t('supabaseSettings')}</h3>
                    <div>
                        <label className="block text-sm">{t('supabaseUrl')}</label>
                        <input name="supabaseUrl" value={localSettings.supabaseUrl} onChange={handleChange} className="w-full mt-1 input-style" placeholder="https://xxxxxxxx.supabase.co" />
                    </div>
                    <div>
                        <label className="block text-sm">{t('supabaseAnonKey')}</label>
                        <input name="supabaseAnonKey" type="password" value={localSettings.supabaseAnonKey} onChange={handleChange} className="w-full mt-1 input-style" placeholder="ey..." />
                    </div>
                </div>

                <div className="space-y-4 p-4 border border-white/20 rounded-lg">
                    <h3 className="text-lg font-semibold">{t('openrouterSettings')}</h3>
                    <div>
                        <label className="block text-sm">{t('openrouterApiKey')}</label>
                        <input name="openrouterApiKey" type="password" value={localSettings.openrouterApiKey} onChange={handleChange} className="w-full mt-1 input-style" />
                    </div>
                    <div>
                        <label className="block text-sm">{t('openrouterModel')}</label>
                        <input name="openrouterModel" value={localSettings.openrouterModel} onChange={handleChange} className="w-full mt-1 input-style" />
                    </div>
                </div>
                
                {testStatus === 'failed' && <p className="text-red-400 text-sm text-center">{testError}</p>}
                
                <button
                    onClick={handleTestAndSave}
                    disabled={isSaving || !isFormValid}
                    className="w-full py-2 text-white transition-colors rounded-md btn-primary disabled:opacity-50"
                >
                    {buttonText()}
                </button>
                 <p className="text-xs text-center text-white/50">
                    {t('setupLaterNote')}
                 </p>
            </div>
        </div>
    );
}

function LoginScreen() {
    const { t, supabaseClient, setUser } = useAppContext();
    const [email, setEmail] = useState('');
    const [password, setPassword] = useState('');
    const [loading, setLoading] = useState(false);
    const [error, setError] = useState('');

    const handleLogin = async (e: React.FormEvent) => {
        e.preventDefault();
        setLoading(true);
        setError('');
        try {
            const { data, error } = await supabaseClient.auth.signInWithPassword({ email, password });
            if (error) throw error;
            // setUser will be updated by the onAuthStateChange listener
        } catch (err: any) {
            setError(t('loginFailed'));
            console.error(err);
        } finally {
            setLoading(false);
        }
    };

    return (
        <div className="flex items-center justify-center min-h-screen">
            <div className="w-full max-w-md p-8 space-y-6 glass-card rounded-xl shadow-lg">
                <h1 className="text-3xl font-bold text-center text-primary">{t('loginTitle')}</h1>
                <p className="text-center">{t('loginDescription')}</p>
                <form onSubmit={handleLogin} className="space-y-6">
                    <div>
                        <label htmlFor="email" className="block text-sm font-medium">{t('email')}</label>
                        <input
                            id="email"
                            type="email"
                            value={email}
                            onChange={(e) => setEmail(e.target.value)}
                            required
                            className="w-full px-3 py-2 mt-1 bg-white/10 border border-white/20 rounded-md focus:outline-none focus:ring-2 ring-primary"
                        />
                    </div>
                    <div>
                        <label htmlFor="password" className="block text-sm font-medium">{t('password')}</label>
                        <input
                            id="password"
                            type="password"
                            value={password}
                            onChange={(e) => setPassword(e.target.value)}
                            required
                            className="w-full px-3 py-2 mt-1 bg-white/10 border border-white/20 rounded-md focus:outline-none focus:ring-2 ring-primary"
                        />
                    </div>
                    {error && <p className="text-red-400 text-sm">{error}</p>}
                    <button
                        type="submit"
                        disabled={loading || !supabaseClient || !email || !password}
                        className="w-full py-2 text-white transition-colors rounded-md btn-primary disabled:opacity-50"
                    >
                        {loading ? t('loading') : t('login')}
                    </button>
                </form>
            </div>
        </div>
    );
}

function Dashboard() {
    const { t, dir } = useAppContext();
    const [activeTab, setActiveTab] = useState('categories');
    const [mobileScreen, setMobileScreen] = useState<string | null>(null);

    const TABS = {
        categories: { label: t('categories'), icon: '📂', component: ManageCategories },
        products: { label: t('products'), icon: '📦', component: ManageProducts },
        identityAndAds: { label: t('identityAndAds'), icon: '🖼️', component: ManageStoreIdentity },
        whatsapp: { label: t('whatsapp'), icon: '💬', component: ManageWhatsApp },
        analytics: { label: t('analytics'), icon: '📊', component: Analytics },
    };
    
    const ActiveDesktopComponent = TABS[activeTab]?.component;
    const ActiveMobileComponent = mobileScreen ? TABS[mobileScreen]?.component : null;

    return (
        <div className="main-bg min-h-screen">
            {/* --- Desktop View (hidden on mobile) --- */}
            <div className={`hidden md:flex h-screen ${dir === 'rtl' ? 'flex-row-reverse' : ''}`}>
                <aside className="w-64 glass-card p-4 flex flex-col no-print">
                    <h1 className="text-2xl font-bold text-primary mb-8">{t('dashboard')}</h1>
                    <nav className="flex flex-col space-y-2">
                        {Object.entries(TABS).map(([key, { label, icon }]) => (
                            <button
                                key={key}
                                onClick={() => setActiveTab(key)}
                                className={`flex items-center space-x-3 p-2 rounded-md text-start transition-colors ${activeTab === key ? 'bg-primary/30 text-primary' : 'hover:bg-white/10'}`}
                            >
                                <span>{icon}</span>
                                <span>{label}</span>
                            </button>
                        ))}
                    </nav>
                    <div className="mt-auto">
                        <DashboardHeader />
                    </div>
                </aside>
                <main className="flex-1 p-8 overflow-y-auto custom-scrollbar">
                    {ActiveDesktopComponent && <ActiveDesktopComponent />}
                </main>
            </div>

            {/* --- Mobile View (only visible on mobile) --- */}
            <div className="md:hidden p-4">
                {mobileScreen === null ? (
                    // Mobile Menu View
                    <>
                        <h1 className="text-2xl font-bold text-primary mb-8">{t('dashboard')}</h1>
                        <nav className="flex flex-col space-y-2">
                            {Object.entries(TABS).map(([key, { label, icon }]) => (
                                <button
                                    key={key}
                                    onClick={() => setMobileScreen(key)}
                                    className="flex items-center space-x-4 p-4 rounded-lg text-start transition-colors glass-card hover:bg-primary/20"
                                >
                                    <span className="text-2xl">{icon}</span>
                                    <span className="font-semibold">{label}</span>
                                </button>
                            ))}
                        </nav>
                        <div className="mt-8 border-t border-white/10 pt-4">
                            <DashboardHeader />
                        </div>
                    </>
                ) : (
                    // Mobile Screen/Component View
                    <>
                        <header className="flex items-center mb-6">
                            <button onClick={() => setMobileScreen(null)} className={`p-2 rounded-full hover:bg-white/10 ${dir === 'rtl' ? 'ml-4' : 'mr-4'}`}>
                                <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6" fill="none" viewBox="0 0 24 24" stroke="currentColor" style={{ transform: dir === 'rtl' ? 'rotate(180deg)' : 'none' }}>
                                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M15 19l-7-7 7-7" />
                                </svg>
                            </button>
                            <h2 className="text-xl font-bold text-primary">{TABS[mobileScreen]?.label}</h2>
                        </header>
                        {ActiveMobileComponent && <ActiveMobileComponent />}
                    </>
                )}
            </div>
        </div>
    );
}


function Storefront() {
    const { t, dir, settings, setViewMode, supabaseClient, cart, addToCart, removeFromCart, updateCartQuantity, user } = useAppContext();
    const [categories, setCategories] = useState<any[]>([]);
    const [products, setProducts] = useState<any[]>([]);
    const [selectedCategory, setSelectedCategory] = useState<any>(null);
    const [searchTerm, setSearchTerm] = useState('');
    const [selectedProduct, setSelectedProduct] = useState<any>(null);
    const [isCartOpen, setIsCartOpen] = useState(false);
    const [isLoading, setIsLoading] = useState(true);

    useEffect(() => {
        const fetchStoreData = async () => {
            setIsLoading(true);
            if (supabaseClient) {
                const { data: cats, error: catError } = await supabaseClient.from('categories').select('*').order('name');
                const { data: prods, error: prodError } = await supabaseClient.from('products').select('*, category:categories(id, name)').order('name');

                if (catError) console.error('Error fetching categories:', catError.message);
                if (prodError) console.error('Error fetching products:', prodError.message);

                setCategories(cats || []);
                setProducts(prods || []);
            }
            setIsLoading(false);
        };
        fetchStoreData();
    }, [supabaseClient]);

    const filteredProducts = products
        .filter(p => !selectedCategory || p.category?.id === selectedCategory.id)
        .filter(p => p.name.toLowerCase().includes(searchTerm.toLowerCase()));

    return (
        <div className="min-h-screen main-bg">
            <header className="p-4 glass-card sticky top-0 z-20 shadow-lg">
                <div className="container mx-auto flex justify-between items-center">
                    <div className="flex items-center space-x-4">
                        <img src={settings.storeProfileImageUrl} alt="Store Logo" className="h-12 w-12 rounded-full object-cover" />
                        <h1 className="text-2xl font-bold text-primary">{settings.storeName}</h1>
                    </div>
                    <div className="flex items-center space-x-4">
                       <button onClick={() => setIsCartOpen(true)} className="relative p-2 rounded-full hover:bg-white/10">
                            <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M3 3h2l.4 2M7 13h10l4-8H5.4M7 13L5.4 5M7 13l-2.293 2.293c-.63.63-.184 1.707.707 1.707H17m0 0a2 2 0 100 4 2 2 0 000-4zm-8 2a2 2 0 11-4 0 2 2 0 014 0z" /></svg>
                            {cart.length > 0 && <span className="absolute top-0 right-0 h-5 w-5 bg-red-500 text-xs rounded-full flex items-center justify-center">{cart.reduce((sum, item) => sum + item.quantity, 0)}</span>}
                        </button>
                        {user && <button onClick={() => setViewMode('dashboard')} className="p-2 rounded-full hover:bg-white/10 text-sm btn-primary">{t('backToDashboard')}</button>}
                         <LanguageThemeChanger />
                    </div>
                </div>
            </header>

            <main className="container mx-auto p-4">
                {/* Ad Space */}
                <div className="my-6 rounded-lg overflow-hidden shadow-xl">
                    {settings.adMediaType === 'image' ? (
                        <img src={settings.adMediaUrl} alt="Advertisement" className="w-full h-auto object-cover" />
                    ) : (
                        <video 
                            src={settings.adMediaUrl} 
                            autoPlay={settings.adVideoAutoplay} 
                            loop={settings.adVideoLoop} 
                            muted={settings.adVideoMuted} 
                            className="w-full h-auto object-cover"
                            playsInline
                        />
                    )}
                </div>

                {/* Search and Filter */}
                <div className="mb-8 flex flex-col md:flex-row gap-4">
                    <div className="flex-grow">
                        <input
                            type="text"
                            placeholder={t('searchProducts')}
                            value={searchTerm}
                            onChange={(e) => setSearchTerm(e.target.value)}
                            className="w-full px-4 py-2 bg-white/10 border border-white/20 rounded-lg focus:outline-none focus:ring-2 ring-primary"
                        />
                    </div>
                    <div className="flex items-center gap-2 overflow-x-auto pb-2">
                         <button
                            onClick={() => setSelectedCategory(null)}
                            className={`px-4 py-2 rounded-lg text-sm whitespace-nowrap transition-colors ${!selectedCategory ? 'bg-primary text-white' : 'bg-white/10 hover:bg-white/20'}`}
                        >
                            {t('allCategories')}
                        </button>
                        {categories.map(cat => (
                            <button
                                key={cat.id}
                                onClick={() => setSelectedCategory(cat)}
                                className={`px-4 py-2 rounded-lg text-sm whitespace-nowrap transition-colors ${selectedCategory?.id === cat.id ? 'bg-primary text-white' : 'bg-white/10 hover:bg-white/20'}`}
                            >
                                {cat.name}
                            </button>
                        ))}
                    </div>
                </div>
                
                {/* Products Grid */}
                {isLoading ? (
                     <div className="text-center py-10">{t('loading')}</div>
                ) : (
                    <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-6">
                        {filteredProducts.map(product => (
                            <div key={product.id} className="glass-card rounded-lg overflow-hidden shadow-lg cursor-pointer transform hover:scale-105 transition-transform" onClick={() => setSelectedProduct(product)}>
                                <img src={product.image_url} alt={product.name} className="w-full h-48 object-cover" />
                                <div className="p-4">
                                    <h3 className="font-semibold truncate">{product.name}</h3>
                                    <p className="text-primary font-bold mt-2">${product.price}</p>
                                </div>
                            </div>
                        ))}
                    </div>
                )}
                 { !isLoading && filteredProducts.length === 0 && <p className="text-center py-10">{t('noProductsFound')}</p>}

            </main>

            {/* Modals */}
            {selectedProduct && <ProductDetailModal product={selectedProduct} onClose={() => setSelectedProduct(null)} />}
            {isCartOpen && <ShoppingCartModal onClose={() => setIsCartOpen(false)} />}
        </div>
    );
}

// FIX: Implement missing components to resolve "Cannot find name" errors.
// --- Helper Components ---

function Modal({ children, onClose, title }: { children?: React.ReactNode; onClose: () => void; title: string; }) {
    const { dir } = useAppContext();

    useEffect(() => {
        const handleEsc = (event: KeyboardEvent) => {
            if (event.key === 'Escape') {
                onClose();
            }
        };
        window.addEventListener('keydown', handleEsc);
        return () => window.removeEventListener('keydown', handleEsc);
    }, [onClose]);

    return (
        <div className="fixed inset-0 bg-black/60 z-50 flex items-center justify-center p-4" onClick={onClose}>
            <div dir={dir} className="glass-card rounded-xl shadow-lg w-full max-w-lg max-h-[90vh] flex flex-col" onClick={(e) => e.stopPropagation()}>
                <header className="p-4 border-b border-white/20 flex justify-between items-center">
                    <h2 className="text-xl font-bold text-primary">{title}</h2>
                    <button onClick={onClose} className="p-1 rounded-full hover:bg-white/10">
                        <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M6 18L18 6M6 6l12 12" /></svg>
                    </button>
                </header>
                <div className="p-6 overflow-y-auto custom-scrollbar">
                    {children}
                </div>
            </div>
        </div>
    );
}

function ImageUploader({ onUploadSuccess, currentImageUrl }: { onUploadSuccess: (url: string) => void, currentImageUrl?: string }) {
    const { t, settings } = useAppContext();
    const [isUploading, setIsUploading] = useState(false);
    const fileInputRef = useRef<HTMLInputElement>(null);

    const handleUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;

        if (!settings.cloudinaryCloudName || !settings.cloudinaryUploadPreset) {
            alert(t('errorCloudinaryUpload'));
            return;
        }

        setIsUploading(true);
        const formData = new FormData();
        formData.append('file', file);
        formData.append('upload_preset', settings.cloudinaryUploadPreset);

        try {
            const response = await fetch(`https://api.cloudinary.com/v1_1/${settings.cloudinaryCloudName}/image/upload`, {
                method: 'POST',
                body: formData,
            });
            const data = await response.json();
            if (data.secure_url) {
                onUploadSuccess(data.secure_url);
            } else {
                throw new Error('Upload failed');
            }
        } catch (error) {
            console.error('Upload error:', error);
            alert('Image upload failed.');
        } finally {
            setIsUploading(false);
        }
    };
    
    return (
        <div>
            {currentImageUrl && <img src={currentImageUrl} alt="Current" className="w-20 h-20 object-cover rounded-md mb-2" />}
            <input type="file" accept="image/*" onChange={handleUpload} ref={fileInputRef} className="hidden" />
            <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                disabled={isUploading}
                className="w-full text-sm py-2 px-4 rounded-md border border-white/20 hover:bg-white/10 transition-colors disabled:opacity-50"
            >
                {isUploading ? t('uploading') : (currentImageUrl ? t('edit') : t('image'))}
            </button>
        </div>
    );
}

function LanguageThemeChanger() {
    const { lang, changeLang, theme, changeTheme, t } = useAppContext();

    return (
        <div className="flex items-center space-x-2 text-sm">
            <div className="relative">
                <select
                    value={lang}
                    onChange={(e) => changeLang(e.target.value)}
                    className="appearance-none bg-transparent py-1 pl-2 pr-7 rounded-md border border-white/20"
                    aria-label={t('selectLanguage')}
                >
                    {Object.entries(LANGUAGES).map(([key, { name }]) => (
                        <option key={key} value={key} className="text-black">{name}</option>
                    ))}
                </select>
                 <span className="pointer-events-none absolute inset-y-0 right-0 flex items-center px-2">⌄</span>
            </div>
            <div className="relative">
                 <select
                    value={theme}
                    onChange={(e) => changeTheme(e.target.value)}
                    className="appearance-none bg-transparent py-1 pl-2 pr-7 rounded-md border border-white/20"
                    aria-label={t('selectTheme')}
                >
                    {Object.entries(THEMES).map(([key, { nameKey }]) => (
                        <option key={key} value={key} className="text-black">{t(nameKey as any)}</option>
                    ))}
                </select>
                 <span className="pointer-events-none absolute inset-y-0 right-0 flex items-center px-2">⌄</span>
            </div>
        </div>
    );
}

// --- Dashboard Components ---

function DashboardHeader() {
    const { t, user, supabaseClient, setViewMode } = useAppContext();

    const handleLogout = async () => {
        await supabaseClient.auth.signOut();
    };

    return (
        <div className="p-2 space-y-4">
            <div className="text-xs truncate" title={user?.email}>{user?.email}</div>
            <LanguageThemeChanger />
            <button onClick={() => setViewMode('storefront')} className="w-full text-sm btn-secondary">{t('previewStore')}</button>
            <button onClick={handleLogout} className="w-full text-sm btn-secondary">{t('logout')}</button>
        </div>
    );
}

function ManageCategories() {
    const { t, supabaseClient } = useAppContext();
    const [categories, setCategories] = useState<any[]>([]);
    const [isLoading, setIsLoading] = useState(true);
    const [editingCategory, setEditingCategory] = useState<any>(null); // null, 'new', or category object

    const fetchCategories = useCallback(async () => {
        if (!supabaseClient) return;
        setIsLoading(true);
        const { data, error } = await supabaseClient.from('categories').select('*').order('name');
        if (error) console.error(error);
        else setCategories(data || []);
        setIsLoading(false);
    }, [supabaseClient]);

    useEffect(() => {
        fetchCategories();
    }, [fetchCategories]);

    const handleDelete = async (id: string) => {
        if (window.confirm(t('areYouSureDelete'))) {
            const { error: productError } = await supabaseClient.from('products').delete().eq('category_id', id);
            if (productError) {
                alert(`Could not delete products in category: ${productError.message}`);
                return;
            }
            const { error } = await supabaseClient.from('categories').delete().eq('id', id);
            if (error) alert(error.message);
            else fetchCategories();
        }
    };

    const CategoryForm = ({ category, onDone }: { category?: any, onDone: () => void }) => {
        const { t, supabaseClient } = useAppContext();
        const [name, setName] = useState(category?.name || '');
        const [imageUrl, setImageUrl] = useState(category?.image_url || '');
        const [isSaving, setIsSaving] = useState(false);
        
        const handleSubmit = async (e: React.FormEvent) => {
            e.preventDefault();
            setIsSaving(true);
            const categoryData = { name, image_url: imageUrl };
            const { error } = category?.id
                ? await supabaseClient.from('categories').update(categoryData).eq('id', category.id)
                : await supabaseClient.from('categories').insert([categoryData]);
            
            if (error) alert(error.message);
            else onDone();
            setIsSaving(false);
        };

        return (
            <form onSubmit={handleSubmit} className="space-y-4 p-4 glass-card rounded-lg mb-6">
                <h3 className="text-xl font-semibold text-primary">{category?.id ? t('editCategory') : t('addCategory')}</h3>
                <div>
                    <label className="block text-sm">{t('categoryName')}</label>
                    <input value={name} onChange={e => setName(e.target.value)} required className="w-full mt-1 input-style" />
                </div>
                <div>
                     <label className="block text-sm">{t('categoryImage')}</label>
                     <ImageUploader onUploadSuccess={setImageUrl} currentImageUrl={imageUrl} />
                </div>
                <div className="flex justify-end gap-2">
                    <button type="button" onClick={onDone} className="btn-secondary">{t('cancel')}</button>
                    <button type="submit" disabled={isSaving || !name} className="btn-primary">{isSaving ? t('loading') : t('save')}</button>
                </div>
            </form>
        );
    };

    return (
        <div>
            <h2 className="text-2xl font-bold text-primary mb-6">{t('manageCategories')}</h2>
            
            {editingCategory ? (
                <CategoryForm 
                    category={editingCategory === 'new' ? undefined : editingCategory} 
                    onDone={() => { setEditingCategory(null); fetchCategories(); }} 
                />
            ) : (
                <button onClick={() => setEditingCategory('new')} className="btn-primary mb-4">{t('addCategory')}</button>
            )}

            {isLoading ? <p>{t('loading')}</p> : (
                <div className="glass-card rounded-lg overflow-hidden">
                    <table className="w-full text-left">
                        <thead className="bg-white/10">
                            <tr>
                                <th className="p-4">{t('image')}</th>
                                <th className="p-4">{t('name')}</th>
                                <th className="p-4">{t('actions')}</th>
                            </tr>
                        </thead>
                        <tbody>
                            {categories.map(cat => (
                                <tr key={cat.id} className="border-t border-white/10">
                                    <td className="p-4"><img src={cat.image_url} alt={cat.name} className="h-12 w-12 object-cover rounded-md" /></td>
                                    <td className="p-4">{cat.name}</td>
                                    <td className="p-4 flex gap-2">
                                        <button onClick={() => setEditingCategory(cat)} className="btn-secondary text-sm">{t('edit')}</button>
                                        <button onClick={() => handleDelete(cat.id)} className="btn-danger text-sm">{t('delete')}</button>
                                    </td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                     {categories.length === 0 && <p className="p-4 text-center">{t('noCategoriesFound')}</p>}
                </div>
            )}
        </div>
    );
}

function ManageProducts() {
    const { t, supabaseClient } = useAppContext();
    const [products, setProducts] = useState<any[]>([]);
    const [categories, setCategories] = useState<any[]>([]);
    const [isLoading, setIsLoading] = useState(true);
    const [editingProduct, setEditingProduct] = useState<any>(null);

    const fetchData = useCallback(async () => {
        if (!supabaseClient) return;
        setIsLoading(true);
        const { data: prods, error: prodErr } = await supabaseClient.from('products').select('*, category:categories(name)').order('name');
        const { data: cats, error: catErr } = await supabaseClient.from('categories').select('*').order('name');
        
        if (prodErr) console.error(prodErr); else setProducts(prods || []);
        if (catErr) console.error(catErr); else setCategories(cats || []);
        
        setIsLoading(false);
    }, [supabaseClient]);

    useEffect(() => {
        fetchData();
    }, [fetchData]);

    const handleDelete = async (id: string) => {
        if (window.confirm(t('areYouSureDelete'))) {
            const { error } = await supabaseClient.from('products').delete().eq('id', id);
            if (error) alert(error.message);
            else fetchData();
        }
    };

    const ProductForm = ({ product, onDone }: { product?: any, onDone: () => void }) => {
        const { t, supabaseClient, settings } = useAppContext();
        const [name, setName] = useState(product?.name || '');
        const [price, setPrice] = useState(product?.price || '');
        const [description, setDescription] = useState(product?.description || '');
        const [categoryId, setCategoryId] = useState(product?.category_id || '');
        const [imageUrl, setImageUrl] = useState(product?.image_url || '');
        const [variants, setVariants] = useState(product?.variants || [{ name: '', values: '' }]);
        const [isSaving, setIsSaving] = useState(false);
        const [isGenerating, setIsGenerating] = useState(false);

        const handleGenerateDescription = async () => {
            if (!name) {
                alert('Please enter a product name first.');
                return;
            }
            if (!settings.openrouterApiKey) {
                alert('Please set your OpenRouter API key in the settings.');
                return;
            }
            setIsGenerating(true);
            try {
                const prompt = `Write a compelling e-commerce product description for: ${name}. Category: ${categories.find(c => c.id === categoryId)?.name || 'N/A'}. Keep it concise, engaging, and under 100 words.`;
                const response = await fetch("https://openrouter.ai/api/v1/chat/completions", {
                    method: "POST",
                    headers: {
                        "Authorization": `Bearer ${settings.openrouterApiKey}`,
                        "Content-Type": "application/json"
                    },
                    body: JSON.stringify({
                        "model": settings.openrouterModel,
                        "messages": [
                            { "role": "user", "content": prompt }
                        ]
                    })
                });
                if (!response.ok) {
                    throw new Error(`OpenRouter API error: ${response.statusText}`);
                }
                const data = await response.json();
                const text = data.choices[0].message.content;
                if (text) {
                    setDescription(text);
                } else {
                     throw new Error('AI did not return a description.');
                }
            } catch (error) {
                console.error("Error generating description:", error);
                alert(`Failed to generate description. Check console for details.`);
            } finally {
                setIsGenerating(false);
            }
        };

        const handleVariantChange = (index, field, value) => {
            const newVariants = [...variants];
            newVariants[index][field] = value;
            setVariants(newVariants);
        };
        const addVariant = () => setVariants([...variants, { name: '', values: '' }]);
        const removeVariant = (index) => setVariants(variants.filter((_, i) => i !== index));

        const handleSubmit = async (e: React.FormEvent) => {
            e.preventDefault();
            setIsSaving(true);
            const productData = { 
                name, 
                price: parseFloat(price), 
                description, 
                category_id: categoryId, 
                image_url: imageUrl,
                variants: variants.filter(v => v.name && v.values) // Filter out empty variants
            };

            const { error } = product?.id
                ? await supabaseClient.from('products').update(productData).eq('id', product.id)
                : await supabaseClient.from('products').insert([productData]);

            if (error) alert(error.message);
            else onDone();
            setIsSaving(false);
        };

        return (
            <form onSubmit={handleSubmit} className="space-y-4 p-4 glass-card rounded-lg mb-6">
                <h3 className="text-xl font-semibold text-primary">{product?.id ? t('editProduct') : t('addProduct')}</h3>
                
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div><label>{t('productName')}</label><input value={name} onChange={e => setName(e.target.value)} required className="w-full mt-1 input-style" /></div>
                    <div><label>{t('productPrice')}</label><input type="number" step="0.01" value={price} onChange={e => setPrice(e.target.value)} required className="w-full mt-1 input-style" /></div>
                    <div>
                        <label>{t('productCategory')}</label>
                        <select value={categoryId} onChange={e => setCategoryId(e.target.value)} required className="w-full mt-1 input-style">
                            <option value="">{t('selectCategory')}</option>
                            {categories.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                        </select>
                    </div>
                    <div><label>{t('productImage')}</label><ImageUploader onUploadSuccess={setImageUrl} currentImageUrl={imageUrl} /></div>
                </div>

                <div>
                    <label>{t('productDescription')}</label>
                    <div className="relative">
                        <textarea value={description} onChange={e => setDescription(e.target.value)} rows={4} className="w-full mt-1 input-style pr-28"></textarea>
                        <button type="button" onClick={handleGenerateDescription} disabled={isGenerating} className="absolute top-2 right-2 btn-secondary text-xs">{isGenerating ? t('generating') : t('generateDescription')}</button>
                    </div>
                </div>

                <div>
                    <h4 className="font-semibold mb-2">{t('productVariants')}</h4>
                    {variants.map((variant, index) => (
                        <div key={index} className="flex gap-2 mb-2 items-center">
                            <input value={variant.name} onChange={e => handleVariantChange(index, 'name', e.target.value)} placeholder={t('variantName')} className="input-style flex-1" />
                            <input value={variant.values} onChange={e => handleVariantChange(index, 'values', e.target.value)} placeholder="e.g., Red,Green,Blue" className="input-style flex-1" />
                            <button type="button" onClick={() => removeVariant(index)} className="btn-danger p-2">X</button>
                        </div>
                    ))}
                    <button type="button" onClick={addVariant} className="btn-secondary text-sm">{t('addVariant')}</button>
                </div>

                <div className="flex justify-end gap-2">
                    <button type="button" onClick={onDone} className="btn-secondary">{t('cancel')}</button>
                    <button type="submit" disabled={isSaving || !name || !price || !categoryId} className="btn-primary">{isSaving ? t('loading') : t('save')}</button>
                </div>
            </form>
        );
    };

    return (
        <div>
            <h2 className="text-2xl font-bold text-primary mb-6">{t('manageProducts')}</h2>

            {editingProduct ? (
                <ProductForm product={editingProduct === 'new' ? undefined : editingProduct} onDone={() => { setEditingProduct(null); fetchData(); }} />
            ) : (
                <button onClick={() => setEditingProduct('new')} disabled={categories.length === 0} className="btn-primary mb-4 disabled:opacity-50">{categories.length === 0 ? t('noCategoriesFound') : t('addProduct')}</button>
            )}

            {isLoading ? <p>{t('loading')}</p> : (
                 <div className="glass-card rounded-lg overflow-x-auto">
                    <table className="w-full text-left whitespace-nowrap">
                        <thead className="bg-white/10"><tr>
                            <th className="p-4">{t('image')}</th><th className="p-4">{t('name')}</th>
                            <th className="p-4">{t('price')}</th><th className="p-4">{t('category')}</th><th className="p-4">{t('actions')}</th>
                        </tr></thead>
                        <tbody>
                            {products.map(p => (
                                <tr key={p.id} className="border-t border-white/10">
                                    <td className="p-4"><img src={p.image_url} alt={p.name} className="h-12 w-12 object-cover rounded-md" /></td>
                                    <td className="p-4">{p.name}</td>
                                    <td className="p-4">${p.price}</td>
                                    <td className="p-4">{p.category?.name || 'N/A'}</td>
                                    <td className="p-4 flex gap-2">
                                        <button onClick={() => setEditingProduct(p)} className="btn-secondary text-sm">{t('edit')}</button>
                                        <button onClick={() => handleDelete(p.id)} className="btn-danger text-sm">{t('delete')}</button>
                                    </td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                    {products.length === 0 && <p className="p-4 text-center">{t('noProductsFound')}</p>}
                </div>
            )}
        </div>
    );
}

function ManageStoreIdentity() {
    const { t, settings, updateSettings } = useAppContext();
    const [localSettings, setLocalSettings] = useState(settings);

    const handleChange = (e: React.ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
        const { name, value, type } = e.target;
        const isCheckbox = type === 'checkbox';
        const checked = (e.target as HTMLInputElement).checked;
        setLocalSettings(prev => ({ ...prev, [name]: isCheckbox ? checked : value }));
    };

    const handleSave = () => {
        updateSettings(localSettings);
        alert('Settings saved!');
    };
    
    return (
        <div className="space-y-6">
            <h2 className="text-2xl font-bold text-primary">{t('identityAndAds')}</h2>
            <div className="glass-card p-6 rounded-lg space-y-4">
                <h3 className="text-xl font-semibold">{t('storeIdentity')}</h3>
                <div><label className="block text-sm">{t('storeName')}</label><input name="storeName" value={localSettings.storeName} onChange={handleChange} className="w-full mt-1 input-style" /></div>
                <div><label className="block text-sm">{t('storeProfileImage')}</label><ImageUploader currentImageUrl={localSettings.storeProfileImageUrl} onUploadSuccess={(url) => setLocalSettings(p => ({...p, storeProfileImageUrl: url}))} /></div>
            </div>
            <div className="glass-card p-6 rounded-lg space-y-4">
                <h3 className="text-xl font-semibold">{t('ads')}</h3>
                <div><label className="block text-sm">{t('adMediaUrl')}</label><input name="adMediaUrl" value={localSettings.adMediaUrl} onChange={handleChange} className="w-full mt-1 input-style" /></div>
                <div>
                    <label className="block text-sm">{t('adMediaType')}</label>
                    <select name="adMediaType" value={localSettings.adMediaType} onChange={handleChange} className="w-full mt-1 input-style">
                        <option value="image">{t('imageType')}</option>
                        <option value="video">{t('videoType')}</option>
                    </select>
                </div>
                {localSettings.adMediaType === 'video' && (
                    <div className="space-y-2">
                        <label className="flex items-center gap-2"><input type="checkbox" name="adVideoAutoplay" checked={localSettings.adVideoAutoplay} onChange={handleChange} />{t('videoAutoplay')}</label>
                        <label className="flex items-center gap-2"><input type="checkbox" name="adVideoLoop" checked={localSettings.adVideoLoop} onChange={handleChange} />{t('videoLoop')}</label>
                        <label className="flex items-center gap-2"><input type="checkbox" name="adVideoMuted" checked={localSettings.adVideoMuted} onChange={handleChange} />{t('videoMuted')}</label>
                    </div>
                )}
            </div>
             <div className="glass-card p-6 rounded-lg space-y-4">
                <h3 className="text-xl font-semibold">{t('cloudinarySettings')}</h3>
                 <div><label className="block text-sm">{t('cloudinaryCloudName')}</label><input name="cloudinaryCloudName" value={localSettings.cloudinaryCloudName} onChange={handleChange} className="w-full mt-1 input-style" /></div>
                 <div><label className="block text-sm">{t('cloudinaryUploadPreset')}</label><input name="cloudinaryUploadPreset" value={localSettings.cloudinaryUploadPreset} onChange={handleChange} className="w-full mt-1 input-style" /></div>
            </div>
             <div className="glass-card p-6 rounded-lg space-y-4">
                <h3 className="text-xl font-semibold">{t('openrouterSettings')}</h3>
                 <div><label className="block text-sm">{t('openrouterApiKey')}</label><input name="openrouterApiKey" type="password" value={localSettings.openrouterApiKey} onChange={handleChange} className="w-full mt-1 input-style" /></div>
                 <div><label className="block text-sm">{t('openrouterModel')}</label><input name="openrouterModel" value={localSettings.openrouterModel} onChange={handleChange} className="w-full mt-1 input-style" /></div>
            </div>
            <button onClick={handleSave} className="btn-primary">{t('saveSettings')}</button>
        </div>
    );
}

function ManageWhatsApp() {
     const { t, settings, updateSettings } = useAppContext();
    const [localSettings, setLocalSettings] = useState(settings);

    const handleChange = (e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement>) => {
        setLocalSettings(prev => ({ ...prev, [e.target.name]: e.target.value }));
    };

    const handleSave = () => {
        updateSettings(localSettings);
        alert('Settings saved!');
    };
    return (
         <div className="space-y-6">
            <h2 className="text-2xl font-bold text-primary">{t('whatsapp')}</h2>
            <div className="glass-card p-6 rounded-lg space-y-4">
                <div><label className="block text-sm">{t('whatsappNumber')}</label><input name="whatsappNumber" value={localSettings.whatsappNumber} onChange={handleChange} className="w-full mt-1 input-style" placeholder="+1234567890" /></div>
                <div><label className="block text-sm">{t('whatsappMessage')}</label><textarea name="whatsappMessage" value={localSettings.whatsappMessage} onChange={handleChange} rows={5} className="w-full mt-1 input-style"></textarea>
                <p className="text-xs text-white/60 mt-1">Placeholders: [ITEMS], [TOTAL], [STORE_NAME]</p>
                </div>
            </div>
            <button onClick={handleSave} className="btn-primary">{t('saveSettings')}</button>
        </div>
    );
}

function Analytics() {
    const { t, supabaseClient } = useAppContext();
    const salesChartRef = useRef(null);
    const productsChartRef = useRef(null);

    useEffect(() => {
        if (!Chart) return;
        const mockSalesData = {
            labels: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'],
            datasets: [{ label: t('sales'), data: [12, 19, 3, 5, 2, 3], backgroundColor: 'rgba(54, 162, 235, 0.5)', borderColor: 'rgba(54, 162, 235, 1)', borderWidth: 1 }]
        };
        const mockProductsData = {
            labels: ['Product A', 'Product B', 'Product C', 'Product D'],
            datasets: [{ label: t('sales'), data: [300, 50, 100, 40], backgroundColor: ['#FF6384', '#36A2EB', '#FFCE56', '#4BC0C0'] }]
        };
        let salesChart: any, productsChart: any;
        if (salesChartRef.current) {
            salesChart = new Chart(salesChartRef.current, { type: 'line', data: mockSalesData, options: { scales: { y: { beginAtZero: true } } } });
        }
        if (productsChartRef.current) {
            productsChart = new Chart(productsChartRef.current, { type: 'pie', data: mockProductsData });
        }
        return () => {
            salesChart?.destroy();
            productsChart?.destroy();
        };
    }, [t]);
    
    const handleExport = async () => {
        const { data: products, error: pError } = await supabaseClient.from('products').select('*');
        const { data: categories, error: cError } = await supabaseClient.from('categories').select('*');
        if (pError || cError) { alert('Failed to fetch data for export.'); return; }

        const wb = XLSX.utils.book_new();
        const wsProducts = XLSX.utils.json_to_sheet(products);
        const wsCategories = XLSX.utils.json_to_sheet(categories);
        XLSX.utils.book_append_sheet(wb, wsProducts, "Products");
        XLSX.utils.book_append_sheet(wb, wsCategories, "Categories");
        XLSX.writeFile(wb, "EStore_Export.xlsx");
    };

    const handleBackup = async () => {
         const { data: products } = await supabaseClient.from('products').select('*');
         const { data: categories } = await supabaseClient.from('categories').select('*');
         const backupData = JSON.stringify({ products, categories }, null, 2);
         const blob = new Blob([backupData], { type: 'application/json' });
         const url = URL.createObjectURL(blob);
         const a = document.createElement('a');
         a.href = url;
         a.download = 'EStore_Backup.json';
         a.click();
         URL.revokeObjectURL(url);
    };

    const handleRestore = () => {
        const input = document.createElement('input');
        input.type = 'file';
        input.accept = '.json';
        input.onchange = (e: any) => {
            const file = e.target.files[0];
            if (file) {
                const reader = new FileReader();
                reader.onload = async (event) => {
                    try {
                        const data = JSON.parse(event.target.result as string);
                        if (!data.products || !data.categories) throw new Error('Invalid backup file');
                        if (!window.confirm(t('restoreWarning'))) return;
                        // In a real app, do this in a transaction
                        await supabaseClient.from('products').delete().neq('id', '00000000-0000-0000-0000-000000000000');
                        await supabaseClient.from('categories').delete().neq('id', '00000000-0000-0000-0000-000000000000');
                        await supabaseClient.from('categories').insert(data.categories);
                        await supabaseClient.from('products').insert(data.products);
                        alert(t('restoreSuccess'));
                        window.location.reload();
                    } catch (err) {
                        alert(t('restoreFailed'));
                        console.error(err);
                    }
                };
                reader.readAsText(file);
            }
        };
        input.click();
    };

    return (
        <div className="space-y-8">
            <h2 className="text-2xl font-bold text-primary print:text-black">{t('analytics')}</h2>
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-8 print:grid-cols-1">
                <div className="glass-card p-6 rounded-lg print:shadow-none print:border"><h3 className="font-semibold mb-4">{t('salesOverTime')}</h3><canvas ref={salesChartRef}></canvas></div>
                <div className="glass-card p-6 rounded-lg print:shadow-none print:border"><h3 className="font-semibold mb-4">{t('topProducts')}</h3><canvas ref={productsChartRef}></canvas></div>
            </div>
            <div>
                 <h2 className="text-2xl font-bold text-primary mb-6 no-print">{t('dataManagement')}</h2>
                 <div className="flex gap-4 no-print">
                     <button onClick={handleExport} className="btn-secondary">{t('exportToExcel')}</button>
                     <button onClick={handleBackup} className="btn-secondary">{t('backupData')}</button>
                     <button onClick={handleRestore} className="btn-danger">{t('restoreData')}</button>
                     <button onClick={() => window.print()} className="btn-secondary">{t('printReport')}</button>
                 </div>
            </div>
        </div>
    );
}


// --- Storefront Modals ---

function ProductDetailModal({ product, onClose }: { product: any, onClose: () => void }) {
    const { t, addToCart } = useAppContext();
    const [quantity, setQuantity] = useState(1);
    const [selectedVariants, setSelectedVariants] = useState<{ [key: string]: string }>({});
    const [showToast, setShowToast] = useState(false);

    const handleAddToCart = () => {
        // Check if all variants are selected
        if (product.variants?.length > 0 && Object.keys(selectedVariants).length !== product.variants.length) {
            alert(t('selectOptions'));
            return;
        }
        addToCart(product, quantity, selectedVariants);
        setShowToast(true);
        setTimeout(() => setShowToast(false), 2000);
        setTimeout(() => onClose(), 500);
    };

    return (
        <Modal title={product.name} onClose={onClose}>
            <div className="space-y-4">
                <img src={product.image_url} alt={product.name} className="w-full h-64 object-cover rounded-lg" />
                <p className="text-2xl font-bold text-primary">${product.price}</p>
                <p className="text-white/80">{product.description}</p>
                
                {product.variants?.map((variant: any) => (
                    <div key={variant.name}>
                        <label className="font-semibold">{variant.name}</label>
                        <div className="flex gap-2 mt-1">
                            {variant.values.split(',').map((value: string) => (
                                <button
                                    key={value}
                                    onClick={() => setSelectedVariants(prev => ({ ...prev, [variant.name]: value }))}
                                    className={`px-3 py-1 rounded-full text-sm border-2 ${selectedVariants[variant.name] === value ? 'border-primary bg-primary/20' : 'border-white/20'}`}
                                >
                                    {value}
                                </button>
                            ))}
                        </div>
                    </div>
                ))}

                <div className="flex items-center gap-4">
                    <label>{t('quantity')}</label>
                    <input type="number" value={quantity} onChange={e => setQuantity(Math.max(1, parseInt(e.target.value)))} className="input-style w-20 text-center" />
                </div>
                <button onClick={handleAddToCart} className="w-full btn-primary">{t('addToCart')}</button>
                {showToast && <div className="fixed bottom-5 right-5 glass-card p-3 rounded-lg text-primary">{t('itemAddedToCart')}</div>}
            </div>
        </Modal>
    );
}

function ShoppingCartModal({ onClose }: { onClose: () => void }) {
    const { t, settings, cart, removeFromCart, updateCartQuantity } = useAppContext();
    const total = cart.reduce((sum, item) => sum + item.product.price * item.quantity, 0).toFixed(2);
    
    const createWhatsAppMessage = () => {
        let itemsText = cart.map(item => {
            const variantText = Object.entries(item.selectedVariants).map(([key, val]) => `${key}: ${val}`).join(', ');
            return `${item.quantity} x ${item.product.name}${variantText ? ` (${variantText})` : ''} - $${(item.product.price * item.quantity).toFixed(2)}`;
        }).join('\n');

        const baseMessage = settings.whatsappMessage || `${t('orderMessageIntro')} [STORE_NAME]:\n\n[ITEMS]\n\nTotal: $[TOTAL]`;
        const message = baseMessage
            .replace('[ITEMS]', itemsText)
            .replace('[TOTAL]', total)
            .replace('[STORE_NAME]', settings.storeName);

        return encodeURIComponent(message);
    };

    return (
        <Modal title={t('shoppingCart')} onClose={onClose}>
            {cart.length === 0 ? (
                <p>{t('emptyCart')}</p>
            ) : (
                <div className="space-y-4">
                    {cart.map(item => (
                        <div key={item.id} className="flex items-center gap-4">
                            <img src={item.product.image_url} alt={item.product.name} className="w-16 h-16 object-cover rounded-md" />
                            <div className="flex-grow">
                                <p className="font-semibold">{item.product.name}</p>
                                <p className="text-xs text-white/60">{Object.values(item.selectedVariants).join(', ')}</p>
                                <p className="text-sm text-primary">${item.product.price}</p>
                            </div>
                            <div className="flex items-center gap-2">
                                <input 
                                    type="number" 
                                    value={item.quantity} 
                                    onChange={(e) => updateCartQuantity(item.id, parseInt(e.target.value))}
                                    className="input-style w-16 text-center"
                                />
                                <button onClick={() => removeFromCart(item.id)} className="btn-danger p-2 text-xs">X</button>
                            </div>
                        </div>
                    ))}
                    <div className="border-t border-white/20 pt-4 text-right">
                        <p className="text-lg">{t('total')}: <span className="font-bold text-primary">${total}</span></p>
                    </div>
                    <a 
                        href={`https://wa.me/${settings.whatsappNumber}?text=${createWhatsAppMessage()}`} 
                        target="_blank" 
                        rel="noopener noreferrer"
                        className={`w-full text-center block btn-primary ${!settings.whatsappNumber ? 'opacity-50 cursor-not-allowed' : ''}`}
                    >
                        {t('orderViaWhatsApp')}
                    </a>
                </div>
            )}
        </Modal>
    );
}


// --- App Initialization ---
const root = ReactDOM.createRoot(document.getElementById('root') as HTMLElement);
root.render(
    <StrictMode>
        <App />
    </StrictMode>
);