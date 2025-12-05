const express = require("express");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");
const cors = require("cors");
const multer = require("multer");
const session = require("express-session");
const bcrypt = require("bcrypt");

// Создаем папки если нет
const uploadsDir = path.join(__dirname, "uploads");
const publicDir = path.join(__dirname, "public");
const dataDir = path.join(__dirname, "data");

[uploadsDir, publicDir, dataDir].forEach((dir) => {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
    console.log(`📁 Создана папка: ${dir}`);
  }
});

// Файл для хранения пользователей
const usersFilePath = path.join(dataDir, "users.json");

// Файл для конфигурации CORS
const corsConfigPath = path.join(__dirname, "cors-config.json");

// Инициализация файла пользователей
const initializeUsersFile = () => {
  if (!fs.existsSync(usersFilePath)) {
    const defaultUsers = [
      {
        id: 1,
        username: "admin",
        password: bcrypt.hashSync("admin123", 10),
        email: "admin@example.com",
        role: "admin",
        createdAt: new Date().toISOString(),
        lastLogin: null,
      },
      {
        id: 2,
        username: "user",
        password: bcrypt.hashSync("user123", 10),
        email: "user@example.com",
        role: "user",
        createdAt: new Date().toISOString(),
        lastLogin: null,
      },
    ];

    fs.writeFileSync(
      usersFilePath,
      JSON.stringify(defaultUsers, null, 2),
      "utf8"
    );
    console.log(`✅ Создан файл пользователей: ${usersFilePath}`);
    console.log(`🔑 Логин администратора: admin / admin123`);
    console.log(`🔑 Логин пользователя: user / user123`);
  }
};

// Инициализация файла конфигурации CORS
const initializeCorsConfig = () => {
  if (!fs.existsSync(corsConfigPath)) {
    const defaultCorsConfig = {
      allowedOrigins: [
      ],
      protectedRoutes: [
        "/api/upload",
        "/api/weeks/set-current",
        "/api/weeks/:weekId",
      ],
      authenticatedRoutes: [
        "/admin",
        "/dashboard",
        "/upload",
        "/weeks",
        "/api/users",
      ],
      publicRoutes: [
        "/login",
        "/api/auth/login",
        "/api/auth/check",
        "/api/auth/logout",
        "/api/health",
        "/api/schedule",
        "/api/schedule/class/",
        "/api/teachers/search",
        "/api/teachers/",
        "/api/teachers/list",
        "/api/classes/list",
        "/api/lists",
        "/api/info",
        "/api/last-update",
        "/api/schedule/day/",
        "/api/teachers/schedule",
        "/api/teachers/stats",
        "/api/raw",
        "/api/weeks",
        "/api/weeks/",
        "/api/schedule/week/",
        "/api/schedule/current",
        "/api/weeks/info",
        "/api/weeks/:weekId/info",
        "/api/config/cors",
      ],
      sessionSettings: {
        name: "schedule.sid",
        secret: "schedule-app-secret-key-2024",
        resave: false,
        saveUninitialized: false,
        cookie: {
          secure: false,
          httpOnly: true,
          sameSite: process.env.NODE_ENV === "production" ? "none" : "lax",
          maxAge: 20 * 60 * 1000,
        },
      },
      corsSettings: {
        credentials: true,
        methods: ["GET", "POST", "PUT", "DELETE", "OPTIONS", "PATCH"],
        allowedHeaders: [
          "Content-Type",
          "Authorization",
          "X-Requested-With",
          "Accept",
          "Origin",
          "Access-Control-Request-Method",
          "Access-Control-Request-Headers",
          "Cookie",
          "X-CSRF-Token",
        ],
        exposedHeaders: [
          "Content-Range",
          "X-Content-Range",
          "Set-Cookie",
          "X-Total-Count",
        ],
        maxAge: 86400,
      },
    };

    fs.writeFileSync(
      corsConfigPath,
      JSON.stringify(defaultCorsConfig, null, 2),
      "utf8"
    );
    console.log(`✅ Создан файл конфигурации CORS: ${corsConfigPath}`);
  }
};

// Загрузка конфигурации CORS
const loadCorsConfig = () => {
  try {
    if (fs.existsSync(corsConfigPath)) {
      const configData = fs.readFileSync(corsConfigPath, "utf8");
      return JSON.parse(configData);
    } else {
      initializeCorsConfig();
      return loadCorsConfig();
    }
  } catch (error) {
    console.error("❌ Ошибка загрузки конфигурации CORS:", error);
    initializeCorsConfig();
    return loadCorsConfig();
  }
};

const corsConfig = loadCorsConfig();

initializeUsersFile();

// Функции для работы с пользователями
const readUsers = () => {
  try {
    const data = fs.readFileSync(usersFilePath, "utf8");
    return JSON.parse(data);
  } catch (error) {
    console.error("❌ Ошибка чтения файла пользователей:", error);
    return [];
  }
};

const findUserByUsername = (username) => {
  const users = readUsers();
  return users.find((u) => u.username.toLowerCase() === username.toLowerCase());
};

const authenticateUser = (username, password) => {
  const user = findUserByUsername(username);

  if (user && bcrypt.compareSync(password, user.password)) {
    user.lastLogin = new Date().toISOString();
    fs.writeFileSync(
      usersFilePath,
      JSON.stringify(readUsers(), null, 2),
      "utf8"
    );

    return {
      id: user.id,
      username: user.username,
      email: user.email,
      role: user.role,
      createdAt: user.createdAt,
      lastLogin: user.lastLogin,
    };
  }

  return null;
};

// Настройка загрузки файлов
const storage = multer.diskStorage({
  destination: function (req, file, cb) {
    cb(null, uploadsDir);
  },
  filename: function (req, file, cb) {
    const tempFileName = "schedule_temp_" + Date.now() + ".xlsx";
    cb(null, tempFileName);
  },
});

const fileFilter = (req, file, cb) => {
  const allowedTypes = [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "application/vnd.ms-excel",
  ];

  const allowedExtensions = [".xlsx", ".xls"];
  const fileExtension = path.extname(file.originalname).toLowerCase();

  if (
    allowedTypes.includes(file.mimetype) ||
    allowedExtensions.includes(fileExtension)
  ) {
    cb(null, true);
  } else {
    cb(new Error("Разрешены только Excel файлы (.xlsx, .xls)"), false);
  }
};

// Функция для правильной конвертации имен классов
const convertClassForTeacher = (className) => {
  if (!className) return "";

  const trimmed = className.replace(/\s+/g, "").trim();

  if (!trimmed) return "";

  const firstLetterMap = {
    А: "A", а: "a", Б: "B", б: "b", В: "V", в: "v", Г: "G", г: "g",
    К: "K", к: "k", Д: "D", д: "d", Е: "E", е: "e", Ж: "J", ж: "j",
    З: "Z", з: "z", И: "I", и: "i", Л: "L", л: "l", М: "M", м: "m",
    Н: "N", н: "n", О: "O", о: "o", П: "P", п: "p", Р: "R", р: "r",
    С: "S", с: "s", Т: "T", т: "t", У: "U", у: "u", Ф: "F", ф: "f",
    Х: "H", х: "h", Ц: "C", ц: "c", Ч: "CH", ч: "ch", Ш: "SH", ш: "sh",
    Щ: "SCH", щ: "sch", Ы: "Y", ы: "y", Э: "E", э: "e", Ю: "YU", ю: "yu",
    Я: "YA", я: "ya",
  };

  const numberMatch = trimmed.match(/^(\d+)/);
  if (!numberMatch) {
    if (trimmed.length === 1) {
      return firstLetterMap[trimmed] || trimmed;
    }
    return trimmed;
  }

  const numberPart = numberMatch[1];
  const letterPart = trimmed.substring(numberMatch[0].length);

  if (!letterPart) {
    return numberPart;
  }

  const firstLetter = letterPart[0];

  if (/[A-Za-z]/.test(firstLetter)) {
    return numberPart + firstLetter.toUpperCase();
  }

  const latinLetter = firstLetterMap[firstLetter] || firstLetter;
  return numberPart + latinLetter;
};

const convertClassName = (className) => {
  return convertClassForTeacher(className);
};

const upload = multer({
  storage: storage,
  fileFilter: fileFilter,
  limits: {
    fileSize: 10 * 1024 * 1024,
  },
});

// Создаем приложение Express
const app = express();
const PORT = 5000;

// ========================================
// УПРОЩЕННЫЕ ФУНКЦИИ ДЛЯ ПРОВЕРКИ ДОСТУПА
// ========================================

const isPublicRoute = (path) => {
  // Сначала проверяем точные совпадения
  if (corsConfig.publicRoutes.includes(path)) {
    return true;
  }
  
  // Проверяем префиксы с /
  for (const route of corsConfig.publicRoutes) {
    if (route.endsWith('/') && path.startsWith(route)) {
      return true;
    }
  }
  
  // Проверяем параметризованные маршруты
  for (const route of corsConfig.publicRoutes) {
    if (route.includes(':weekId/info') && path.includes('/info')) {
      const routeWithoutParam = route.replace(':weekId', '');
      const pathWithoutParam = path.substring(0, path.lastIndexOf('/info') + 5);
      if (pathWithoutParam.endsWith('/info')) {
        return true;
      }
    }
    
    if (route.includes(':weekId') && !route.includes('/info')) {
      const baseRoute = route.replace(':weekId', '');
      if (path.startsWith(baseRoute) && path.length > baseRoute.length) {
        const remaining = path.substring(baseRoute.length);
        if (remaining && !remaining.includes('/')) {
          return true;
        }
      }
    }
    
    if (route.includes(':teacherName') || route.includes(':className') || route.includes(':dayName')) {
      const baseRoute = route.substring(0, route.lastIndexOf('/:'));
      if (path.startsWith(baseRoute + '/') && path.length > baseRoute.length + 1) {
        return true;
      }
    }
  }
  
  return false;
};

const isProtectedRoute = (path, method) => {
  // Проверяем точные совпадения
  if (method === 'POST' && path === '/api/upload') {
    return true;
  }
  
  if (method === 'POST' && path === '/api/weeks/set-current') {
    return true;
  }
  
  // Проверяем DELETE /api/weeks/:weekId
  if (method === 'DELETE' && path.startsWith('/api/weeks/')) {
    const parts = path.split('/');
    if (parts.length === 4 && parts[0] === '' && parts[1] === 'api' && parts[2] === 'weeks') {
      const weekId = parts[3];
      if (weekId && weekId !== '') {
        return true;
      }
    }
  }
  
  return false;
};

const isStaticFile = (path) => {
  return /\.(css|js|png|jpg|jpeg|gif|ico|svg|woff|woff2|ttf|eot|map|html)$/.test(path);
};

// ========================================
// MIDDLEWARE ДЛЯ ПРОВЕРКИ ДОСТУПА
// ========================================

const requireAdmin = (req, res, next) => {
  if (!req.session.user) {
    return res.status(401).json({
      success: false,
      error: "Требуется авторизация",
    });
  }
  
  if (req.session.user.role !== "admin") {
    console.warn(`🚫 Пользователь ${req.session.user.username} (роль: ${req.session.user.role}) попытался получить доступ к административному функционалу`);
    
    return res.status(403).json({
      success: false,
      error: "Доступ запрещен. Требуется роль администратора.",
      userRole: req.session.user.role,
      requiredRole: "admin",
    });
  }
  
  next();
};

// ========================================
// НАСТРОЙКА СЕССИЙ И CORS
// ========================================
const sessionMiddleware = session(corsConfig.sessionSettings);
app.use(sessionMiddleware);

const corsOptions = {
  origin: function (origin, callback) {
    if (!origin) {
      return callback(null, true);
    }

    if (process.env.NODE_ENV !== "production") {
      return callback(null, true);
    }

    const allowedOrigins = corsConfig.allowedOrigins;
    
    const isAllowed = allowedOrigins.some((allowedOrigin) => {
      if (allowedOrigin === origin) return true;
      
      if (allowedOrigin.startsWith("*.")) {
        const domain = allowedOrigin.slice(2);
        return origin.endsWith(domain);
      }
      
      return false;
    });

    if (isAllowed) {
      callback(null, true);
    } else {
      console.warn(`🚫 CORS заблокирован для origin: ${origin}`);
      callback(new Error(`CORS заблокирован для домена: ${origin}. Разрешены: ${allowedOrigins.join(", ")}`));
    }
  },
  ...corsConfig.corsSettings,
};

// Применяем CORS middleware
app.use(cors(corsOptions));

// Обработка OPTIONS запросов
app.options(/.*/, cors(corsOptions));

app.use((err, req, res, next) => {
  if (err instanceof SyntaxError && err.status === 400 && "body" in err) {
    return res.status(400).json({
      success: false,
      error: "Неверный формат JSON в теле запроса",
    });
  }
  next();
});

app.use(express.json({ limit: "10mb" }));
app.use(express.urlencoded({ extended: true, limit: "10mb" }));
app.use(express.static(publicDir));

// ========================================
// ХРАНИЛИЩЕ РАСПИСАНИЙ ПО НЕДЕЛЯМ
// ========================================

let schedulesStorage = {
  currentWeek: null,
  weeks: {},
};

const schedulesFilePath = path.join(dataDir, "schedules.json");

const loadSchedulesFromFile = () => {
  try {
    if (fs.existsSync(schedulesFilePath)) {
      const data = fs.readFileSync(schedulesFilePath, "utf8");
      schedulesStorage = JSON.parse(data);
      console.log(
        `✅ Загружены расписания: ${
          Object.keys(schedulesStorage.weeks).length
        } недель`
      );
    } else {
      console.log("📭 Файл расписаний не найден, создаем новый");
      saveSchedulesToFile();
    }
  } catch (error) {
    console.error("❌ Ошибка загрузки расписаний:", error);
    schedulesStorage = {
      currentWeek: null,
      weeks: {},
    };
  }
};

const saveSchedulesToFile = () => {
  try {
    fs.writeFileSync(
      schedulesFilePath,
      JSON.stringify(schedulesStorage, null, 2),
      "utf8"
    );
    console.log(`💾 Расписания сохранены в файл`);
  } catch (error) {
    console.error("❌ Ошибка сохранения расписаний:", error);
  }
};

loadSchedulesFromFile();

// ========================================
// ПОЛНЫЕ ФУНКЦИИ ДЛЯ РАБОТЫ С EXCEL
// ========================================

const extractTeachersAndClasses = (filePath) => {
  try {
    if (!fs.existsSync(filePath)) {
      return {
        success: false,
        error: "Файл не найден",
      };
    }

    const workbook = XLSX.readFile(filePath);
    const sheetNames = workbook.SheetNames;

    const listsSheetName = sheetNames.find(
      (sheet) =>
        sheet.trim() === "Списки" ||
        sheet.trim() === "списки" ||
        sheet.trim() === "SPISKI" ||
        sheet.trim() === "Spiski"
    );

    if (!listsSheetName) {
      return {
        success: false,
        error: "Лист 'Списки' не найден в файле",
        availableSheets: sheetNames,
      };
    }

    const worksheet = workbook.Sheets[listsSheetName];
    const rawData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    if (!rawData || rawData.length === 0) {
      return {
        success: false,
        error: "Лист 'Списки' пуст или содержит некорректные данные",
      };
    }

    let teachersColumnIndex = -1;
    let classesColumnIndex = -1;

    if (rawData.length > 0) {
      const headers = rawData[0];
      const headerStrings = headers.map((h) => (h ? h.toString().trim() : ""));

      teachersColumnIndex = headerStrings.findIndex(
        (header) => header && header.includes("УЧИТЕЛЕЙ")
      );

      classesColumnIndex = headerStrings.findIndex(
        (header) => header && header.includes("КЛАССОВ")
      );

      if (teachersColumnIndex === -1) {
        teachersColumnIndex = headerStrings.findIndex(
          (header) => header && header.toLowerCase().includes("учител")
        );
      }

      if (classesColumnIndex === -1) {
        classesColumnIndex = headerStrings.findIndex(
          (header) => header && header.toLowerCase().includes("класс")
        );
      }
    }

    const teachersData = [];
    const classesData = [];

    if (teachersColumnIndex !== -1) {
      for (let i = 1; i < rawData.length; i++) {
        const row = rawData[i] || [];
        const teacherName = row[teachersColumnIndex]
          ? row[teachersColumnIndex].toString().trim()
          : "";

        if (teacherName && teacherName !== "") {
          if (
            !teacherName.toLowerCase().includes("учител") &&
            !teacherName.toLowerCase().includes("преподавател") &&
            !teacherName.includes(",") &&
            teacherName.length > 2
          ) {
            const nameParts = teacherName.split(/\s+/);
            const isTeacherName =
              nameParts.length >= 2 &&
              nameParts[0].length > 1 &&
              /^[А-ЯЁ][а-яё]+$/.test(nameParts[0]) &&
              nameParts.every((part) => part.length > 0);

            if (isTeacherName) {
              const existing = teachersData.find((t) => t.name === teacherName);
              if (!existing) {
                teachersData.push({
                  name: teacherName,
                  index: teachersData.length + 1,
                });
              }
            }
          }
        }
      }
    }

    if (classesColumnIndex !== -1) {
      for (let i = 1; i < rawData.length; i++) {
        const row = rawData[i] || [];
        const className = row[classesColumnIndex]
          ? row[classesColumnIndex].toString().trim()
          : "";

        if (className && className !== "") {
          if (
            !className.toLowerCase().includes("класс") &&
            className.length > 0
          ) {
            const classPattern = /^(\d+)\s*([А-Яа-яA-Za-z])?$/;
            const match = className.match(classPattern);

            if (match) {
              const numberPart = match[1];
              const letterPart = match[2] || "";
              const formattedClassName =
                numberPart + (letterPart ? convertClassName(letterPart) : "");

              const existing = classesData.find(
                (c) => c.name === formattedClassName
              );
              if (!existing) {
                classesData.push({
                  originalName: className,
                  name: formattedClassName,
                  index: classesData.length + 1,
                });
              }
            }
          }
        }
      }
    }

    return {
      success: true,
      teachers: teachersData,
      classes: classesData,
      metadata: {
        teachersColumnIndex,
        classesColumnIndex,
        sheetName: listsSheetName,
        totalRows: rawData.length,
        totalTeachers: teachersData.length,
        totalClasses: classesData.length,
        extractedAt: new Date().toISOString(),
      },
    };
  } catch (error) {
    console.error("❌ Ошибка при извлечении списков:", error);
    return {
      success: false,
      error: error.message,
      stack: error.stack,
    };
  }
};

const processExcelFile = (filePath) => {
  try {
    console.log(`📂 Читаем файл: ${filePath}`);

    if (!fs.existsSync(filePath)) {
      throw new Error("Файл не найден");
    }

    const workbook = XLSX.readFile(filePath, {
      cellDates: true,
      cellNF: false,
      cellText: false,
      raw: false,
    });

    const sheetNames = workbook.SheetNames;

    const sheetsData = {};
    sheetNames.forEach((sheetName) => {
      const worksheet = workbook.Sheets[sheetName];
      const data = XLSX.utils.sheet_to_json(worksheet, {
        header: 1,
        defval: "",
        raw: false,
      });
      sheetsData[sheetName.toLowerCase()] = data;
    });

    const listsData = extractTeachersAndClasses(filePath);

    const dayPatterns = {
      monday: ["monday", "понедельник", "пн"],
      tuesday: ["tuesday", "вторник", "вт"],
      wednesday: ["wednesday", "среда", "ср"],
      thursday: ["thursday", "четверг", "чт"],
      friday: ["friday", "пятница", "пт"],
    };

    const findSheetForDay = (dayPatterns) => {
      for (const [dayKey, patterns] of Object.entries(dayPatterns)) {
        for (const pattern of patterns) {
          const foundSheet = sheetNames.find((sheet) =>
            sheet.toLowerCase().includes(pattern.toLowerCase())
          );
          if (foundSheet) {
            console.log(`✅ Найден лист "${foundSheet}" для дня ${dayKey}`);
            return { day: dayKey, sheetName: foundSheet };
          }
        }
      }
      return null;
    };

    const daySheets = {};
    for (const [dayKey, patterns] of Object.entries(dayPatterns)) {
      const found = findSheetForDay({ [dayKey]: patterns });
      if (found) {
        daySheets[dayKey] = sheetsData[found.sheetName.toLowerCase()] || [];
      } else {
        console.log(`⚠️ Не найден лист для дня ${dayKey}`);
        daySheets[dayKey] = [];
      }
    }

    if (Object.values(daySheets).every((sheet) => sheet.length === 0)) {
      console.log("📋 Используем первые 5 листов как дни недели");
      for (let i = 0; i < Math.min(5, sheetNames.length); i++) {
        const dayKey = ["monday", "tuesday", "wednesday", "thursday", "friday"][i];
        daySheets[dayKey] = sheetsData[sheetNames[i].toLowerCase()] || [];
      }
    }

    const monday = daySheets.monday || [];
    const tuesday = daySheets.tuesday || [];
    const wednesday = daySheets.wednesday || [];
    const thursday = daySheets.thursday || [];
    const friday = daySheets.friday || [];

    const classes = [];

    let classNameColumnIndex = 0;

    if (monday.length > 0) {
      const firstRow = monday[0] || [];
      const classHeaderIndex = firstRow.findIndex(
        (cell) => cell && cell.toString().toLowerCase().includes("класс")
      );
      if (classHeaderIndex !== -1) {
        classNameColumnIndex = classHeaderIndex;
      }
    }

    for (let i = 1; i < monday.length; i++) {
      if (!monday[i] || monday[i].length === 0) {
        continue;
      }

      let rawClassName = "";
      if (classNameColumnIndex < monday[i].length) {
        rawClassName = monday[i][classNameColumnIndex];
      }

      if (!rawClassName || rawClassName.toString().trim() === "") {
        continue;
      }

      const className = convertClassForTeacher(rawClassName.toString());

      if (!className || className.trim() === "") {
        continue;
      }

      const classSchedule = { class: className };

      const daysOfWeek = [
        { name: "monday", data: monday },
        { name: "tuesday", data: tuesday },
        { name: "wednesday", data: wednesday },
        { name: "thursday", data: thursday },
        { name: "friday", data: friday },
      ];

      let hasLessons = false;

      daysOfWeek.forEach((day) => {
        for (let lessonNumber = 1; lessonNumber <= 12; lessonNumber++) {
          const lessonIndex = (lessonNumber - 1) * 3 + 1;

          if (!day.data[i] || day.data[i].length <= lessonIndex) {
            continue;
          }

          const lessonName = day.data[i][lessonIndex] || "";
          const classroom = day.data[i][lessonIndex + 1] || "";
          const teacher = day.data[i][lessonIndex + 2] || "";

          const lessonNameStr = lessonName.toString().trim();
          if (lessonNameStr && lessonNameStr !== "") {
            hasLessons = true;

            classSchedule[`${day.name}Lesson${lessonNumber}`] = lessonNameStr;
            classSchedule[`${day.name}Lesson${lessonNumber}room`] = classroom
              .toString()
              .trim();
            classSchedule[`${day.name}Lesson${lessonNumber}teacher`] = teacher
              .toString()
              .trim();
          }
        }
      });

      if (hasLessons) {
        classes.push(classSchedule);
      }
    }

    const fileStats = fs.statSync(filePath);

    return {
      success: true,
      data: classes,
      lists: listsData || { success: false },
      stats: {
        totalClasses: classes.length,
        fileSize: fileStats.size,
        lastModified: fileStats.mtime,
        sheetCount: sheetNames.length,
        sheets: sheetNames,
        daysFound: Object.keys(daySheets).filter(
          (day) => daySheets[day].length > 0
        ).length,
      },
      metadata: {
        processedAt: new Date().toISOString(),
        fileName: path.basename(filePath),
        classNameColumnIndex: classNameColumnIndex,
      },
    };
  } catch (error) {
    console.error("❌ Ошибка при обработке файла:", error);
    console.error("Stack trace:", error.stack);
    return {
      success: false,
      error: error.message,
      stack: error.stack,
    };
  }
};

const getTeachersSchedule = (filePath) => {
  try {
    const scheduleResult = processExcelFile(filePath);

    if (!scheduleResult.success) {
      throw new Error("Не удалось обработать файл расписания");
    }

    const teachers = [];
    const scheduleData = scheduleResult.data;

    scheduleData.forEach((classSchedule) => {
      const className = classSchedule.class;
      const convertedClassName = convertClassForTeacher(className);

      const daysOfWeek = [
        "monday",
        "tuesday",
        "wednesday",
        "thursday",
        "friday",
      ];

      daysOfWeek.forEach((day) => {
        for (let lessonNumber = 1; lessonNumber <= 12; lessonNumber++) {
          const lessonKey = `${day}Lesson${lessonNumber}`;
          const roomKey = `${day}Lesson${lessonNumber}room`;
          const teacherKey = `${day}Lesson${lessonNumber}teacher`;

          const lessonName = classSchedule[lessonKey];
          const room = classSchedule[roomKey] || "";
          const teacher = classSchedule[teacherKey] || "";

          if (lessonName && lessonName.trim() !== "" && teacher.trim() !== "") {
            const teacherNames = teacher.split(",").map((name) => name.trim());

            teacherNames.forEach((teacherName) => {
              if (teacherName) {
                let teacherSchedule = teachers.find(
                  (t) => t.teacher.toLowerCase() === teacherName.toLowerCase()
                );

                if (!teacherSchedule) {
                  teacherSchedule = {
                    teacher: teacherName,
                    lessons: [],
                  };
                  teachers.push(teacherSchedule);
                }

                teacherSchedule.lessons.push({
                  day: day,
                  lesson: lessonNumber,
                  lessonName: lessonName,
                  room: room,
                  className: convertedClassName,
                });
              }
            });
          }
        }
      });
    });

    teachers.sort((a, b) => a.teacher.localeCompare(b.teacher));

    teachers.forEach((teacher) => {
      teacher.lessons.sort((a, b) => {
        const daysOrder = [
          "monday",
          "tuesday",
          "wednesday",
          "thursday",
          "friday",
        ];
        const dayCompare = daysOrder.indexOf(a.day) - daysOrder.indexOf(b.day);
        if (dayCompare !== 0) return dayCompare;
        return a.lesson - b.lesson;
      });

      teacher.stats = {
        totalLessons: teacher.lessons.length,
        classes: [
          ...new Set(teacher.lessons.map((lesson) => lesson.className)),
        ].sort(),
        days: [...new Set(teacher.lessons.map((lesson) => lesson.day))].sort(),
        subjects: [
          ...new Set(teacher.lessons.map((lesson) => lesson.lessonName)),
        ].sort(),
      };
    });

    return {
      success: true,
      teachers: teachers,
      stats: {
        totalTeachers: teachers.length,
        totalLessons: teachers.reduce(
          (sum, teacher) => sum + teacher.lessons.length,
          0
        ),
        teachersByWorkload: teachers
          .map((t) => ({ teacher: t.teacher, lessons: t.lessons.length }))
          .sort((a, b) => b.lessons - a.lessons),
      },
    };
  } catch (error) {
    console.error("❌ Ошибка при получении расписания учителей:", error);
    return {
      success: false,
      error: error.message,
    };
  }
};

// ========================================
// ФУНКЦИИ ДЛЯ РАБОТЫ С НЕДЕЛЯМИ
// ========================================

const getScheduleByWeekId = (weekId) => {
  if (!weekId || !schedulesStorage.weeks[weekId]) {
    return {
      success: false,
      error: "Расписание для указанной недели не найдено",
      availableWeeks: Object.keys(schedulesStorage.weeks),
    };
  }

  const weekData = schedulesStorage.weeks[weekId];

  return {
    success: true,
    week: {
      id: weekData.id,
      number: weekData.number,
      title: weekData.title,
      uploadedAt: weekData.uploadedAt,
      isCurrent: schedulesStorage.currentWeek === weekId,
      fileInfo: weekData.fileInfo,
    },
    schedule: weekData.schedule,
    lists: weekData.lists,
    teachers: weekData.teachers,
  };
};

const saveScheduleForWeek = (filePath, weekNumber, weekTitle) => {
  try {
    const scheduleResult = processExcelFile(filePath);

    if (!scheduleResult.success) {
      return {
        success: false,
        error: scheduleResult.error,
      };
    }

    const listsResult = extractTeachersAndClasses(filePath);
    const teachersResult = getTeachersSchedule(filePath);

    const weekId = `week_${Date.now()}`;
    const weekName =
      weekTitle ||
      (weekNumber
        ? `Неделя ${weekNumber}`
        : `Неделя от ${new Date().toLocaleDateString()}`);
    const weekNum = weekNumber || 0;

    const uniqueFileName = `schedule_${weekId}.xlsx`;
    const finalFilePath = path.join(uploadsDir, uniqueFileName);

    fs.copyFileSync(filePath, finalFilePath);

    schedulesStorage.weeks[weekId] = {
      id: weekId,
      number: weekNum,
      title: weekName,
      schedule: scheduleResult,
      lists: listsResult,
      teachers: teachersResult,
      uploadedAt: new Date().toISOString(),
      fileInfo: {
        name: uniqueFileName,
        size: fs.statSync(finalFilePath).size,
        path: finalFilePath,
      },
    };

    schedulesStorage.currentWeek = weekId;
    saveSchedulesToFile();

    return {
      success: true,
      weekId: weekId,
      weekName: weekName,
      weekNumber: weekNum,
      stats: scheduleResult.stats,
      lists: listsResult.success
        ? {
            teachersCount: listsResult.teachers?.length || 0,
            classesCount: listsResult.classes?.length || 0,
          }
        : null,
    };
  } catch (error) {
    console.error("❌ Ошибка сохранения расписания с неделей:", error);
    return {
      success: false,
      error: error.message,
    };
  }
};

// ========================================
// CUSTOM MIDDLEWARE ДЛЯ ПРОВЕРКИ ДОСТУПА
// ========================================

app.use((req, res, next) => {
  const path = req.path;
  const method = req.method;
  
  // Проверяем статические файлы
  if (isStaticFile(path)) {
    return next();
  }
  
  // Проверяем публичные маршруты
  if (isPublicRoute(path)) {
    return next();
  }
  
  // Проверяем авторизацию пользователя
  if (!req.session.user) {
    console.warn(`🚫 Неавторизованный доступ к ${method} ${path} с IP: ${req.ip}`);
    
    if (path.startsWith("/api/")) {
      return res.status(401).json({
        success: false,
        error: "Требуется авторизация",
        redirectTo: "/login",
      });
    }
    return res.redirect("/login");
  }
  
  // Проверяем защищенные маршруты (только для админов)
  if (isProtectedRoute(path, method)) {
    if (req.session.user.role !== "admin") {
      console.warn(`🚫 Доступ запрещен для пользователя ${req.session.user.username} (роль: ${req.session.user.role}) к маршруту ${method} ${path}`);
      
      return res.status(403).json({
        success: false,
        error: "Доступ запрещен. Требуется роль администратора.",
        requiredRole: "admin",
        userRole: req.session.user.role,
      });
    }
    
    console.log(`🔐 Администратор ${req.session.user.username} получил доступ к ${method} ${path}`);
  }
  
  next();
});

// ========================================
// ПУБЛИЧНЫЕ РОУТЫ (не требуют авторизации)
// ========================================

// Страница входа
app.get("/login", (req, res) => {
  if (req.session.user) {
    return res.redirect("/");
  }
  res.sendFile(path.join(__dirname, "login.html"));
});

// API для входа
app.post("/api/auth/login", (req, res) => {
  try {
    const contentType = req.get("Content-Type");
    if (!contentType || !contentType.includes("application/json")) {
      return res.status(400).json({
        success: false,
        error: "Content-Type должен быть application/json",
      });
    }

    if (!req.body || Object.keys(req.body).length === 0) {
      return res.status(400).json({
        success: false,
        error: "Тело запроса пустое",
      });
    }

    const { username, password } = req.body;

    if (!username || !password) {
      return res.status(400).json({
        success: false,
        error: "Логин и пароль обязательны",
      });
    }

    const user = authenticateUser(username, password);

    if (user) {
      req.session.user = user;
      req.session.save((err) => {
        if (err) {
          console.error("Ошибка сохранения сессии:", err);
          return res.status(500).json({
            success: false,
            error: "Ошибка сервера",
          });
        }

        res.json({
          success: true,
          message: "Вход выполнен успешно",
          user: {
            id: user.id,
            username: user.username,
            email: user.email,
            role: user.role,
          },
          sessionId: req.session.id,
        });
      });
    } else {
      res.status(401).json({
        success: false,
        error: "Неверный логин или пароль",
      });
    }
  } catch (error) {
    console.error("❌ Ошибка при входе:", error);
    res.status(500).json({
      success: false,
      error: "Внутренняя ошибка сервера",
    });
  }
});

// API для выхода
app.post("/api/auth/logout", (req, res) => {
  req.session.destroy((err) => {
    if (err) {
      console.error("Ошибка при выходе:", err);
      return res.status(500).json({
        success: false,
        error: "Ошибка при выходе",
      });
    }

    res.clearCookie("schedule.sid");
    res.json({
      success: true,
      message: "Выход выполнен успешно",
    });
  });
});

// API для проверки сессии
app.get("/api/auth/check", (req, res) => {
  if (req.session.user) {
    res.json({
      success: true,
      authenticated: true,
      user: {
        id: req.session.user.id,
        username: req.session.user.username,
        email: req.session.user.email,
        role: req.session.user.role,
      },
      sessionId: req.session.id,
    });
  } else {
    res.json({
      success: true,
      authenticated: false,
      user: null,
      sessionId: null,
    });
  }
});

// Проверка здоровья сервера (публичный)
app.get("/api/health", (req, res) => {
  const weekCount = Object.keys(schedulesStorage.weeks).length;
  const currentWeek = schedulesStorage.currentWeek;

  let currentWeekInfo = null;
  if (currentWeek && schedulesStorage.weeks[currentWeek]) {
    const week = schedulesStorage.weeks[currentWeek];
    currentWeekInfo = {
      id: week.id,
      title: week.title,
      classes: week.schedule?.stats?.totalClasses || 0,
      teachers: week.lists?.teachers?.length || 0,
    };
  }

  const corsInfo = {
    allowedOrigins: corsConfig.allowedOrigins,
    protectedRoutes: corsConfig.protectedRoutes,
    publicRoutesCount: corsConfig.publicRoutes.length,
  };

  res.json({
    status: "ok",
    timestamp: new Date().toISOString(),
    service: "Excel Schedule Processor",
    version: "4.0.0",
    security: {
      corsEnabled: true,
      authRequired: true,
      sessionBased: true,
      adminProtectedRoutes: corsConfig.protectedRoutes.length,
    },
    weeks: {
      total: weekCount,
      current: currentWeek,
      currentWeek: currentWeekInfo,
    },
    cors: corsInfo,
    uploadsDir: uploadsDir,
    publicDir: publicDir,
    dataDir: dataDir,
    memory: process.memoryUsage(),
    authEnabled: true,
    userCount: readUsers().length,
    session: req.sessionID ? true : false,
  });
});

// Получить конфигурацию CORS (публичный, только для чтения)
app.get("/api/config/cors", (req, res) => {
  res.json({
    success: true,
    config: {
      allowedOrigins: corsConfig.allowedOrigins,
      publicRoutes: corsConfig.publicRoutes,
      corsSettings: corsConfig.corsSettings,
    },
    readOnly: true,
    message: "Для изменения конфигурации отредактируйте файл cors-config.json",
  });
});

// ========================================
// ЗАЩИЩЕННЫЕ API РОУТЫ (требуют авторизации админа)
// ========================================

// Загрузка файла с указанием недели (только для админов)
app.post("/api/upload", requireAdmin, upload.single("excelFile"), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({
        success: false,
        error: "Файл не был загружен",
      });
    }

    const { weekNumber, weekTitle } = req.body;
    const tempFilePath = req.file.path;

    const validationResult = processExcelFile(tempFilePath);

    if (!validationResult.success) {
      try {
        fs.unlinkSync(tempFilePath);
      } catch (e) {
        console.error("Не удалось удалить временный файл:", e);
      }

      return res.status(400).json({
        success: false,
        error: validationResult.error,
      });
    }

    const saveResult = saveScheduleForWeek(tempFilePath, weekNumber, weekTitle);

    if (!saveResult.success) {
      try {
        fs.unlinkSync(tempFilePath);
      } catch (e) {
        console.error("Не удалось удалить временный файл:", e);
      }

      return res.status(500).json({
        success: false,
        error: saveResult.error,
      });
    }

    try {
      fs.unlinkSync(tempFilePath);
    } catch (e) {
      console.error("Не удалось удалить временный файл:", e);
    }

    res.json({
      success: true,
      message: "Файл успешно загружен и обработан",
      week: {
        id: saveResult.weekId,
        number: saveResult.weekNumber,
        title: saveResult.weekName,
        isCurrent: true,
      },
      stats: validationResult.stats,
      lists: saveResult.lists,
      originalName: req.file.originalname,
    });
  } catch (error) {
    console.error("❌ Ошибка при загрузке файла:", error.message);
    res.status(400).json({
      success: false,
      error: error.message,
    });
  }
});

// Установить текущую неделю (только для админов)
app.post("/api/weeks/set-current", requireAdmin, (req, res) => {
  try {
    const { weekId } = req.body;

    if (!weekId) {
      return res.status(400).json({
        success: false,
        error: "Не указан ID недели",
      });
    }

    if (!schedulesStorage.weeks[weekId]) {
      return res.status(404).json({
        success: false,
        error: "Указанная неделя не найдена",
        availableWeeks: Object.keys(schedulesStorage.weeks),
      });
    }

    schedulesStorage.currentWeek = weekId;
    saveSchedulesToFile();

    res.json({
      success: true,
      message: "Текущая неделя установлена",
      week: {
        id: weekId,
        title: schedulesStorage.weeks[weekId].title,
        number: schedulesStorage.weeks[weekId].number,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Удалить неделю (только для админов)
app.delete("/api/weeks/:weekId", requireAdmin, (req, res) => {
  try {
    const weekId = req.params.weekId;

    if (!schedulesStorage.weeks[weekId]) {
      return res.status(404).json({
        success: false,
        error: "Указанная неделя не найдена",
      });
    }

    if (schedulesStorage.currentWeek === weekId) {
      schedulesStorage.currentWeek = null;
    }

    const filePath = schedulesStorage.weeks[weekId].fileInfo.path;
    if (fs.existsSync(filePath)) {
      try {
        fs.unlinkSync(filePath);
        console.log(`🗑️ Удален файл недели: ${filePath}`);
      } catch (e) {
        console.error("Не удалось удалить файл:", e);
      }
    }

    delete schedulesStorage.weeks[weekId];
    saveSchedulesToFile();

    res.json({
      success: true,
      message: "Неделя успешно удалена",
      deletedWeekId: weekId,
      remainingWeeks: Object.keys(schedulesStorage.weeks).length,
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// ========================================
// ПУБЛИЧНЫЕ API (для обратной совместимости)
// ========================================

// Получение расписания (публичный)
app.get("/api/schedule", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний. Загрузите файл расписания.",
        availableWeeks: Object.keys(schedulesStorage.weeks),
      });
    }

    res.json(weekResult.schedule);
  } catch (error) {
    res.status(500).json({
      success: false,
      error: "Внутренняя ошибка сервера",
      details: error.message,
    });
  }
});

// Получить список всех недель (публичный)
app.get("/api/weeks", (req, res) => {
  try {
    const weeks = Object.values(schedulesStorage.weeks)
      .map((week) => ({
        id: week.id,
        number: week.number,
        title: week.title,
        uploadedAt: week.uploadedAt,
        isCurrent: schedulesStorage.currentWeek === week.id,
        stats: {
          classes: week.schedule?.stats?.totalClasses || 0,
          teachers: week.lists?.teachers?.length || 0,
          fileSize: week.fileInfo?.size || 0,
        },
      }))
      .sort((a, b) => {
        if (a.number && b.number) return a.number - b.number;
        return new Date(b.uploadedAt) - new Date(a.uploadedAt);
      });

    res.json({
      success: true,
      weeks: weeks,
      total: weeks.length,
      currentWeek: schedulesStorage.currentWeek,
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Получить расписание по конкретной неделе (публичный)
app.get("/api/schedule/week/:weekId", (req, res) => {
  try {
    const weekId = req.params.weekId;
    const weekResult = getScheduleByWeekId(weekId);

    if (!weekResult.success) {
      return res.status(404).json(weekResult);
    }

    res.json(weekResult);
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Получить расписание для текущей недели (публичный)
app.get("/api/schedule/current", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json(weekResult);
    }

    res.json(weekResult);
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Получить информацию о неделе (публичный)
app.get("/api/weeks/:weekId/info", (req, res) => {
  try {
    const weekId = req.params.weekId;

    if (!schedulesStorage.weeks[weekId]) {
      return res.status(404).json({
        success: false,
        error: "Указанная неделя не найдена",
      });
    }

    const weekData = schedulesStorage.weeks[weekId];

    res.json({
      success: true,
      week: {
        id: weekData.id,
        number: weekData.number,
        title: weekData.title,
        uploadedAt: weekData.uploadedAt,
        isCurrent: schedulesStorage.currentWeek === weekId,
        fileInfo: weekData.fileInfo,
        stats: {
          totalClasses: weekData.schedule?.stats?.totalClasses || 0,
          totalTeachers: weekData.lists?.teachers?.length || 0,
          totalClassesList: weekData.lists?.classes?.length || 0,
          sheets: weekData.schedule?.stats?.sheets || [],
          fileSizeFormatted: formatFileSize(weekData.fileInfo?.size || 0),
        },
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Информация о файле (публичный)
app.get("/api/info", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.json({
        success: true,
        fileInfo: null,
        scheduleInfo: null,
        listsInfo: null,
        weekInfo: null,
        serverInfo: {
          uptime: process.uptime(),
          nodeVersion: process.version,
          platform: process.platform,
          totalWeeks: Object.keys(schedulesStorage.weeks).length,
          currentWeek: schedulesStorage.currentWeek,
        },
        message: "Нет загруженных расписаний",
      });
    }

    const fileStats = fs.statSync(weekResult.week.fileInfo.path);

    res.json({
      success: true,
      fileInfo: {
        name: weekResult.week.fileInfo.name,
        path: weekResult.week.fileInfo.path,
        size: fileStats.size,
        sizeFormatted: formatFileSize(fileStats.size),
        lastModified: fileStats.mtime,
        created: fileStats.birthtime,
      },
      scheduleInfo: weekResult.schedule.success
        ? weekResult.schedule.stats
        : null,
      listsInfo: weekResult.lists.success
        ? {
            teachers: weekResult.lists.teachers?.length || 0,
            classes: weekResult.lists.classes?.length || 0,
            source: weekResult.lists.metadata?.sheetName || "lists",
          }
        : null,
      weekInfo: {
        id: weekResult.week.id,
        title: weekResult.week.title,
        number: weekResult.week.number,
        uploadedAt: weekResult.week.uploadedAt,
        isCurrent: true,
      },
      serverInfo: {
        uptime: process.uptime(),
        nodeVersion: process.version,
        platform: process.platform,
        totalWeeks: Object.keys(schedulesStorage.weeks).length,
        currentWeek: schedulesStorage.currentWeek,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// API для списков (публичный)
app.get("/api/lists", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний. Загрузите файл расписания.",
      });
    }

    if (weekResult.lists && weekResult.lists.success) {
      res.json(weekResult.lists);
    } else {
      const alternativeResult = extractTeachersAndClasses(
        weekResult.week.fileInfo.path
      );
      res.json(alternativeResult);
    }
  } catch (error) {
    res.status(500).json({
      success: false,
      error: "Внутренняя ошибка сервера",
      details: error.message,
    });
  }
});

// API для учителей (публичный)
app.get("/api/teachers/schedule", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний. Загрузите файл расписания.",
      });
    }

    if (weekResult.teachers && weekResult.teachers.success) {
      res.json(weekResult.teachers);
    } else {
      const teachersResult = getTeachersSchedule(weekResult.week.fileInfo.path);
      res.json(teachersResult);
    }
  } catch (error) {
    res.status(500).json({
      success: false,
      error: "Внутренняя ошибка сервера",
      details: error.message,
    });
  }
});

// API для конкретного учителя (публичный)
app.get("/api/teachers/:teacherName", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    const teacherName = decodeURIComponent(req.params.teacherName);

    if (!weekResult.teachers || !weekResult.teachers.success) {
      const teachersResult = getTeachersSchedule(weekResult.week.fileInfo.path);

      if (!teachersResult.success) {
        return res.status(500).json(teachersResult);
      }

      const teacher = teachersResult.teachers.find(
        (t) => t.teacher.toLowerCase() === teacherName.toLowerCase()
      );

      if (!teacher) {
        const allTeachers = teachersResult.teachers.map((t) => t.teacher);

        return res.status(404).json({
          success: false,
          error: `Учитель "${teacherName}" не найден`,
          availableTeachers: allTeachers,
        });
      }

      const formattedSchedule = {};
      const days = ["monday", "tuesday", "wednesday", "thursday", "friday"];

      days.forEach((day) => {
        formattedSchedule[day] = teacher.lessons
          .filter((lesson) => lesson.day === day)
          .map((lesson) => ({
            lessonNumber: lesson.lesson,
            subject: lesson.lessonName,
            className: lesson.className,
            room: lesson.room,
          }))
          .sort((a, b) => a.lessonNumber - b.lessonNumber);
      });

      res.json({
        success: true,
        teacher: teacher.teacher,
        schedule: formattedSchedule,
        stats: teacher.stats,
      });
    } else {
      const teacher = weekResult.teachers.teachers.find(
        (t) => t.teacher.toLowerCase() === teacherName.toLowerCase()
      );

      if (!teacher) {
        const allTeachers = weekResult.teachers.teachers.map((t) => t.teacher);

        return res.status(404).json({
          success: false,
          error: `Учитель "${teacherName}" не найден`,
          availableTeachers: allTeachers,
        });
      }

      const formattedSchedule = {};
      const days = ["monday", "tuesday", "wednesday", "thursday", "friday"];

      days.forEach((day) => {
        formattedSchedule[day] = teacher.lessons
          .filter((lesson) => lesson.day === day)
          .map((lesson) => ({
            lessonNumber: lesson.lesson,
            subject: lesson.lessonName,
            className: lesson.className,
            room: lesson.room,
          }))
          .sort((a, b) => a.lessonNumber - b.lessonNumber);
      });

      res.json({
        success: true,
        teacher: teacher.teacher,
        schedule: formattedSchedule,
        stats: teacher.stats,
      });
    }
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Поиск учителей (публичный)
app.get("/api/teachers/search", (req, res) => {
  try {
    const { q } = req.query;

    if (!q || q.trim() === "") {
      return res.json({
        success: true,
        results: [],
        count: 0,
      });
    }

    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    let teachersResult;
    if (weekResult.teachers && weekResult.teachers.success) {
      teachersResult = weekResult.teachers;
    } else {
      teachersResult = getTeachersSchedule(weekResult.week.fileInfo.path);

      if (!teachersResult.success) {
        return res.status(500).json(teachersResult);
      }
    }

    const searchQuery = q.toLowerCase().trim();
    const results = teachersResult.teachers
      .filter((teacher) => teacher.teacher.toLowerCase().includes(searchQuery))
      .map((teacher) => ({
        teacher: teacher.teacher,
        lessonsCount: teacher.lessons.length,
        classes: teacher.stats.classes,
        subjects: teacher.stats.subjects,
      }));

    res.json({
      success: true,
      results: results,
      count: results.length,
      query: q,
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Список учителей (публичный)
app.get("/api/teachers/list", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    if (weekResult.lists.success) {
      res.json({
        success: true,
        teachers: weekResult.lists.teachers || [],
        count: weekResult.lists.teachers?.length || 0,
      });
    } else {
      if (weekResult.teachers && weekResult.teachers.success) {
        const teachersList = weekResult.teachers.teachers.map((t) => ({
          name: t.teacher,
          lessonsCount: t.lessons.length,
        }));

        res.json({
          success: true,
          teachers: teachersList,
          count: teachersList.length,
          source: "schedule",
        });
      } else {
        const teachersResult = getTeachersSchedule(
          weekResult.week.fileInfo.path
        );

        if (teachersResult.success) {
          const teachersList = teachersResult.teachers.map((t) => ({
            name: t.teacher,
            lessonsCount: t.lessons.length,
          }));

          res.json({
            success: true,
            teachers: teachersList,
            count: teachersList.length,
            source: "schedule",
          });
        } else {
          res.status(500).json({
            success: false,
            error: "Не удалось получить список учителей",
          });
        }
      }
    }
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Список классов (публичный)
app.get("/api/classes/list", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    if (weekResult.lists.success) {
      res.json({
        success: true,
        classes: weekResult.lists.classes || [],
        count: weekResult.lists.classes?.length || 0,
      });
    } else {
      if (weekResult.schedule && weekResult.schedule.success) {
        const classesList = weekResult.schedule.data.map((item) => ({
          name: item.class,
          hasSchedule: true,
        }));

        res.json({
          success: true,
          classes: classesList,
          count: classesList.length,
          source: "schedule",
        });
      } else {
        res.status(500).json({
          success: false,
          error: "Не удалось получить список классов",
        });
      }
    }
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Расписание класса (публичный)
app.get("/api/schedule/class/:className", (req, res) => {
  try {
    const className = decodeURIComponent(req.params.className);
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    if (!weekResult.schedule.success) {
      return res.status(500).json(weekResult.schedule);
    }

    const classSchedule = weekResult.schedule.data.find(
      (item) => item.class.toLowerCase() === className.toLowerCase()
    );

    if (!classSchedule) {
      const allClasses = weekResult.schedule.data.map((item) => item.class);

      return res.status(404).json({
        success: false,
        error: `Класс "${className}" не найден`,
        availableClasses: allClasses,
      });
    }

    const formattedSchedule = {};
    const days = ["monday", "tuesday", "wednesday", "thursday", "friday"];

    days.forEach((day) => {
      formattedSchedule[day] = [];

      for (let lessonNumber = 1; lessonNumber <= 12; lessonNumber++) {
        const lessonKey = `${day}Lesson${lessonNumber}`;
        const roomKey = `${day}Lesson${lessonNumber}room`;
        const teacherKey = `${day}Lesson${lessonNumber}teacher`;

        const lessonName = classSchedule[lessonKey];
        const room = classSchedule[roomKey] || "";
        const teacher = classSchedule[teacherKey] || "";

        if (lessonName && lessonName.trim() !== "") {
          formattedSchedule[day].push({
            lessonNumber: lessonNumber,
            subject: lessonName,
            room: room,
            teacher: teacher,
          });
        }
      }
    });

    res.json({
      success: true,
      className: className,
      schedule: formattedSchedule,
      stats: {
        totalLessons: Object.values(formattedSchedule).reduce(
          (sum, day) => sum + day.length,
          0
        ),
        daysWithLessons: Object.keys(formattedSchedule).filter(
          (day) => formattedSchedule[day].length > 0
        ).length,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Получить дату последнего обновления (публичный)
app.get("/api/last-update", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.json({
        success: true,
        exists: false,
        message: "Нет загруженных расписаний",
      });
    }

    const stats = fs.statSync(weekResult.week.fileInfo.path);

    res.json({
      success: true,
      exists: true,
      lastModified: stats.mtime,
      fileSize: stats.size,
      sizeFormatted: formatFileSize(stats.size),
      timestamp: new Date().toISOString(),
      weekInfo: {
        id: weekResult.week.id,
        title: weekResult.week.title,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Статистика учителей (публичный)
app.get("/api/teachers/stats", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    if (!weekResult.teachers || !weekResult.teachers.success) {
      const teachersResult = getTeachersSchedule(weekResult.week.fileInfo.path);

      if (!teachersResult.success) {
        return res.status(500).json(teachersResult);
      }

      const detailedStats = {
        totalTeachers: teachersResult.teachers.length,
        totalLessons: teachersResult.stats.totalLessons,
        averageLessonsPerTeacher: Math.round(
          teachersResult.stats.totalLessons / teachersResult.teachers.length
        ),
        busiestTeachers: teachersResult.stats.teachersByWorkload.slice(0, 10),
      };

      res.json({
        success: true,
        stats: detailedStats,
        weekInfo: {
          id: weekResult.week.id,
          title: weekResult.week.title,
        },
      });
    } else {
      const detailedStats = {
        totalTeachers: weekResult.teachers.teachers.length,
        totalLessons: weekResult.teachers.stats.totalLessons,
        averageLessonsPerTeacher: Math.round(
          weekResult.teachers.stats.totalLessons /
            weekResult.teachers.teachers.length
        ),
        busiestTeachers: weekResult.teachers.stats.teachersByWorkload.slice(
          0,
          10
        ),
      };

      res.json({
        success: true,
        stats: detailedStats,
        weekInfo: {
          id: weekResult.week.id,
          title: weekResult.week.title,
        },
      });
    }
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Расписание по дням (публичный)
app.get("/api/schedule/day/:dayName", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success || !weekResult.schedule.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний",
      });
    }

    const dayName = req.params.dayName.toLowerCase();
    const validDays = ["monday", "tuesday", "wednesday", "thursday", "friday"];

    if (!validDays.includes(dayName)) {
      return res.status(400).json({
        success: false,
        error: "Неверный день недели",
        validDays: validDays,
      });
    }

    const daySchedule = weekResult.schedule.data.map((classSchedule) => {
      const formattedClass = {
        class: classSchedule.class,
        lessons: [],
      };

      for (let lessonNumber = 1; lessonNumber <= 12; lessonNumber++) {
        const lessonKey = `${dayName}Lesson${lessonNumber}`;
        const roomKey = `${dayName}Lesson${lessonNumber}room`;
        const teacherKey = `${dayName}Lesson${lessonNumber}teacher`;

        if (classSchedule[lessonKey]) {
          formattedClass.lessons.push({
            lessonNumber: lessonNumber,
            subject: classSchedule[lessonKey],
            room: classSchedule[roomKey] || "",
            teacher: classSchedule[teacherKey] || "",
          });
        }
      }

      return formattedClass;
    });

    res.json({
      success: true,
      day: dayName,
      schedule: daySchedule,
      weekInfo: {
        id: weekResult.week.id,
        title: weekResult.week.title,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Скачивание файла текущей недели (публичный)
app.get("/api/raw", (req, res) => {
  try {
    const weekResult = getScheduleByWeekId(schedulesStorage.currentWeek);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Нет доступных расписаний для скачивания",
      });
    }

    const filePath = weekResult.week.fileInfo.path;

    if (!fs.existsSync(filePath)) {
      return res.status(404).json({
        success: false,
        error: "Файл не найден",
      });
    }

    res.download(filePath, `schedule_${weekResult.week.title}.xlsx`);
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Скачивание файла конкретной недели (публичный)
app.get("/api/raw/week/:weekId", (req, res) => {
  try {
    const weekId = req.params.weekId;
    const weekResult = getScheduleByWeekId(weekId);

    if (!weekResult.success) {
      return res.status(404).json({
        success: false,
        error: "Указанная неделя не найдена",
      });
    }

    const filePath = weekResult.week.fileInfo.path;

    if (!fs.existsSync(filePath)) {
      return res.status(404).json({
        success: false,
        error: "Файл не найден",
      });
    }

    res.download(filePath, `schedule_${weekResult.week.title}.xlsx`);
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Главная страница админки (требует авторизации)
app.get("/", (req, res) => {
  if (!req.session.user) {
    return res.redirect("/login");
  }
  res.sendFile(path.join(publicDir, "index.html"));
});

// ========================================
// ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
// ========================================

function formatFileSize(bytes) {
  if (bytes === 0) return "0 Bytes";
  const k = 1024;
  const sizes = ["Bytes", "KB", "MB", "GB"];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + " " + sizes[i];
}

// ========================================
// ДОПОЛНИТЕЛЬНЫЕ API ДЛЯ АДМИНИСТРИРОВАНИЯ
// ========================================

// Получить информацию о текущем пользователе
app.get("/api/users/me", (req, res) => {
  if (!req.session.user) {
    return res.status(401).json({
      success: false,
      error: "Требуется авторизация",
    });
  }
  
  res.json({
    success: true,
    user: {
      id: req.session.user.id,
      username: req.session.user.username,
      email: req.session.user.email,
      role: req.session.user.role,
      createdAt: req.session.user.createdAt,
      lastLogin: req.session.user.lastLogin,
    },
  });
});

// Получить список всех пользователей (только для админов)
app.get("/api/users", requireAdmin, (req, res) => {
  try {
    const users = readUsers();
    
    const sanitizedUsers = users.map(user => ({
      id: user.id,
      username: user.username,
      email: user.email,
      role: user.role,
      createdAt: user.createdAt,
      lastLogin: user.lastLogin,
    }));
    
    res.json({
      success: true,
      users: sanitizedUsers,
      count: sanitizedUsers.length,
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Изменить роль пользователя (только для админов)
app.patch("/api/users/:userId/role", requireAdmin, (req, res) => {
  try {
    const { userId } = req.params;
    const { role } = req.body;
    
    if (!role || !["admin", "user"].includes(role)) {
      return res.status(400).json({
        success: false,
        error: "Некорректная роль. Допустимые значения: admin, user",
      });
    }
    
    const users = readUsers();
    const userIndex = users.findIndex(u => u.id.toString() === userId);
    
    if (userIndex === -1) {
      return res.status(404).json({
        success: false,
        error: "Пользователь не найден",
      });
    }
    
    if (users[userIndex].id === req.session.user.id) {
      return res.status(400).json({
        success: false,
        error: "Нельзя изменить свою собственную роль",
      });
    }
    
    users[userIndex].role = role;
    
    fs.writeFileSync(
      usersFilePath,
      JSON.stringify(users, null, 2),
      "utf8"
    );
    
    res.json({
      success: true,
      message: `Роль пользователя ${users[userIndex].username} изменена на ${role}`,
      user: {
        id: users[userIndex].id,
        username: users[userIndex].username,
        email: users[userIndex].email,
        role: users[userIndex].role,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// Создать нового пользователя (только для админов)
app.post("/api/users", requireAdmin, (req, res) => {
  try {
    const { username, password, email, role } = req.body;
    
    if (!username || !password || !email) {
      return res.status(400).json({
        success: false,
        error: "Необходимо указать имя пользователя, пароль и email",
      });
    }
    
    const users = readUsers();
    
    if (users.find(u => u.username.toLowerCase() === username.toLowerCase())) {
      return res.status(400).json({
        success: false,
        error: "Пользователь с таким именем уже существует",
      });
    }
    
    const newUser = {
      id: users.length > 0 ? Math.max(...users.map(u => u.id)) + 1 : 1,
      username,
      password: bcrypt.hashSync(password, 10),
      email,
      role: role || "user",
      createdAt: new Date().toISOString(),
      lastLogin: null,
    };
    
    users.push(newUser);
    
    fs.writeFileSync(
      usersFilePath,
      JSON.stringify(users, null, 2),
      "utf8"
    );
    
    res.status(201).json({
      success: true,
      message: "Пользователь успешно создан",
      user: {
        id: newUser.id,
        username: newUser.username,
        email: newUser.email,
        role: newUser.role,
        createdAt: newUser.createdAt,
      },
    });
  } catch (error) {
    res.status(500).json({
      success: false,
      error: error.message,
    });
  }
});

// ========================================
// MIDDLEWARE ДЛЯ ЛОГИРОВАНИЯ
// ========================================

app.use((req, res, next) => {
  const start = Date.now();
  const user = req.session.user ? req.session.user.username : 'anonymous';
  const role = req.session.user ? req.session.user.role : 'none';
  
  res.on('finish', () => {
    const duration = Date.now() - start;
    const isProtected = isProtectedRoute(req.path, req.method);
    
    console.log(`${req.method} ${req.path} - ${res.statusCode} - ${duration}ms - User: ${user} (${role}) - Protected: ${isProtected}`);
  });
  
  next();
});

// ========================================
// ОБРАБОТЧИК ОШИБОК И НЕСУЩЕСТВУЮЩИХ МАРШРУТОВ
// ========================================

app.use((req, res, next) => {
  if (req.path.startsWith("/api/")) {
    return res.status(404).json({
      success: false,
      error: "Маршрут не найден",
      path: req.path,
    });
  }

  if (!req.session.user) {
    return res.redirect("/login");
  }

  res.sendFile(path.join(publicDir, "index.html"));
});

app.use((err, req, res, next) => {
  console.error("❌ Глобальная ошибка:", err.message);
  console.error(err.stack);

  res.status(err.status || 500).json({
    success: false,
    error:
      process.env.NODE_ENV === "production"
        ? "Внутренняя ошибка сервера"
        : err.message,
    ...(process.env.NODE_ENV !== "production" && { stack: err.stack }),
  });
});

// ========================================
// ЗАПУСК СЕРВЕРА
// ========================================

app.listen(PORT, () => {
  console.log(`
    🚀 Сервер успешно запущен!
    
    🔐 СИСТЕМА БЕЗОПАСНОСТИ ВКЛЮЧЕНА
    🌐 CORS настроен с динамическими доменами
    👑 Ролевая модель: admin/user
    
    📍 Страница входа: http://localhost:${PORT}/login
    📍 Главная страница: http://localhost:${PORT} (после входа)
    📍 API база: http://localhost:${PORT}/api
    
    📂 Папка загрузок: ${uploadsDir}
    📂 Папка статики:  ${publicDir}
    📂 Папка данных:   ${dataDir}
        
    🔑 ДАННЫЕ ДЛЯ ВХОДА ПО УМОЛЧАНИЮ:
    • Логин: admin / Пароль: admin123 (Администратор)
    • Логин: user / Пароль: user123 (Пользователь)
    
    📅 СИСТЕМА НЕДЕЛЬ:
    • Всего недель: ${Object.keys(schedulesStorage.weeks).length}
    • Текущая неделя: ${schedulesStorage.currentWeek || "не установлена"}
    
    🔓 ПУБЛИЧНЫЕ API (без авторизации):
    • /api/schedule - расписание текущей недели
    • /api/schedule/week/{id} - расписание по неделе
    • /api/weeks - список всех недель
    • /api/teachers/* - данные учителей
    • /api/schedule/class/* - расписание классов
    
    🔒 ЗАЩИЩЕННЫЕ API (только для администраторов):
    • POST /api/upload - загрузка файла с указанием недели
    • POST /api/weeks/set-current - установить текущую неделю
    • DELETE /api/weeks/{id} - удалить неделю
    • GET /api/users - список пользователей
    • POST /api/users - создать пользователя
    • PATCH /api/users/{id}/role - изменить роль пользователя
    
    🌐 НАСТРОЙКИ CORS:
    • Файл конфигурации: ${corsConfigPath}
    • Разрешенные домены: ${corsConfig.allowedOrigins.join(", ")}
    
    ⚠️  ВАЖНО: Защищенные маршруты требуют:
    • Авторизации пользователя (сессия)
    • Роли "admin"
    • Правильных заголовков CORS
    • Запросы из разрешенных доменов
    
    ⏰ Время запуска: ${new Date().toLocaleString()}
    ⏳ Сессия: 20 минут
    
    Для остановки сервера нажмите Ctrl+C
    `);

  const weeks = Object.values(schedulesStorage.weeks);
  if (weeks.length > 0) {
    console.log("\n📅 ЗАГРУЖЕННЫЕ НЕДЕЛИ:");
    weeks.forEach((week) => {
      const isCurrent = schedulesStorage.currentWeek === week.id;
      console.log(`  ${isCurrent ? "👉" : "  "} ${week.title} (${week.id})`);
      console.log(`    📁 Файл: ${week.fileInfo.name}`);
      console.log(`    📏 Размер: ${formatFileSize(week.fileInfo.size)}`);
      console.log(
        `    📅 Загружена: ${new Date(week.uploadedAt).toLocaleString()}`
      );
      console.log(`    👨‍🎓 Классов: ${week.schedule?.stats?.totalClasses || 0}`);
      console.log(`    👩‍🏫 Учителей: ${week.lists?.teachers?.length || 0}`);
      console.log("");
    });
  } else {
    console.log(
      "\n📭 Нет загруженных недель. Загрузите расписание через веб-интерфейс."
    );
  }
  
  console.log("\n🔧 НАСТРОЙКИ БЕЗОПАСНОСТИ:");
  console.log(`   • Всего публичных маршрутов: ${corsConfig.publicRoutes.length}`);
  console.log(`   • Защищенных маршрутов (admin only): ${corsConfig.protectedRoutes.length}`);
  console.log(`   • Разрешенных доменов: ${corsConfig.allowedOrigins.length}`);
  console.log(`   • Для изменения настроек отредактируйте файл: ${corsConfigPath}`);
  console.log("\n🔐 ЗАЩИТА ЗАЩИЩЕННЫХ МАРШРУТОВ:");
  console.log(`   • Требуется авторизация: Да`);
  console.log(`   • Требуется роль администратора: Да`);
  console.log(`   • Проверка CORS: Да`);
  console.log(`   • Проверка сессии: Да`);
  console.log(`   • Логирование доступа: Да`);
});

process.on("uncaughtException", (error) => {
  console.error("❌ Необработанная ошибка:", error);
});

process.on("SIGTERM", () => {
  console.log("🛑 Сервер остановлен");
  process.exit(0);
});
