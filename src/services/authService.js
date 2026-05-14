import { saveData } from './dbService';

const USERS_KEY = 'ams_v3_users';
const SESSION_KEY = 'ams_v3_session';

const hashPassword = (pwd) => {
  let hash = 0;
  for (let i = 0; i < pwd.length; i++) {
    hash = (hash << 5) - hash + pwd.charCodeAt(i);
    hash |= 0;
  }
  return hash.toString();
};

const syncToBackend = (users) => {
  // Convert array to object for Firebase (indexed by id)
  const userMap = {};
  users.forEach(u => {
    userMap[u.id] = u;
  });
  saveData('Users', userMap);
};

export const authService = {
  init: () => {
    const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
    if (!users.find(u => u.id === 'admin001')) {
      const defaultAdmin = {
        id: 'admin001',
        fullName: 'Global Administrator',
        email: 'admin@ams.com',
        mobile: '9876543210',
        department: 'IT & Management',
        username: 'admin001',
        password: hashPassword('Admin@123'),
        role: 'admin',
        status: 'active',
        regDate: new Date().toISOString(),
        lastLogin: null
      };
      users.push(defaultAdmin);
      localStorage.setItem(USERS_KEY, JSON.stringify(users));
      syncToBackend(users);
    }
  },

  register: (userData) => {
    const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
    if (users.find(u => u.email === userData.email || u.username === userData.username || u.id === userData.id)) {
      throw new Error('User already exists (ID, Email, or Username)');
    }

    const newUser = {
      ...userData,
      password: hashPassword(userData.password),
      status: userData.status || 'active',
      regDate: new Date().toISOString(),
      lastLogin: null
    };

    users.push(newUser);
    localStorage.setItem(USERS_KEY, JSON.stringify(users));
    syncToBackend(users);
    return newUser;
  },

  login: (identifier, password, requiredRole, rememberMe) => {
    const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
    const hashed = hashPassword(password);
    const user = users.find(u => 
      (u.email === identifier || u.username === identifier || u.id === identifier) && 
      u.password === hashed
    );

    if (!user) throw new Error('Invalid Credentials');
    if (user.role !== requiredRole) throw new Error(`Access Denied: This panel is for ${requiredRole}s only.`);
    if (user.status !== 'active') throw new Error('Account is inactive. Contact Admin.');

    user.lastLogin = new Date().toISOString();
    localStorage.setItem(USERS_KEY, JSON.stringify(users));
    syncToBackend(users);

    const session = { ...user };
    delete session.password;
    
    const storage = rememberMe ? localStorage : sessionStorage;
    storage.setItem(SESSION_KEY, JSON.stringify(session));
    return session;
  },

  logout: () => {
    localStorage.removeItem(SESSION_KEY);
    sessionStorage.removeItem(SESSION_KEY);
  },

  getCurrentUser: () => {
    return JSON.parse(localStorage.getItem(SESSION_KEY) || sessionStorage.getItem(SESSION_KEY));
  },

  getAllUsers: () => JSON.parse(localStorage.getItem(USERS_KEY) || '[]'),
  
  updateUser: (userId, updates) => {
    const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
    const idx = users.findIndex(u => u.id === userId);
    if (idx !== -1) {
      users[idx] = { ...users[idx], ...updates };
      localStorage.setItem(USERS_KEY, JSON.stringify(users));
      syncToBackend(users);
    }
  },

  resetPassword: (userId, newPassword) => {
    const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
    const idx = users.findIndex(u => u.id === userId);
    if (idx !== -1) {
      users[idx].password = hashPassword(newPassword);
      localStorage.setItem(USERS_KEY, JSON.stringify(users));
      syncToBackend(users);
    }
  }
};
