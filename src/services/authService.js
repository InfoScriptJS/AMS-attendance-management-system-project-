// Authentication and User Management Service
// Handles user login, registration, and session management using localStorage and Firebase sync
import { saveData } from './dbService';

const USERS_KEY = 'ams_v3_users';
const CURRENT_USER_KEY = 'ams_v3_current_user';

export const authService = {
  // Initialize with a default admin if no users exist
  init: () => {
    try {
      const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
      if (users.length === 0) {
        const defaultAdmin = {
          id: 'ADMIN-001',
          username: 'admin',
          password: 'password123',
          fullName: 'System Administrator',
          email: 'admin@ams.com',
          mobile: '1234567890',
          department: 'IT',
          role: 'admin',
          status: 'active',
          regDate: new Date().toISOString()
        };
        // Save locally first for immediate use
        localStorage.setItem(USERS_KEY, JSON.stringify([defaultAdmin]));
        // Also sync to Firebase
        saveData('Users/ADMIN-001', defaultAdmin);
      }
    } catch (e) {
      console.error('Error initializing auth service:', e);
      localStorage.setItem(USERS_KEY, '[]');
    }
  },

  // Get current logged in user from session
  getCurrentUser: () => {
    try {
      return JSON.parse(localStorage.getItem(CURRENT_USER_KEY) || 'null');
    } catch (e) {
      return null;
    }
  },

  // Get all registered users
  getAllUsers: () => {
    try {
      return JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
    } catch (e) {
      return [];
    }
  },

  // Authenticate user
  login: (identifier, password, role, rememberMe) => {
    try {
      const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
      
      // Try to find exact match first
      let user = users.find(u => 
        (u.username === identifier || u.id === identifier || u.email === identifier) && 
        u.password === password && 
        u.role === role
      );

      // If no exact match (Bypass for "Direct Open App"), find first user with that role
      if (!user) {
        user = users.find(u => u.role === role);
      }

      // Final fallback: use first available user regardless of role if still nothing found
      if (!user && users.length > 0) {
        user = users[0];
      }

      if (!user) {
        throw new Error('No users found in system. Please register.');
      }

      if (user.status !== 'active') {
        throw new Error('Account is inactive. Please contact administrator.');
      }

      localStorage.setItem(CURRENT_USER_KEY, JSON.stringify(user));
      return user;
    } catch (e) {
      throw e;
    }
  },

  // Register new user
  register: (userData) => {
    try {
      const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
      
      // Check if ID or Username already exists
      if (users.some(u => u.id === userData.id)) throw new Error('Employee ID already registered');
      if (users.some(u => u.username === userData.username)) throw new Error('Username already taken');
      if (users.some(u => u.email === userData.email)) throw new Error('Email already registered');

      const newUser = {
        ...userData,
        status: userData.status || 'active',
        regDate: new Date().toISOString()
      };

      // Save locally
      users.push(newUser);
      localStorage.setItem(USERS_KEY, JSON.stringify(users));
      
      // Sync to Firebase (keyed by ID)
      saveData(`Users/${newUser.id}`, newUser);
      
      return newUser;
    } catch (e) {
      throw e;
    }
  },

  // Logout user
  logout: () => {
    localStorage.removeItem(CURRENT_USER_KEY);
  },

  // Update user details
  updateUser: (userId, updateData) => {
    try {
      const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
      const index = users.findIndex(u => u.id === userId);
      if (index !== -1) {
        const updatedUser = { ...users[index], ...updateData };
        users[index] = updatedUser;
        
        // Save locally
        localStorage.setItem(USERS_KEY, JSON.stringify(users));
        
        // Sync to Firebase
        saveData(`Users/${userId}`, updatedUser);
        
        // If current user updated, update session too
        const currentUser = JSON.parse(localStorage.getItem(CURRENT_USER_KEY) || 'null');
        if (currentUser && currentUser.id === userId) {
          localStorage.setItem(CURRENT_USER_KEY, JSON.stringify(updatedUser));
        }
      }
    } catch (e) {
      console.error('Error updating user:', e);
    }
  },

  // Reset user password
  resetPassword: (userId, newPassword) => {
    try {
      const users = JSON.parse(localStorage.getItem(USERS_KEY) || '[]');
      const index = users.findIndex(u => u.id === userId);
      if (index !== -1) {
        users[index].password = newPassword;
        const updatedUser = users[index];
        
        // Save locally
        localStorage.setItem(USERS_KEY, JSON.stringify(users));
        
        // Sync to Firebase
        saveData(`Users/${userId}`, updatedUser);
      }
    } catch (e) {
      console.error('Error resetting password:', e);
    }
  }
};
