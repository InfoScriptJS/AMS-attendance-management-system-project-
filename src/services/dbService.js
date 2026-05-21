import { db } from "../firebase";
import { ref, onValue, set, update } from "firebase/database";

/**
 * Service to handle all Firebase Realtime Database operations for the AMS app.
 */

// Save data to a specific path
export const saveData = async (path, data) => {
  try {
    let finalData = data;
    if (data && (path === 'Allocation/attendanceData' || path === 'Allocation/employeeEmails')) {
      const sanitizeKeys = (obj) => {
        if (typeof obj !== 'object' || obj === null) return obj;
        if (Array.isArray(obj)) return obj.map(sanitizeKeys);
        const result = {};
        Object.keys(obj).forEach(key => {
          const cleanKey = key.replace(/[\.\#\$\[\]\/]/g, '');
          result[cleanKey] = sanitizeKeys(obj[key]);
        });
        return result;
      };
      finalData = sanitizeKeys(data);
    }
    await set(ref(db, path), finalData);
  } catch (error) {
    console.error(`Error saving to ${path}:`, error);
  }
};

// Update specific fields in a path
export const updateData = async (path, data) => {
  try {
    await update(ref(db, path), data);
  } catch (error) {
    console.error(`Error updating ${path}:`, error);
  }
};

// Listen for changes on the main paths including Users
export const subscribeToAll = (callbacks) => {
  const paths = ['Dashboard', 'Allocation', 'Timeline', 'Users'];

  const unsubscribes = paths.map(path => {
    return onValue(ref(db, path), (snapshot) => {
      const data = snapshot.val();
      if (data !== null) {
        if (path === 'Dashboard') {
          callbacks.dashboardTodos(data.todos || []);
          if (data.courseDetails) callbacks.courseDetails(data.courseDetails);
        } else if (path === 'Allocation') {
          if (data.attendanceData) callbacks.attendanceData(data.attendanceData);
          if (data.persons) callbacks.persons(data.persons);
          if (data.employeeEmails) callbacks.employeeEmails(data.employeeEmails);
          if (data.courses) callbacks.courses(data.courses);
          if (data.isLocked !== undefined) callbacks.isLocked(data.isLocked);
        } else if (path === 'Timeline') {
          if (data.data) callbacks.timelineData(data.data);
          if (data.dates) callbacks.timelineDates(data.dates);
          if (data.options) callbacks.timelineOptions(data.options);
        } else if (path === 'Users') {
          callbacks.allUsers(data);
        }
      }
    });
  });

  return () => unsubscribes.forEach(unsub => unsub());
};
