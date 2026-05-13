import { initializeApp } from "firebase/app";
import { getDatabase } from "firebase/database";

const firebaseConfig = {
  apiKey: "AIzaSyCPPshJZyzLfd2sHwFjF0JlXX_kkfNfTog",
  authDomain: "ams2026-a5f22.firebaseapp.com",
  projectId: "ams2026-a5f22",
  storageBucket: "ams2026-a5f22.firebasestorage.app",
  messagingSenderId: "1042505586087",
  appId: "1:1042505586087:web:1e29a8264fcd3e76c1d282",
  measurementId: "G-NG0382HYH8",
  databaseURL: "https://ams2026-a5f22-default-rtdb.firebaseio.com"
};

// Initialize Firebase
const app = initializeApp(firebaseConfig);

// Initialize Realtime Database and get a reference to the service
export const db = getDatabase(app);
