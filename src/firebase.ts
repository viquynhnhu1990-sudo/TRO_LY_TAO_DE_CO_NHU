import { initializeApp } from 'firebase/app';
import { getAuth, GoogleAuthProvider, signInWithPopup } from 'firebase/auth';
import { getFirestore, doc, setDoc, getDoc, collection, addDoc, serverTimestamp, query, orderBy, limit, onSnapshot } from 'firebase/firestore';
import firebaseConfig from '../firebase-applet-config.json';

// Initialize Firebase
const app = initializeApp(firebaseConfig);
export const auth = getAuth(app);
export const db = getFirestore(app, firebaseConfig.firestoreDatabaseId);
export const googleProvider = new GoogleAuthProvider();

// Error handling helper
export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId: string | undefined;
    email: string | null | undefined;
    emailVerified: boolean | undefined;
    isAnonymous: boolean | undefined;
    tenantId: string | null | undefined;
    providerInfo: {
      providerId: string;
      displayName: string | null;
      email: string | null;
      photoUrl: string | null;
    }[];
  }
}

export function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null) {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo: auth.currentUser?.providerData.map(provider => ({
        providerId: provider.providerId,
        displayName: provider.displayName,
        email: provider.email,
        photoUrl: provider.photoURL
      })) || []
    },
    operationType,
    path
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

// Usage tracking functions
export async function logUserActivity(event: string, details?: string, profileData?: { fullName?: string, phoneNumber?: string, schoolName?: string }) {
  if (!auth.currentUser) return;

  const uid = auth.currentUser.uid;
  const email = auth.currentUser.email;

  try {
    // Update user profile
    const userRef = doc(db, 'users', uid);
    const userSnap = await getDoc(userRef);
    
    const updateData: any = {
      uid,
      email,
      lastLogin: serverTimestamp(),
    };

    // If new user, set status to pending (unless it's the admin)
    if (!userSnap.exists()) {
      const isAdminEmail = email === "viquynhnhu1990@gmail.com";
      updateData.status = isAdminEmail ? 'approved' : 'pending';
      updateData.role = isAdminEmail ? 'admin' : 'user';
      updateData.createdAt = serverTimestamp();
    }

    if (profileData) {
      if (profileData.fullName) updateData.fullName = profileData.fullName;
      if (profileData.phoneNumber) updateData.phoneNumber = profileData.phoneNumber;
      if (profileData.schoolName) updateData.schoolName = profileData.schoolName;
    }

    await setDoc(userRef, updateData, { merge: true });

    // Add activity log
    const logData: any = {
      uid,
      email,
      event,
      timestamp: serverTimestamp(),
      details: details || ''
    };

    if (profileData) {
      if (profileData.fullName) logData.fullName = profileData.fullName;
      if (profileData.phoneNumber) logData.phoneNumber = profileData.phoneNumber;
      if (profileData.schoolName) logData.schoolName = profileData.schoolName;
    }

    await addDoc(collection(db, 'usage_logs'), logData);
  } catch (error) {
    console.error('Failed to log activity:', error);
  }
}

export async function submitFeedback(rating: number, comment: string) {
  if (!auth.currentUser) return;
  try {
    await addDoc(collection(db, 'feedbacks'), {
      uid: auth.currentUser.uid,
      email: auth.currentUser.email,
      displayName: auth.currentUser.displayName,
      rating,
      comment,
      timestamp: serverTimestamp()
    });
  } catch (error) {
    console.error('Failed to submit feedback:', error);
    throw error;
  }
}
