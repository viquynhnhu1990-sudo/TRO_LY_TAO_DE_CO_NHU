
import { db, auth } from '../firebase';
import { collection, addDoc, getDocs, deleteDoc, doc, query, where, serverTimestamp } from 'firebase/firestore';

export interface LibraryFile {
  id: string;
  name: string;
  type: string;
  size: number;
  data?: string; // Base64 string for Firestore storage (limit 1MB)
  uploadedAt: any;
  userId: string;
}

const COLLECTION_NAME = 'library_files';

export const saveFileToLibrary = async (file: File): Promise<LibraryFile> => {
  if (!auth.currentUser) throw new Error("User not authenticated");

  // Convert file to Base64
  const base64 = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.readAsDataURL(file);
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = error => reject(error);
  });

  // Check size (Firestore limit is 1MB per document)
  if (file.size > 1024 * 1024) {
    throw new Error("File quá lớn (tối đa 1MB). Vui lòng sử dụng file nhỏ hơn.");
  }

  const libraryFile = {
    name: file.name,
    type: file.type,
    size: file.size,
    data: base64,
    uploadedAt: serverTimestamp(),
    userId: auth.currentUser.uid,
  };

  const docRef = await addDoc(collection(db, COLLECTION_NAME), libraryFile);
  
  return {
    id: docRef.id,
    ...libraryFile,
    uploadedAt: new Date().toISOString(),
  } as LibraryFile;
};

export const getAllFilesFromLibrary = async (): Promise<LibraryFile[]> => {
  if (!auth.currentUser) return [];

  const q = query(collection(db, COLLECTION_NAME), where('userId', '==', auth.currentUser.uid));
  const snapshot = await getDocs(q);
  
  return snapshot.docs.map(doc => ({
    id: doc.id,
    ...doc.data(),
    uploadedAt: doc.data().uploadedAt?.toDate?.()?.toISOString() || new Date().toISOString(),
  })) as LibraryFile[];
};

export const deleteFileFromLibrary = async (id: string): Promise<void> => {
  await deleteDoc(doc(db, COLLECTION_NAME, id));
};
