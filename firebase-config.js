// Configuración de Firebase para Chelito y la invitación (proyecto "chelito").
// No es secreta: la seguridad la dan las reglas de Firebase.
window.FIREBASE_CONFIG = {
  apiKey: "AIzaSyAmFkP5dcVvl0vxoSziv8G5WembCVXObNs",
  authDomain: "chelito-54472.firebaseapp.com",
  projectId: "chelito-54472",
  storageBucket: "chelito-54472.firebasestorage.app",
  messagingSenderId: "216901195197",
  appId: "1:216901195197:web:39d93f949489ad8ad86ed4"
};

// Fotos y videos (Cloudinary, plan gratis). cloudName: el «Cloud name» de la cuenta;
// uploadPreset: preset sin firmar (Unsigned) llamado "chelito".
window.CLOUDINARY_CONFIG = {
  cloudName: "rf0mbc9t",
  uploadPreset: "chelito"
};
