const admin = require('firebase-admin');
const serviceAccount = require('./serviceAccountKey.json');
const testUsers = require('./user_seed.json'); // Adjusted to match your singular file name!

// Initialize Firebase Admin SDK
admin.initializeApp({
  credential: admin.credential.cert(serviceAccount)
});

const db = admin.firestore();

async function seedUsersCollection() {
  console.log("🚀 Starting test data upload with Auto-IDs...");
  
  // Pointing to your subcollection path: bolocboloc/bolocboloc/users
  const collectionRef = db.collection('bolocboloc').doc('bolocboloc').collection('users');

  for (const user of testUsers) {
    try {
      // .add() automatically tells Firestore to generate a unique hash ID (like 'h7X9K2mLpq...')
      const docRef = await collectionRef.add(user);
      console.log(`✅ Uploaded ${user.user_email} -> Auto-ID: ${docRef.id}`);
    } catch (error) {
      console.error(`❌ Failed to upload user ${user.user_email}:`, error);
    }
  }

  console.log("\n🎉 All test data has been successfully pushed with Auto-IDs!");
  process.exit();
}

seedUsersCollection();  