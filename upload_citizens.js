const admin = require('firebase-admin');
const xlsx = require('xlsx');
const serviceAccount = require('./serviceAccountKey.json');

admin.initializeApp({
  credential: admin.credential.cert(serviceAccount)
});

const db = admin.firestore();

// ── Get next sequential BAR-BLC-XXXX ID ───────────────────────
async function getNextCitizenId(collectionRef) {
  const snapshot = await collectionRef.get();

  let maxNum = 0;
  snapshot.docs.forEach(doc => {
    const match = doc.id.match(/BAR-BLC-(\d{4})/);
    if (match) {
      const num = parseInt(match[1]);
      if (num > maxNum) maxNum = num;
    }
  });

  const next = maxNum + 1;
  if (next > 9999) throw new Error('ID limit reached (BAR-BLC-9999)');
  return `BAR-BLC-${String(next).padStart(4, '0')}`;
}

// ── Default document shape — every field always present ───────
function buildCitizenDoc(raw = {}) {
  return {
    cit_fname:            raw.cit_fname            ?? "",
    cit_mname:            raw.cit_mname            ?? "",
    cit_lname:            raw.cit_lname            ?? "",
    cit_extname:          raw.cit_extname          ?? "",
    cit_gender:           raw.cit_gender           ?? "",
    cit_birthdate:        raw.cit_birthdate        ?? null,
    cit_marital_status:   raw.cit_marital_status   ?? "",
    cit_citizenship:      raw.cit_citizenship      ?? "",
    cit_religion:         raw.cit_religion         ?? "",
    cit_blood_type:       raw.cit_blood_type       ?? "",
    cit_purok:            raw.cit_purok            ?? "",
    cit_contact_num:      raw.cit_contact_num      ?? "",
    cit_email:            raw.cit_email            ?? "",
    cit_philsys:          raw.cit_philsys          ?? "",
    cit_education:        raw.cit_education        ?? "",
    cit_job:              raw.cit_job              ?? "",
    cit_monthly_income:   raw.cit_monthly_income   ?? "",
    cit_pic:              raw.cit_pic              ?? "",
    cit_4ps_member:       raw.cit_4ps_member       ?? false,
    cit_pwd_member:       raw.cit_pwd_member       ?? false,
    cit_voter:            raw.cit_voter            ?? false,
    cit_skills:           raw.cit_skills           ?? [],
    cit_family:           raw.cit_family           ?? [],
    cit_brgy_involvement: raw.cit_brgy_involvement ?? [],
  };
}

async function uploadCitizens() {
  console.log("📂 Reading citizens Excel file...");

  try {
    const workbook = xlsx.readFile('./citizens_data.xlsx');
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const jsonData = xlsx.utils.sheet_to_json(worksheet, { defval: "" });

    console.log(`📊 Found ${jsonData.length} rows. Processing...\n`);

    const collectionRef = db.collection('bolocboloc').doc('bolocboloc').collection('citizens');

    let uploaded = 0;
    let skipped  = 0;

    for (const row of jsonData) {

      // ── 1. Date fields ──────────────────────────────────────
      const dateFields = ['cit_birthdate'];
      for (const field of dateFields) {
        if (row[field] && row[field] !== "") {
          let parsed;
          if (typeof row[field] === 'number') {
            parsed = new Date((row[field] - 25569) * 86400 * 1000);
          } else {
            parsed = new Date(row[field]);
          }
          row[field] = !isNaN(parsed)
            ? admin.firestore.Timestamp.fromDate(parsed)
            : null;
        } else {
          row[field] = null;
        }
      }

      // ── 2. Boolean fields ───────────────────────────────────
      const boolFields = ['cit_4ps_member', 'cit_pwd_member', 'cit_voter'];
      for (const field of boolFields) {
        if (row[field] !== undefined && row[field] !== "") {
          row[field] = typeof row[field] === 'string'
            ? row[field].toLowerCase() === 'true'
            : Boolean(row[field]);
        } else {
          row[field] = false;
        }
      }

      // ── 3. Array fields ─────────────────────────────────────
      const arrayFields = ['cit_skills', 'cit_family', 'cit_brgy_involvement'];
      for (const field of arrayFields) {
        if (row[field] && typeof row[field] === 'string' && row[field].trim() !== "") {
          row[field] = row[field].split(',').map(i => i.trim()).filter(Boolean);
        } else {
          row[field] = [];
        }
      }

      // ── 4. Name capitalization ──────────────────────────────
      const nameFields = ['cit_fname', 'cit_mname', 'cit_lname'];
      for (const field of nameFields) {
        if (row[field] && row[field].trim() !== "") {
          row[field] = row[field].trim()
            .toLowerCase()
            .split(' ')
            .map(w => w.charAt(0).toUpperCase() + w.slice(1))
            .join(' ');
        }
      }

      // ── 5. Gender normalization ─────────────────────────────
      if (row.cit_gender && row.cit_gender.trim() !== "") {
        const first = row.cit_gender.trim().toLowerCase().charAt(0);
        row.cit_gender = first === 'm' ? "Male"
                       : first === 'f' ? "Female"
                       : row.cit_gender.trim();
      } else {
        row.cit_gender = "";
      }

      // ── 6. Trim all string fields ───────────────────────────
      const stringFields = [
        'cit_extname', 'cit_marital_status', 'cit_citizenship',
        'cit_religion', 'cit_blood_type', 'cit_purok',
        'cit_contact_num', 'cit_email', 'cit_philsys',
        'cit_education', 'cit_job', 'cit_monthly_income', 'cit_pic'
      ];
      for (const field of stringFields) {
        if (row[field] && typeof row[field] === 'string') {
          row[field] = row[field].trim();
        }
      }

      // ── 7. Build full doc ───────────────────────────────────
      const citizenDoc = buildCitizenDoc(row);

      // ── 8. Duplicate check (fname + lname + bdate) ──────────
      const existing = await collectionRef
        .where('cit_fname', '==', citizenDoc.cit_fname)
        .where('cit_lname', '==', citizenDoc.cit_lname)
        .get();

      // Filter by bdate in JS to avoid needing a composite index
      const isDuplicate = existing.docs.some(doc => {
        const d = doc.data();
        const existingBdate = d.cit_birthdate?.toMillis?.() ?? null;
        const newBdate      = citizenDoc.cit_birthdate?.toMillis?.() ?? null;
        return existingBdate === newBdate;
      });

      if (isDuplicate) {
        console.log(`⚠️  Skipped duplicate: ${citizenDoc.cit_fname} ${citizenDoc.cit_lname}`);
        skipped++;
        continue;
      }

      // ── 9. Get next ID and upload ───────────────────────────
      const docId = await getNextCitizenId(collectionRef);
      await collectionRef.doc(docId).set(citizenDoc);

      const name = `${citizenDoc.cit_fname || '?'} ${citizenDoc.cit_lname || '?'}`;
      console.log(`✅ ${docId}  →  ${name}`);
      uploaded++;
    }

    console.log(`\n🎉 Done! ${uploaded} uploaded, ${skipped} skipped as duplicates.`);
    process.exit(0);

  } catch (err) {
    console.error("❌ Error:", err);
    process.exit(1);
  }
}

uploadCitizens();