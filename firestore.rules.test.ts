import { readFileSync } from 'node:fs';
import {
  assertFails,
  assertSucceeds,
  initializeTestEnvironment,
  RulesTestEnvironment,
} from '@firebase/rules-unit-testing';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  updateDoc,
  where,
} from 'firebase/firestore';

let testEnv: RulesTestEnvironment;

const ALICE_UID = 'alice_uid_1';
const ALICE_EMAIL = 'alice@example.com';
const BOB_UID = 'bob_uid_2';
const BOB_EMAIL = 'bob@example.com';

function validDocPayload(docId: string, uid = ALICE_UID, email = ALICE_EMAIL) {
  return {
    id: docId,
    ownerId: uid,
    userEmail: email,
    title: 'تقرير المبيعات 2026',
    mode: 'word',
    format: 'docx',
    contentHtml: '<p dir="rtl">محتوى تجريبي</p>',
    wordState: { title: 'تقرير المبيعات 2026', direction: 'rtl' },
    excelState: null,
    createdAt: serverTimestamp(),
    updatedAt: serverTimestamp(),
  };
}

describe('Firestore Security Rules — Dirty Dozen & Owner Isolation', () => {
  beforeAll(async () => {
    testEnv = await initializeTestEnvironment({
      projectId: 'word-excel-security-test',
      firestore: {
        rules: readFileSync('firestore.rules', 'utf8'),
      },
    });
  });

  afterAll(async () => {
    await testEnv.cleanup();
  });

  beforeEach(async () => {
    await testEnv.clearFirestore();
  });

  test('1. Unauthenticated write is denied', async () => {
    const db = testEnv.unauthenticatedContext().firestore();
    await assertFails(setDoc(doc(db, 'documents', 'doc_unauth'), validDocPayload('doc_unauth')));
  });

  test('2. Non-ASCII document ID (word_فضيلة) is denied', async () => {
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertFails(setDoc(doc(db, 'documents', 'word_فضيلة'), validDocPayload('word_فضيلة')));
  });

  test('3. Oversized (>128 char) document ID is denied', async () => {
    const longId = 'doc_' + 'a'.repeat(130);
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertFails(setDoc(doc(db, 'documents', longId), validDocPayload(longId)));
  });

  test('4. Owner spoofing on create is denied', async () => {
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertFails(setDoc(doc(db, 'documents', 'doc_spoof'), validDocPayload('doc_spoof', BOB_UID, ALICE_EMAIL)));
  });

  test('5. Unverified email write is denied', async () => {
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: false }).firestore();
    await assertFails(setDoc(doc(db, 'documents', 'doc_unverified'), validDocPayload('doc_unverified')));
  });

  test('6. Shadow field injection on create is denied', async () => {
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertFails(
      setDoc(doc(db, 'documents', 'doc_shadow'), {
        ...validDocPayload('doc_shadow'),
        isAdmin: true,
      })
    );
  });

  test('7. Client-forged createdAt timestamp on create is denied', async () => {
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertFails(
      setDoc(doc(db, 'documents', 'doc_time'), {
        ...validDocPayload('doc_time'),
        createdAt: Timestamp.fromDate(new Date('2020-01-01T00:00:00Z')),
      })
    );
  });

  test('8. Invalid mode enum on create is denied', async () => {
    const db = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertFails(
      setDoc(doc(db, 'documents', 'doc_mode'), {
        ...validDocPayload('doc_mode'),
        mode: 'executable',
      })
    );
  });

  test('9. Cross-user document get is denied', async () => {
    const aliceDb = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertSucceeds(setDoc(doc(aliceDb, 'documents', 'doc_alice_1'), validDocPayload('doc_alice_1')));

    const bobDb = testEnv.authenticatedContext(BOB_UID, { email: BOB_EMAIL, email_verified: true }).firestore();
    await assertFails(getDoc(doc(bobDb, 'documents', 'doc_alice_1')));
  });

  test('10. Unscoped collection list query is denied; owner-scoped query succeeds', async () => {
    const aliceDb = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertSucceeds(setDoc(doc(aliceDb, 'documents', 'doc_alice_2'), validDocPayload('doc_alice_2')));

    const bobDb = testEnv.authenticatedContext(BOB_UID, { email: BOB_EMAIL, email_verified: true }).firestore();
    await assertFails(getDocs(collection(bobDb, 'documents')));
    await assertSucceeds(getDocs(query(collection(aliceDb, 'documents'), where('ownerId', '==', ALICE_UID))));
  });

  test('11. Immutable ownerId and createdAt tampering on update is denied', async () => {
    const aliceDb = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertSucceeds(setDoc(doc(aliceDb, 'documents', 'doc_alice_3'), validDocPayload('doc_alice_3')));

    await assertFails(
      updateDoc(doc(aliceDb, 'documents', 'doc_alice_3'), {
        ownerId: BOB_UID,
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      updateDoc(doc(aliceDb, 'documents', 'doc_alice_3'), {
        createdAt: Timestamp.fromDate(new Date('2021-01-01T00:00:00Z')),
        updatedAt: serverTimestamp(),
      })
    );
  });

  test('12. Value poisoning and undeclared keys on update are denied; valid rename & delete succeed', async () => {
    const aliceDb = testEnv.authenticatedContext(ALICE_UID, { email: ALICE_EMAIL, email_verified: true }).firestore();
    await assertSucceeds(setDoc(doc(aliceDb, 'documents', 'doc_alice_4'), validDocPayload('doc_alice_4')));

    await assertFails(
      updateDoc(doc(aliceDb, 'documents', 'doc_alice_4'), {
        title: 12345 as unknown as string,
        updatedAt: serverTimestamp(),
      })
    );

    await assertFails(
      updateDoc(doc(aliceDb, 'documents', 'doc_alice_4'), {
        title: 'عنوان صالح',
        shadowKey: 'evil',
        updatedAt: serverTimestamp(),
      })
    );

    await assertSucceeds(
      updateDoc(doc(aliceDb, 'documents', 'doc_alice_4'), {
        title: 'عنوان محدث',
        updatedAt: serverTimestamp(),
      })
    );

    await assertSucceeds(deleteDoc(doc(aliceDb, 'documents', 'doc_alice_4')));
  });
});
