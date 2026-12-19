
const DB_NAME = "emekel_writer_db";
const DB_VERSION = 1;
const SNAPSHOT_LIMIT = 30;

let databasePromise;

function openDatabase() {
    if (databasePromise) return databasePromise;

    databasePromise = new Promise((resolve, reject) => {
        const request = indexedDB.open(DB_NAME, DB_VERSION);

        request.onupgradeneeded = () => {
            const db = request.result;

            if (!db.objectStoreNames.contains("documents")) {
                const documents = db.createObjectStore("documents", {
                    keyPath: "id"
                });

                documents.createIndex("updatedAt", "updatedAt");
            }

            if (!db.objectStoreNames.contains("snapshots")) {
                const snapshots = db.createObjectStore("snapshots", {
                    keyPath: "id"
                });

                snapshots.createIndex("documentId", "documentId");
                snapshots.createIndex("savedAt", "savedAt");
            }
        };

        request.onsuccess = () => {
            const db = request.result;

            db.onversionchange = () => {
                db.close();
                databasePromise = null;
            };

            resolve(db);
        };

        request.onerror = () => {
            databasePromise = null;
            reject(request.error);
        };

        request.onblocked = () => {
            console.warn("Close other Emekel Writer tabs to upgrade storage.");
        };
    });

    return databasePromise;
}

function makeId() {
    return crypto.randomUUID
        ? crypto.randomUUID()
        : `${Date.now()}-${Math.random().toString(36).slice(2)}`;
}

function runTransaction(storeName, mode, operation) {
    return openDatabase().then(db => new Promise((resolve, reject) => {
        const transaction = db.transaction(storeName, mode);
        const store = transaction.objectStore(storeName);

        let result;

        try {
            result = operation(store);
        } catch (error) {
            reject(error);
            return;
        }

        transaction.oncomplete = () => resolve(result?.result);
        transaction.onerror = () => reject(transaction.error);
        transaction.onabort = () => reject(transaction.error);
    }));
}

// SAVE OR UPDATE A DOCUMENT
export async function saveDocument(document) {
    if (!document || !document.id) {
        throw new Error("A document ID is required.");
    }

    const now = Date.now();

    const existing = await getDocument(document.id);

    const record = {
        ...document,
        title: document.title || "Untitled document",
        content: document.content ?? "",
        createdAt: document.createdAt || existing?.createdAt || now,
        updatedAt: now
    };

    await runTransaction("documents", "readwrite", store => {
        return store.put(record);
    });

    return record;
}

// GET ONE DOCUMENT
export async function getDocument(id) {
    return runTransaction("documents", "readonly", store => {
        return store.get(id);
    });
}

// GET ALL DOCUMENTS
export async function getAllDocuments() {
    const records = await runTransaction("documents", "readonly", store => {
        return store.getAll();
    });

    return (records || []).sort(
        (a, b) => (b.updatedAt || 0) - (a.updatedAt || 0)
    );
}

// DELETE DOCUMENT AND ITS SNAPSHOTS
export async function deleteDocument(id) {
    const db = await openDatabase();

    return new Promise((resolve, reject) => {
        const transaction = db.transaction(
            ["documents", "snapshots"],
            "readwrite"
        );

        transaction.objectStore("documents").delete(id);

        const snapshots = transaction.objectStore("snapshots");
        const index = snapshots.index("documentId");
        const request = index.openCursor(IDBKeyRange.only(id));

        request.onsuccess = () => {
            const cursor = request.result;
            if (cursor) {
                cursor.delete();
                cursor.continue();
            }
        };

        transaction.oncomplete = () => resolve(true);
        transaction.onerror = () => reject(transaction.error);
    });
}

// CREATE A RECOVERY SNAPSHOT
export async function createSnapshot(document) {
    if (!document?.id) {
        throw new Error("Cannot snapshot a document without an ID.");
    }

    const snapshot = {
        id: makeId(),
        documentId: document.id,
        title: document.title || "Untitled document",
        content: document.content ?? "",
        savedAt: Date.now()
    };

    await runTransaction("snapshots", "readwrite", store => {
        return store.put(snapshot);
    });

    await pruneSnapshots(document.id);

    return snapshot;
}

// KEEP ONLY THE MOST RECENT SNAPSHOTS
async function pruneSnapshots(documentId) {
    const all = await getSnapshots(documentId);

    if (all.length <= SNAPSHOT_LIMIT) return;

    const oldSnapshots = all.slice(SNAPSHOT_LIMIT);

    await runTransaction("snapshots", "readwrite", store => {
        oldSnapshots.forEach(snapshot => store.delete(snapshot.id));
    });
}

// GET DOCUMENT SNAPSHOTS
export async function getSnapshots(documentId) {
    const records = await runTransaction("snapshots", "readonly", store => {
        return store.index("documentId").getAll(documentId);
    });

    return (records || []).sort(
        (a, b) => b.savedAt - a.savedAt
    );
}

// RESTORE A SNAPSHOT
export async function restoreSnapshot(snapshotId) {
    const snapshot = await runTransaction(
        "snapshots",
        "readonly",
        store => store.get(snapshotId)
    );

    if (!snapshot) {
        throw new Error("Recovery snapshot not found.");
    }

    const current = await getDocument(snapshot.documentId);

    if (!current) {
        throw new Error("Original document no longer exists.");
    }

    // Preserve the current version before restoring an older one.
    await createSnapshot(current);

    return saveDocument({
        ...current,
        title: snapshot.title,
        content: snapshot.content
    });
}

// ASK THE BROWSER TO PRESERVE STORAGE
export async function requestPersistentStorage() {
    if (!navigator.storage?.persist) return false;

    try {
        return await navigator.storage.persist();
    } catch {
        return false;
    }
}

// CHECK STORAGE USAGE
export async function getStorageStatus() {
    if (!navigator.storage?.estimate) {
        return {
            supported: false,
            usage: null,
            quota: null
        };
    }

    const estimate = await navigator.storage.estimate();

    return {
        supported: true,
        usage: estimate.usage || 0,
        quota: estimate.quota || 0
    };
}
