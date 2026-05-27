/**
 * GuidancePlusNI CRM — PostgreSQL Database Layer
 */

require("dotenv").config();
const { Pool } = require("pg");

const pool = new Pool({
  host: process.env.PGHOST || "localhost",
  port: Number(process.env.PGPORT || 5432),
  database: process.env.PGDATABASE || "guidanceplusni_crm",
  user: process.env.PGUSER || "postgres",
  password: process.env.PGPASSWORD || "postgres123",
});

const TABLES = ["immigration", "student", "lead", "employer", "emails"];

async function init() {
  // Main CRM tables
  for (const table of TABLES) {
    await pool.query(`
      CREATE TABLE IF NOT EXISTS ${table} (
        _id TEXT PRIMARY KEY,
        data JSONB NOT NULL,
        _created_at TIMESTAMPTZ DEFAULT NOW(),
        _updated_at TIMESTAMPTZ DEFAULT NOW()
      );
    `);
  }

  // Documents table
  await pool.query(`
    CREATE TABLE IF NOT EXISTS documents (
      _id TEXT PRIMARY KEY,
      module_id TEXT NOT NULL,
      record_id TEXT NOT NULL,
      data JSONB NOT NULL,
      uploaded_at TIMESTAMPTZ DEFAULT NOW()
    );
  `);

  // Users table for authentication
  await pool.query(`
    CREATE TABLE IF NOT EXISTS users (
      _id TEXT PRIMARY KEY,
      email TEXT UNIQUE NOT NULL,
      name TEXT,
      password_hash TEXT,
      google_id TEXT UNIQUE,
      provider TEXT DEFAULT 'email',
      created_at TIMESTAMPTZ DEFAULT NOW(),
      updated_at TIMESTAMPTZ DEFAULT NOW()
    );
  `);

  console.log("[DB] PostgreSQL tables ready");
}

function makeId() {
  return `${Date.now()}_${Math.random().toString(36).slice(2)}`;
}

function fromRow(row) {
  return {
    ...row.data,
    _id: row._id,
    _createdAt: row._created_at,
    _updatedAt: row._updated_at,
  };
}

class Collection {
  constructor(name) {
    this.name = name;
  }

  async all() {
    const result = await pool.query(
      `SELECT * FROM ${this.name} ORDER BY _created_at DESC`
    );
    return result.rows.map(fromRow);
  }

  async findById(id) {
    const result = await pool.query(
      `SELECT * FROM ${this.name} WHERE _id = $1`,
      [String(id)]
    );

    return result.rows[0] ? fromRow(result.rows[0]) : null;
  }

  async find(predicate) {
    const records = await this.all();
    return records.filter(predicate);
  }

  async insert(data) {
    const id = data._id || makeId();
    const now = new Date().toISOString();

    const record = {
      ...data,
      _id: id,
      _createdAt: data._createdAt || now,
      _updatedAt: now,
    };

    await pool.query(
      `INSERT INTO ${this.name} (_id, data, _created_at, _updated_at)
       VALUES ($1, $2, $3, $4)`,
      [id, record, record._createdAt, record._updatedAt]
    );

    return record;
  }

  async update(id, data) {
    const existing = await this.findById(id);

    if (!existing) return null;

    const updated = {
      ...existing,
      ...data,
      _id: existing._id,
      _createdAt: existing._createdAt,
      _updatedAt: new Date().toISOString(),
    };

    await pool.query(
      `UPDATE ${this.name}
       SET data = $1, _updated_at = $2
       WHERE _id = $3`,
      [updated, updated._updatedAt, String(id)]
    );

    return updated;
  }

  async upsert(id, data) {
    const existing = await this.findById(id);

    if (existing) {
      return this.update(id, data);
    }

    return this.insert({
      ...data,
      _id: id,
    });
  }

  async delete(id) {
    const result = await pool.query(
      `DELETE FROM ${this.name} WHERE _id = $1`,
      [String(id)]
    );

    return result.rowCount > 0;
  }

  async count() {
    const result = await pool.query(
      `SELECT COUNT(*) FROM ${this.name}`
    );

    return Number(result.rows[0].count);
  }

  async patch(id, fields) {
    return this.update(id, fields);
  }
}

class DocumentCollection {
  async forRecord(moduleId, recordId) {
    const result = await pool.query(
      `SELECT * FROM documents
       WHERE module_id = $1
       AND record_id = $2
       ORDER BY uploaded_at DESC`,
      [moduleId, String(recordId)]
    );

    return result.rows.map(row => ({
      ...row.data,
      _id: row._id,
      moduleId: row.module_id,
      recordId: row.record_id,
      uploadedAt: row.uploaded_at,
    }));
  }

  async insert(moduleId, recordId, docData) {
    const id = makeId();

    const doc = {
      ...docData,
      _id: id,
      moduleId,
      recordId: String(recordId),
      uploadedAt: new Date().toISOString(),
    };

    await pool.query(
      `INSERT INTO documents
       (_id, module_id, record_id, data, uploaded_at)
       VALUES ($1, $2, $3, $4, $5)`,
      [id, moduleId, String(recordId), doc, doc.uploadedAt]
    );

    return doc;
  }

  async update(docId, fields) {
    const result = await pool.query(
      `SELECT * FROM documents WHERE _id = $1`,
      [docId]
    );

    if (!result.rows[0]) return null;

    const oldDoc = result.rows[0];

    const updated = {
      ...oldDoc.data,
      ...fields,
      _id: oldDoc._id,
    };

    await pool.query(
      `UPDATE documents
       SET data = $1
       WHERE _id = $2`,
      [updated, docId]
    );

    return updated;
  }

  async delete(docId) {
    const result = await pool.query(
      `DELETE FROM documents WHERE _id = $1`,
      [docId]
    );

    return result.rowCount > 0;
  }

  async deleteForRecord(moduleId, recordId) {
    await pool.query(
      `DELETE FROM documents
       WHERE module_id = $1
       AND record_id = $2`,
      [moduleId, String(recordId)]
    );
  }

  async countForRecord(moduleId, recordId) {
    const result = await pool.query(
      `SELECT COUNT(*) FROM documents
       WHERE module_id = $1
       AND record_id = $2`,
      [moduleId, String(recordId)]
    );

    return Number(result.rows[0].count);
  }
}

/**
 * Users Authentication Helper
 */

const users = {
  async findByEmail(email) {
    const result = await pool.query(
      `SELECT * FROM users
       WHERE LOWER(email) = LOWER($1)`,
      [email]
    );

    return result.rows[0] || null;
  },

  async findByGoogleId(googleId) {
    const result = await pool.query(
      `SELECT * FROM users
       WHERE google_id = $1`,
      [googleId]
    );

    return result.rows[0] || null;
  },

  async findById(id) {
    const result = await pool.query(
      `SELECT * FROM users
       WHERE _id = $1`,
      [id]
    );

    return result.rows[0] || null;
  },

  async create(user) {
    const id = user._id || makeId();

    const result = await pool.query(
      `INSERT INTO users
       (_id, email, name, password_hash, google_id, provider)
       VALUES ($1, $2, $3, $4, $5, $6)
       RETURNING *`,
      [
        id,
        user.email,
        user.name || null,
        user.password_hash || null,
        user.google_id || null,
        user.provider || "email",
      ]
    );

    return result.rows[0];
  },

  async update(id, fields) {
    const existing = await this.findById(id);

    if (!existing) return null;

    const updated = {
      name: fields.name ?? existing.name,
      password_hash:
        fields.password_hash ?? existing.password_hash,
      google_id: fields.google_id ?? existing.google_id,
      provider: fields.provider ?? existing.provider,
    };

    const result = await pool.query(
      `UPDATE users
       SET
         name = $1,
         password_hash = $2,
         google_id = $3,
         provider = $4,
         updated_at = NOW()
       WHERE _id = $5
       RETURNING *`,
      [
        updated.name,
        updated.password_hash,
        updated.google_id,
        updated.provider,
        id,
      ]
    );

    return result.rows[0];
  },

  async delete(id) {
    const result = await pool.query(
      `DELETE FROM users WHERE _id = $1`,
      [id]
    );

    return result.rowCount > 0;
  },

  async all() {
    const result = await pool.query(
      `SELECT * FROM users
       ORDER BY created_at DESC`
    );

    return result.rows;
  },

  async count() {
    const result = await pool.query(
      `SELECT COUNT(*) FROM users`
    );

    return Number(result.rows[0].count);
  },
};

const db = {
  pool,

  immigration: new Collection("immigration"),
  student: new Collection("student"),
  lead: new Collection("lead"),
  employer: new Collection("employer"),
  emails: new Collection("emails"),

  documents: new DocumentCollection(),

  users,

  module(id) {
    const col = this[id];

    if (!col) {
      throw new Error(`Unknown module: ${id}`);
    }

    return col;
  },

  async stats() {
    return {
      immigration: await this.immigration.count(),
      student: await this.student.count(),
      lead: await this.lead.count(),
      employer: await this.employer.count(),
      emails: await this.emails.count(),
      users: await this.users.count(),
    };
  },

  init,
};

init().catch(err => {
  console.error(
    "[DB] PostgreSQL init failed:",
    err.message
  );
});

module.exports = db;

