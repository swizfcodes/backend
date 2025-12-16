const express = require('express');
const cors = require('cors');
const sql = require('mssql');
const mysql = require('mysql2/promise');
const multer = require('multer');
const Papa = require('papaparse');
const XLSX = require('xlsx');
const http = require('http');
const socketIO = require('socket.io');
const path = require('path');
require('dotenv').config();

const app = express();
const server = http.createServer(app);
const io = socketIO(server, {
  cors: {
    origin: "*",
    methods: ["GET", "POST"]
  }
});

// Middleware
app.use(cors());
app.use(express.json({limit: '50mb'}));
app.use(express.urlencoded({extended: true, limit: '50mb'}));
app.use(express.static(path.join(__dirname, '../frontend')));

// File upload configuration
const storage = multer.memoryStorage();
const upload = multer({ 
  storage: storage,
  limits: { fileSize: 50 * 1024 * 1024 } // 50MB limit
});

// ==================== DATABASE CONNECTION HANDLERS ====================

// Test MSSQL connection
async function testMSSQLConnection(config) {
  try {
    const connectionConfig = {
      user: config.user,
      password: config.password,
      server: config.host,
      port: parseInt(config.port) || 1433,
      database: config.database,
      options: {
        encrypt: false,
        trustServerCertificate: true,
        instanceName: config.instance || undefined
      }
    };
    
    const pool = await sql.connect(connectionConfig);
    await pool.request().query('SELECT 1');
    await pool.close();
    return { success: true, message: 'Connected successfully' };
  } catch (error) {
    return { success: false, message: error.message };
  }
}

// Test MySQL connection
async function testMySQLConnection(config) {
  let connection;
  try {
    connection = await mysql.createConnection({
      host: config.host,
      port: parseInt(config.port) || 3306,
      user: config.user,
      password: config.password,
      database: config.database
    });
    
    await connection.query('SELECT 1');
    return { success: true, message: 'Connected successfully' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (connection) await connection.end();
  }
}

// Get MSSQL tables
async function getMSSQLTables(config) {
  let pool;
  try {
    const connectionConfig = {
      user: config.user,
      password: config.password,
      server: config.host,
      port: parseInt(config.port) || 1433,
      database: config.database,
      options: {
        encrypt: false,
        trustServerCertificate: true,
        instanceName: config.instance || undefined
      }
    };
    
    pool = await sql.connect(connectionConfig);
    const result = await pool.request().query(`
      SELECT 
        CONCAT(TABLE_SCHEMA, '.', TABLE_NAME) as full_name,
        TABLE_NAME as name,
        TABLE_SCHEMA as schema_name
      FROM INFORMATION_SCHEMA.TABLES
      WHERE TABLE_TYPE = 'BASE TABLE'
      ORDER BY TABLE_SCHEMA, TABLE_NAME
    `);
    
    return { success: true, tables: result.recordset };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (pool) await pool.close();
  }
}

// Get MySQL tables
async function getMySQLTables(config) {
  let connection;
  try {
    connection = await mysql.createConnection({
      host: config.host,
      port: parseInt(config.port) || 3306,
      user: config.user,
      password: config.password,
      database: config.database
    });
    
    const [rows] = await connection.query('SHOW TABLES');
    const tableKey = `Tables_in_${config.database}`;
    const tables = rows.map(row => ({
      full_name: row[tableKey],
      name: row[tableKey],
      schema_name: config.database
    }));
    
    return { success: true, tables };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (connection) await connection.end();
  }
}

// ==================== DATA TYPE MAPPING ====================

function mapMSSQLToMySQL(mssqlType, length, precision, scale) {
  const typeMap = {
    'int': 'INT',
    'bigint': 'BIGINT',
    'smallint': 'SMALLINT',
    'tinyint': 'TINYINT',
    'bit': 'TINYINT(1)',
    'decimal': `DECIMAL(${precision || 18},${scale || 0})`,
    'numeric': `DECIMAL(${precision || 18},${scale || 0})`,
    'money': 'DECIMAL(19,4)',
    'smallmoney': 'DECIMAL(10,4)',
    'float': 'DOUBLE',
    'real': 'FLOAT',
    'datetime': 'DATETIME',
    'datetime2': 'DATETIME',
    'smalldatetime': 'DATETIME',
    'date': 'DATE',
    'time': 'TIME',
    'char': `CHAR(${length || 1})`,
    'varchar': `VARCHAR(${length === -1 ? 65535 : length || 255})`,
    'text': 'TEXT',
    'nchar': `CHAR(${length || 1})`,
    'nvarchar': `VARCHAR(${length === -1 ? 65535 : length || 255})`,
    'ntext': 'TEXT',
    'binary': `BINARY(${length || 1})`,
    'varbinary': `VARBINARY(${length === -1 ? 65535 : length || 255})`,
    'image': 'BLOB',
    'uniqueidentifier': 'VARCHAR(36)'
  };
  
  return typeMap[mssqlType.toLowerCase()] || 'VARCHAR(255)';
}

function mapMySQLToMSSQL(mysqlType, length) {
  const typeMap = {
    'int': 'INT',
    'bigint': 'BIGINT',
    'smallint': 'SMALLINT',
    'tinyint': 'TINYINT',
    'decimal': 'DECIMAL',
    'float': 'FLOAT',
    'double': 'FLOAT',
    'datetime': 'DATETIME2',
    'date': 'DATE',
    'time': 'TIME',
    'timestamp': 'DATETIME2',
    'char': `CHAR(${length || 1})`,
    'varchar': `NVARCHAR(${length || 255})`,
    'text': 'NVARCHAR(MAX)',
    'blob': 'VARBINARY(MAX)',
    'binary': 'VARBINARY',
    'varbinary': 'VARBINARY'
  };
  
  return typeMap[mysqlType.toLowerCase()] || 'NVARCHAR(255)';
}

// ==================== SCHEMA RETRIEVAL ====================

async function getMSSQLSchema(config, tableName) {
  let pool;
  try {
    const connectionConfig = {
      user: config.user,
      password: config.password,
      server: config.host,
      port: parseInt(config.port) || 1433,
      database: config.database,
      options: {
        encrypt: false,
        trustServerCertificate: true,
        instanceName: config.instance || undefined
      }
    };
    
    pool = await sql.connect(connectionConfig);
    
    const parts = tableName.split('.');
    const schema = parts.length === 2 ? parts[0] : 'dbo';
    const table = parts.length === 2 ? parts[1] : tableName;
    
    const result = await pool.request()
      .input('schema', sql.VarChar, schema)
      .input('table', sql.VarChar, table)
      .query(`
        SELECT 
          COLUMN_NAME,
          DATA_TYPE,
          CHARACTER_MAXIMUM_LENGTH,
          NUMERIC_PRECISION,
          NUMERIC_SCALE,
          IS_NULLABLE,
          COLUMN_DEFAULT
        FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_SCHEMA = @schema
        AND TABLE_NAME = @table
        ORDER BY ORDINAL_POSITION
      `);
    
    return { success: true, columns: result.recordset };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (pool) await pool.close();
  }
}

async function getMySQLSchema(config, tableName) {
  let connection;
  try {
    connection = await mysql.createConnection({
      host: config.host,
      port: parseInt(config.port) || 3306,
      user: config.user,
      password: config.password,
      database: config.database
    });
    
    const [rows] = await connection.query(`SHOW COLUMNS FROM \`${tableName}\``);
    
    const columns = rows.map(row => ({
      COLUMN_NAME: row.Field,
      DATA_TYPE: row.Type.split('(')[0],
      IS_NULLABLE: row.Null === 'YES' ? 'YES' : 'NO',
      COLUMN_DEFAULT: row.Default
    }));
    
    return { success: true, columns };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (connection) await connection.end();
  }
}

// ==================== TABLE MIGRATION ====================

async function migrateTableMSSQLToMySQL(mssqlConfig, mysqlConfig, tableName, socketId) {
  let mssqlPool, mysqlConn;
  const emitProgress = (data) => {
    if (socketId) {
      io.to(socketId).emit('migration-progress', { table: tableName, ...data });
    }
  };
  
  try {
    emitProgress({ status: 'connecting', message: 'Connecting to databases...' });
    
    // Connect to MSSQL
    const mssqlConnectionConfig = {
      user: mssqlConfig.user,
      password: mssqlConfig.password,
      server: mssqlConfig.host,
      port: parseInt(mssqlConfig.port) || 1433,
      database: mssqlConfig.database,
      options: {
        encrypt: false,
        trustServerCertificate: true,
        instanceName: mssqlConfig.instance || undefined
      }
    };
    
    mssqlPool = await sql.connect(mssqlConnectionConfig);
    
    // Connect to MySQL
    mysqlConn = await mysql.createConnection({
      host: mysqlConfig.host,
      port: parseInt(mysqlConfig.port) || 3306,
      user: mysqlConfig.user,
      password: mysqlConfig.password,
      database: mysqlConfig.database
    });
    
    emitProgress({ status: 'schema', message: 'Reading schema...' });
    
    // Get schema
    const parts = tableName.split('.');
    const schema = parts.length === 2 ? parts[0] : 'dbo';
    const table = parts.length === 2 ? parts[1] : tableName;
    const mysqlTableName = table;
    
    const schemaResult = await mssqlPool.request()
      .input('schema', sql.VarChar, schema)
      .input('table', sql.VarChar, table)
      .query(`
        SELECT 
          COLUMN_NAME,
          DATA_TYPE,
          CHARACTER_MAXIMUM_LENGTH,
          NUMERIC_PRECISION,
          NUMERIC_SCALE,
          IS_NULLABLE,
          COLUMN_DEFAULT
        FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_SCHEMA = @schema
        AND TABLE_NAME = @table
        ORDER BY ORDINAL_POSITION
      `);
    
    const columns = schemaResult.recordset;
    
    if (columns.length === 0) {
      throw new Error('Table not found or has no columns');
    }
    
    emitProgress({ status: 'creating', message: 'Creating table structure...' });
    
    // Create or alter MySQL table
    const [tableExists] = await mysqlConn.query(
      `SELECT COUNT(*) as count FROM information_schema.tables 
       WHERE table_schema = ? AND table_name = ?`,
      [mysqlConfig.database, mysqlTableName]
    );
    
    if (tableExists[0].count === 0) {
      // Create table
      const columnDefs = columns.map(col => {
        const mysqlType = mapMSSQLToMySQL(
          col.DATA_TYPE,
          col.CHARACTER_MAXIMUM_LENGTH,
          col.NUMERIC_PRECISION,
          col.NUMERIC_SCALE
        );
        const nullable = col.IS_NULLABLE === 'YES' ? 'NULL' : 'NOT NULL';
        return `\`${col.COLUMN_NAME}\` ${mysqlType} ${nullable}`;
      });
      
      const createTableSQL = `
        CREATE TABLE \`${mysqlTableName}\` (
          ${columnDefs.join(',\n          ')}
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
      `;
      
      await mysqlConn.query(createTableSQL);
    }
    
    emitProgress({ status: 'migrating', message: 'Migrating data...', progress: 0 });
    
    // Get data from MSSQL
    const selectQuery = `SELECT * FROM [${schema}].[${table}]`;
    const dataResult = await mssqlPool.request().query(selectQuery);
    const rows = dataResult.recordset;
    
    if (rows.length === 0) {
      return {
        success: true,
        message: 'No data to migrate',
        rowsMigrated: 0
      };
    }
    
    // Insert data in batches
    const batchSize = 100;
    let totalInserted = 0;
    const columnNames = columns.map(c => c.COLUMN_NAME);
    
    for (let i = 0; i < rows.length; i += batchSize) {
      const batch = rows.slice(i, i + batchSize);
      
      for (const row of batch) {
        const values = columnNames.map(col => {
          const val = row[col];
          return val === undefined || val === null ? null : val;
        });
        
        const placeholders = values.map(() => '?').join(',');
        const insertQuery = `
          INSERT INTO \`${mysqlTableName}\` 
          (${columnNames.map(c => `\`${c}\``).join(',')}) 
          VALUES (${placeholders})
        `;
        
        try {
          await mysqlConn.execute(insertQuery, values);
          totalInserted++;
        } catch (err) {
          if (err.code !== 'ER_DUP_ENTRY') {
            console.error('Insert error:', err.message);
          }
        }
      }
      
      const progress = Math.round(((i + batch.length) / rows.length) * 100);
      emitProgress({ 
        status: 'migrating', 
        message: `Migrating data... ${totalInserted}/${rows.length}`,
        progress 
      });
    }
    
    emitProgress({ status: 'completed', message: 'Migration completed', progress: 100 });
    
    return {
      success: true,
      message: 'Migration completed successfully',
      rowsMigrated: totalInserted,
      totalRows: rows.length
    };
    
  } catch (error) {
    emitProgress({ status: 'error', message: error.message });
    return {
      success: false,
      message: error.message
    };
  } finally {
    if (mssqlPool) await mssqlPool.close();
    if (mysqlConn) await mysqlConn.end();
  }
}

// Similar function for MySQL to MSSQL (reversed logic)
async function migrateTableMySQLToMSSQL(mysqlConfig, mssqlConfig, tableName, socketId) {
  let mysqlConn, mssqlPool;
  const emitProgress = (data) => {
    if (socketId) {
      io.to(socketId).emit('migration-progress', { table: tableName, ...data });
    }
  };
  
  try {
    emitProgress({ status: 'connecting', message: 'Connecting to databases...' });
    
    // Connect to MySQL
    mysqlConn = await mysql.createConnection({
      host: mysqlConfig.host,
      port: parseInt(mysqlConfig.port) || 3306,
      user: mysqlConfig.user,
      password: mysqlConfig.password,
      database: mysqlConfig.database
    });
    
    // Connect to MSSQL
    const mssqlConnectionConfig = {
      user: mssqlConfig.user,
      password: mssqlConfig.password,
      server: mssqlConfig.host,
      port: parseInt(mssqlConfig.port) || 1433,
      database: mssqlConfig.database,
      options: {
        encrypt: false,
        trustServerCertificate: true,
        instanceName: mssqlConfig.instance || undefined
      }
    };
    
    mssqlPool = await sql.connect(mssqlConnectionConfig);
    
    emitProgress({ status: 'schema', message: 'Reading schema...' });
    
    // Get MySQL schema
    const [columns] = await mysqlConn.query(`SHOW COLUMNS FROM \`${tableName}\``);
    
    if (columns.length === 0) {
      throw new Error('Table not found or has no columns');
    }
    
    emitProgress({ status: 'creating', message: 'Creating table structure...' });
    
    // Check if MSSQL table exists
    const tableExistsResult = await mssqlPool.request()
      .input('tableName', sql.VarChar, tableName)
      .query(`
        SELECT COUNT(*) as count 
        FROM INFORMATION_SCHEMA.TABLES 
        WHERE TABLE_NAME = @tableName
      `);
    
    if (tableExistsResult.recordset[0].count === 0) {
      // Create table in MSSQL
      const columnDefs = columns.map(col => {
        const typeMatch = col.Type.match(/^(\w+)(?:\((\d+)\))?/);
        const baseType = typeMatch ? typeMatch[1] : col.Type;
        const length = typeMatch && typeMatch[2] ? parseInt(typeMatch[2]) : null;
        
        const mssqlType = mapMySQLToMSSQL(baseType, length);
        const nullable = col.Null === 'YES' ? 'NULL' : 'NOT NULL';
        const identity = col.Extra === 'auto_increment' ? 'IDENTITY(1,1)' : '';
        
        return `[${col.Field}] ${mssqlType} ${identity} ${nullable}`.trim();
      });
      
      const createTableSQL = `
        CREATE TABLE [${tableName}] (
          ${columnDefs.join(',\n          ')}
        )
      `;
      
      await mssqlPool.request().query(createTableSQL);
    }
    
    emitProgress({ status: 'migrating', message: 'Migrating data...', progress: 0 });
    
    // Get data from MySQL
    const [rows] = await mysqlConn.query(`SELECT * FROM \`${tableName}\``);
    
    if (rows.length === 0) {
      return {
        success: true,
        message: 'No data to migrate',
        rowsMigrated: 0
      };
    }
    
    // Insert data in batches
    const batchSize = 100;
    let totalInserted = 0;
    const columnNames = columns.map(c => c.Field);
    
    for (let i = 0; i < rows.length; i += batchSize) {
      const batch = rows.slice(i, i + batchSize);
      
      for (const row of batch) {
        const request = mssqlPool.request();
        const values = columnNames.map(col => {
          const val = row[col];
          return val === undefined || val === null ? null : val;
        });
        
        // Build parameterized query
        const params = columnNames.map((col, idx) => {
          request.input(`p${idx}`, values[idx]);
          return `@p${idx}`;
        });
        
        const insertQuery = `
          INSERT INTO [${tableName}] 
          (${columnNames.map(c => `[${c}]`).join(',')}) 
          VALUES (${params.join(',')})
        `;
        
        try {
          await request.query(insertQuery);
          totalInserted++;
        } catch (err) {
          if (!err.message.includes('duplicate key')) {
            console.error('Insert error:', err.message);
          }
        }
      }
      
      const progress = Math.round(((i + batch.length) / rows.length) * 100);
      emitProgress({ 
        status: 'migrating', 
        message: `Migrating data... ${totalInserted}/${rows.length}`,
        progress 
      });
    }
    
    emitProgress({ status: 'completed', message: 'Migration completed', progress: 100 });
    
    return {
      success: true,
      message: 'Migration completed successfully',
      rowsMigrated: totalInserted,
      totalRows: rows.length
    };
    
  } catch (error) {
    emitProgress({ status: 'error', message: error.message });
    return {
      success: false,
      message: error.message
    };
  } finally {
    if (mysqlConn) await mysqlConn.end();
    if (mssqlPool) await mssqlPool.close();
  }
}

// ==================== API ENDPOINTS ====================

// Test database connection
app.post('/api/test-connection', async (req, res) => {
  const { type, config } = req.body;
  
  let result;
  if (type === 'mssql') {
    result = await testMSSQLConnection(config);
  } else if (type === 'mysql') {
    result = await testMySQLConnection(config);
  } else {
    return res.status(400).json({ success: false, message: 'Invalid database type' });
  }
  
  res.json(result);
});

// Get tables from database
app.post('/api/get-tables', async (req, res) => {
  const { type, config } = req.body;
  
  let result;
  if (type === 'mssql') {
    result = await getMSSQLTables(config);
  } else if (type === 'mysql') {
    result = await getMySQLTables(config);
  } else {
    return res.status(400).json({ success: false, message: 'Invalid database type' });
  }
  
  res.json(result);
});

// Get table schema
app.post('/api/get-schema', async (req, res) => {
  const { type, config, tableName } = req.body;
  
  let result;
  if (type === 'mssql') {
    result = await getMSSQLSchema(config, tableName);
  } else if (type === 'mysql') {
    result = await getMySQLSchema(config, tableName);
  } else {
    return res.status(400).json({ success: false, message: 'Invalid database type' });
  }
  
  res.json(result);
});

// Migrate table
app.post('/api/migrate-table', async (req, res) => {
  const { direction, sourceConfig, targetConfig, tableName } = req.body;
  const socketId = req.body.socketId;
  
  let result;
  if (direction === 'mssqlToMysql') {
    result = await migrateTableMSSQLToMySQL(sourceConfig, targetConfig, tableName, socketId);
  } else if (direction === 'mysqlToMssql') {
    result = await migrateTableMySQLToMSSQL(sourceConfig, targetConfig, tableName, socketId);
  } else {
    return res.status(400).json({ success: false, message: 'Invalid migration direction' });
  }
  
  res.json(result);
});

// Import CSV/Excel file
app.post('/api/import-file', upload.single('file'), async (req, res) => {
  try {
    const { targetDb, targetTable, dbConfig } = req.body;
    const file = req.file;
    
    if (!file) {
      return res.status(400).json({ success: false, message: 'No file uploaded' });
    }
    
    if (!targetTable) {
      return res.status(400).json({ success: false, message: 'Target table name is required' });
    }
    
    const config = JSON.parse(dbConfig);
    let data;
    
    // Parse file based on type
    if (file.originalname.endsWith('.csv')) {
      const csvData = file.buffer.toString('utf8');
      const parsed = Papa.parse(csvData, { header: true, skipEmptyLines: true });
      data = parsed.data;
    } else if (file.originalname.endsWith('.xlsx') || file.originalname.endsWith('.xls')) {
      const workbook = XLSX.read(file.buffer);
      const sheetName = workbook.SheetNames[0];
      data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
    } else {
      return res.status(400).json({ success: false, message: 'Unsupported file format' });
    }
    
    if (!data || data.length === 0) {
      return res.status(400).json({ success: false, message: 'No data found in file' });
    }
    
    const columns = Object.keys(data[0]);
    let rowsImported = 0;
    
    // Import based on target database type
    if (targetDb === 'mysql') {
      let connection;
      try {
        connection = await mysql.createConnection({
          host: config.host,
          port: parseInt(config.port) || 3306,
          user: config.user,
          password: config.password,
          database: config.database
        });
        
        // Check if table exists, if not create it
        const [tableExists] = await connection.query(
          `SELECT COUNT(*) as count FROM information_schema.tables 
           WHERE table_schema = ? AND table_name = ?`,
          [config.database, targetTable]
        );
        
        if (tableExists[0].count === 0) {
          // Create table with VARCHAR columns for simplicity
          const columnDefs = columns.map(col => `\`${col}\` VARCHAR(255)`).join(', ');
          const createTableSQL = `CREATE TABLE \`${targetTable}\` (${columnDefs})`;
          await connection.query(createTableSQL);
        }
        
        // Insert data
        for (const row of data) {
          const values = columns.map(col => row[col] === undefined || row[col] === null ? null : String(row[col]));
          const placeholders = values.map(() => '?').join(',');
          const insertQuery = `INSERT INTO \`${targetTable}\` (${columns.map(c => `\`${c}\``).join(',')}) VALUES (${placeholders})`;
          
          try {
            await connection.execute(insertQuery, values);
            rowsImported++;
          } catch (err) {
            if (err.code !== 'ER_DUP_ENTRY') {
              console.error('Import error:', err.message);
            }
          }
        }
        
      } finally {
        if (connection) await connection.end();
      }
      
    } else if (targetDb === 'mssql') {
      let pool;
      try {
        const connectionConfig = {
          user: config.user,
          password: config.password,
          server: config.host,
          port: parseInt(config.port) || 1433,
          database: config.database,
          options: {
            encrypt: false,
            trustServerCertificate: true,
            instanceName: config.instance || undefined
          }
        };
        
        pool = await sql.connect(connectionConfig);
        
        // Check if table exists
        const tableExistsResult = await pool.request()
          .input('tableName', sql.VarChar, targetTable)
          .query(`
            SELECT COUNT(*) as count 
            FROM INFORMATION_SCHEMA.TABLES 
            WHERE TABLE_NAME = @tableName
          `);
        
        if (tableExistsResult.recordset[0].count === 0) {
          // Create table with NVARCHAR columns
          const columnDefs = columns.map(col => `[${col}] NVARCHAR(255)`).join(', ');
          const createTableSQL = `CREATE TABLE [${targetTable}] (${columnDefs})`;
          await pool.request().query(createTableSQL);
        }
        
        // Insert data
        for (const row of data) {
          const request = pool.request();
          const values = columns.map(col => row[col] === undefined || row[col] === null ? null : String(row[col]));
          
          values.forEach((val, idx) => {
            request.input(`p${idx}`, sql.NVarChar, val);
          });
          
          const params = values.map((_, idx) => `@p${idx}`).join(',');
          const insertQuery = `INSERT INTO [${targetTable}] (${columns.map(c => `[${c}]`).join(',')}) VALUES (${params})`;
          
          try {
            await request.query(insertQuery);
            rowsImported++;
          } catch (err) {
            if (!err.message.includes('duplicate key')) {
              console.error('Import error:', err.message);
            }
          }
        }
        
      } finally {
        if (pool) await pool.close();
      }
    }
    
    res.json({
      success: true,
      message: 'File imported successfully',
      rowsImported,
      totalRows: data.length
    });
    
  } catch (error) {
    console.error('Import error:', error);
    res.status(500).json({ success: false, message: error.message });
  }
});

// Import data directly (already parsed from frontend)
app.post('/api/import-data', async (req, res) => {
  try {
    const { targetDb, targetTable, dbConfig, data } = req.body;
    
    if (!targetTable) {
      return res.status(400).json({ success: false, message: 'Target table name is required' });
    }
    
    if (!data || data.length === 0) {
      return res.status(400).json({ success: false, message: 'No data provided' });
    }
    
    const columns = Object.keys(data[0]);
    let rowsImported = 0;
    
    // Import based on target database type
    if (targetDb === 'mysql') {
      let connection;
      try {
        connection = await mysql.createConnection({
          host: dbConfig.host,
          port: parseInt(dbConfig.port) || 3306,
          user: dbConfig.user,
          password: dbConfig.password,
          database: dbConfig.database
        });
        
        // Check if table exists, if not create it
        const [tableExists] = await connection.query(
          `SELECT COUNT(*) as count FROM information_schema.tables 
           WHERE table_schema = ? AND table_name = ?`,
          [dbConfig.database, targetTable]
        );
        
        if (tableExists[0].count === 0) {
          // Create table with VARCHAR columns for simplicity
          const columnDefs = columns.map(col => `\`${col}\` VARCHAR(255)`).join(', ');
          const createTableSQL = `CREATE TABLE \`${targetTable}\` (${columnDefs})`;
          await connection.query(createTableSQL);
        }
        
        // Insert data in batches
        const batchSize = 100;
        for (let i = 0; i < data.length; i += batchSize) {
          const batch = data.slice(i, i + batchSize);
          
          for (const row of batch) {
            const values = columns.map(col => row[col] === undefined || row[col] === null ? null : String(row[col]));
            const placeholders = values.map(() => '?').join(',');
            const insertQuery = `INSERT INTO \`${targetTable}\` (${columns.map(c => `\`${c}\``).join(',')}) VALUES (${placeholders})`;
            
            try {
              await connection.execute(insertQuery, values);
              rowsImported++;
            } catch (err) {
              if (err.code !== 'ER_DUP_ENTRY') {
                console.error('Import error:', err.message);
              }
            }
          }
        }
        
      } finally {
        if (connection) await connection.end();
      }
      
    } else if (targetDb === 'mssql') {
      let pool;
      try {
        const connectionConfig = {
          user: dbConfig.user,
          password: dbConfig.password,
          server: dbConfig.host,
          port: parseInt(dbConfig.port) || 1433,
          database: dbConfig.database,
          options: {
            encrypt: false,
            trustServerCertificate: true,
            instanceName: dbConfig.instance || undefined
          }
        };
        
        pool = await sql.connect(connectionConfig);
        
        // Check if table exists
        const tableExistsResult = await pool.request()
          .input('tableName', sql.VarChar, targetTable)
          .query(`
            SELECT COUNT(*) as count 
            FROM INFORMATION_SCHEMA.TABLES 
            WHERE TABLE_NAME = @tableName
          `);
        
        if (tableExistsResult.recordset[0].count === 0) {
          // Create table with NVARCHAR columns
          const columnDefs = columns.map(col => `[${col}] NVARCHAR(255)`).join(', ');
          const createTableSQL = `CREATE TABLE [${targetTable}] (${columnDefs})`;
          await pool.request().query(createTableSQL);
        }
        
        // Insert data in batches
        const batchSize = 100;
        for (let i = 0; i < data.length; i += batchSize) {
          const batch = data.slice(i, i + batchSize);
          
          for (const row of batch) {
            const request = pool.request();
            const values = columns.map(col => row[col] === undefined || row[col] === null ? null : String(row[col]));
            
            values.forEach((val, idx) => {
              request.input(`p${idx}`, sql.NVarChar, val);
            });
            
            const params = values.map((_, idx) => `@p${idx}`).join(',');
            const insertQuery = `INSERT INTO [${targetTable}] (${columns.map(c => `[${c}]`).join(',')}) VALUES (${params})`;
            
            try {
              await request.query(insertQuery);
              rowsImported++;
            } catch (err) {
              if (!err.message.includes('duplicate key')) {
                console.error('Import error:', err.message);
              }
            }
          }
        }
        
      } finally {
        if (pool) await pool.close();
      }
    }
    
    res.json({
      success: true,
      message: 'Data imported successfully',
      rowsImported,
      totalRows: data.length
    });
    
  } catch (error) {
    console.error('Import error:', error);
    res.status(500).json({ success: false, message: error.message });
  }
});

// ==================== SOCKET.IO ====================

io.on('connection', (socket) => {
  console.log('Client connected:', socket.id);
  
  socket.on('disconnect', () => {
    console.log('Client disconnected:', socket.id);
  });
});

// ==================== START SERVER ====================

const PORT = process.env.PORT || 3000;
server.listen(PORT, () => {
  console.log(`🚀 Server running on http://localhost:${PORT}`);
});