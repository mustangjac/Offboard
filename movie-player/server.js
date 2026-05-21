const express = require('express');
const path = require('path');
const fs = require('fs');
const { execSync } = require('child_process');
const crypto = require('crypto');
const Database = require('better-sqlite3');

const app = express();
const PORT = process.env.PORT || 3000;
const MOVIES_DIR = process.env.MOVIES_DIR || '/movies';
const DATA_DIR = process.env.DATA_DIR || '/data';
const THUMB_DIR = path.join(DATA_DIR, 'thumbnails');

[DATA_DIR, THUMB_DIR].forEach(dir => {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
});

const db = new Database(path.join(DATA_DIR, 'movies.db'));
db.exec(`
  CREATE TABLE IF NOT EXISTS movies (
    id TEXT PRIMARY KEY,
    filename TEXT NOT NULL,
    filepath TEXT NOT NULL,
    title TEXT NOT NULL,
    size INTEGER DEFAULT 0,
    duration REAL DEFAULT 0,
    width INTEGER DEFAULT 0,
    height INTEGER DEFAULT 0,
    codec TEXT DEFAULT '',
    added_at TEXT DEFAULT (datetime('now')),
    rating INTEGER DEFAULT 0
  )
`);

const VIDEO_EXTS = new Set([
  '.mp4', '.mkv', '.avi', '.mov', '.wmv', '.flv',
  '.webm', '.m4v', '.ts', '.m2ts', '.mpg', '.mpeg',
  '.ogv', '.3gp', '.divx', '.xvid',
]);

const MIME_TYPES = {
  '.mp4': 'video/mp4',
  '.mkv': 'video/x-matroska',
  '.avi': 'video/x-msvideo',
  '.mov': 'video/quicktime',
  '.wmv': 'video/x-ms-wmv',
  '.flv': 'video/x-flv',
  '.webm': 'video/webm',
  '.m4v': 'video/mp4',
  '.ts': 'video/mp2t',
  '.m2ts': 'video/mp2t',
  '.mpg': 'video/mpeg',
  '.mpeg': 'video/mpeg',
  '.ogv': 'video/ogg',
  '.3gp': 'video/3gpp',
};

let scanState = { scanning: false, processed: 0, total: 0 };

function generateId(filepath) {
  return crypto.createHash('md5').update(filepath).digest('hex');
}

function safeShellArg(str) {
  return str.replace(/'/g, "'\\''");
}

function getVideoInfo(filepath) {
  try {
    const out = execSync(
      `ffprobe -v quiet -print_format json -show_streams -show_format '${safeShellArg(filepath)}'`,
      { timeout: 15000 }
    );
    const info = JSON.parse(out.toString());
    const vs = info.streams?.find(s => s.codec_type === 'video');
    return {
      duration: parseFloat(info.format?.duration) || 0,
      width: vs?.width || 0,
      height: vs?.height || 0,
      codec: vs?.codec_name || '',
    };
  } catch {
    return { duration: 0, width: 0, height: 0, codec: '' };
  }
}

function generateThumbnail(filepath, thumbPath, duration) {
  const seekSec = duration > 30 ? Math.min(Math.floor(duration * 0.1), 120) : 2;
  const attempts = [
    `ffmpeg -ss ${seekSec} -i '${safeShellArg(filepath)}' -vframes 1 -vf 'scale=320:-1' '${safeShellArg(thumbPath)}' -y 2>/dev/null`,
    `ffmpeg -i '${safeShellArg(filepath)}' -vframes 1 -vf 'scale=320:-1' '${safeShellArg(thumbPath)}' -y 2>/dev/null`,
  ];
  for (const cmd of attempts) {
    try {
      execSync(cmd, { timeout: 20000 });
      if (fs.existsSync(thumbPath) && fs.statSync(thumbPath).size > 0) return true;
    } catch {}
  }
  return false;
}

function collectVideoFiles(dir) {
  const files = [];
  function walk(d) {
    try {
      for (const entry of fs.readdirSync(d, { withFileTypes: true })) {
        const p = path.join(d, entry.name);
        if (entry.isDirectory()) walk(p);
        else if (entry.isFile() && VIDEO_EXTS.has(path.extname(entry.name).toLowerCase())) {
          files.push(p);
        }
      }
    } catch {}
  }
  if (fs.existsSync(dir)) walk(dir);
  return files;
}

async function scanMovies() {
  if (scanState.scanning) return;
  scanState = { scanning: true, processed: 0, total: 0 };

  try {
    const allFiles = collectVideoFiles(MOVIES_DIR);
    const existing = new Set(
      db.prepare('SELECT filepath FROM movies').all().map(r => r.filepath)
    );
    const newFiles = allFiles.filter(f => !existing.has(f));
    scanState.total = newFiles.length;

    const insert = db.prepare(`
      INSERT OR IGNORE INTO movies (id, filename, filepath, title, size, duration, width, height, codec)
      VALUES (@id, @filename, @filepath, @title, @size, @duration, @width, @height, @codec)
    `);

    for (const filepath of newFiles) {
      try {
        const ext = path.extname(filepath).toLowerCase();
        const filename = path.basename(filepath);
        const title = path.basename(filepath, ext)
          .replace(/[._]/g, ' ')
          .replace(/-/g, ' ')
          .replace(/\s+/g, ' ')
          .trim();
        const stats = fs.statSync(filepath);
        const info = getVideoInfo(filepath);
        const id = generateId(filepath);
        insert.run({ id, filename, filepath, title, size: stats.size, ...info });
      } catch {}
      scanState.processed++;
    }

    // Remove stale entries
    for (const row of db.prepare('SELECT id, filepath FROM movies').all()) {
      if (!fs.existsSync(row.filepath)) {
        db.prepare('DELETE FROM movies WHERE id = ?').run(row.id);
        const thumb = path.join(THUMB_DIR, `${row.id}.jpg`);
        if (fs.existsSync(thumb)) fs.unlinkSync(thumb);
      }
    }
  } finally {
    scanState.scanning = false;
  }
}

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

app.get('/api/status', (req, res) => {
  const count = db.prepare('SELECT COUNT(*) as n FROM movies').get().n;
  res.json({ ...scanState, count });
});

app.post('/api/scan', (req, res) => {
  scanMovies();
  res.json({ started: true });
});

app.get('/api/movies', (req, res) => {
  const { search = '', sort = 'title', order = 'asc', minRating = '0' } = req.query;
  const sortCols = { title: 'title', date: 'added_at', rating: 'rating', duration: 'duration', size: 'size' };
  const col = sortCols[sort] || 'title';
  const dir = order === 'desc' ? 'DESC' : 'ASC';

  let q = 'SELECT * FROM movies WHERE 1=1';
  const params = [];

  if (search.trim()) {
    q += ' AND title LIKE ?';
    params.push(`%${search.trim()}%`);
  }
  const minR = parseInt(minRating);
  if (minR > 0) {
    q += ' AND rating >= ?';
    params.push(minR);
  }

  q += ` ORDER BY ${col} ${dir}`;
  res.json(db.prepare(q).all(...params));
});

app.put('/api/movies/:id/rating', (req, res) => {
  const rating = parseInt(req.body.rating);
  if (isNaN(rating) || rating < 0 || rating > 5) {
    return res.status(400).json({ error: 'Rating must be 0-5' });
  }
  db.prepare('UPDATE movies SET rating = ? WHERE id = ?').run(rating, req.params.id);
  res.json({ success: true });
});

app.get('/api/thumbnail/:id', (req, res) => {
  const movie = db.prepare('SELECT * FROM movies WHERE id = ?').get(req.params.id);
  if (!movie) return res.status(404).end();

  const thumbPath = path.join(THUMB_DIR, `${movie.id}.jpg`);
  if (!fs.existsSync(thumbPath)) {
    if (!fs.existsSync(movie.filepath)) return res.status(404).end();
    if (!generateThumbnail(movie.filepath, thumbPath, movie.duration)) {
      return res.status(404).end();
    }
  }
  res.sendFile(thumbPath);
});

app.get('/api/stream/:id', (req, res) => {
  const movie = db.prepare('SELECT * FROM movies WHERE id = ?').get(req.params.id);
  if (!movie) return res.status(404).end();
  if (!fs.existsSync(movie.filepath)) return res.status(404).end();

  const stat = fs.statSync(movie.filepath);
  const fileSize = stat.size;
  const ext = path.extname(movie.filename).toLowerCase();
  const contentType = MIME_TYPES[ext] || 'application/octet-stream';
  const range = req.headers.range;

  if (range) {
    const [startStr, endStr] = range.replace(/bytes=/, '').split('-');
    const start = parseInt(startStr, 10);
    const end = endStr ? parseInt(endStr, 10) : fileSize - 1;
    const chunkSize = end - start + 1;
    res.writeHead(206, {
      'Content-Range': `bytes ${start}-${end}/${fileSize}`,
      'Accept-Ranges': 'bytes',
      'Content-Length': chunkSize,
      'Content-Type': contentType,
    });
    fs.createReadStream(movie.filepath, { start, end }).pipe(res);
  } else {
    res.writeHead(200, {
      'Content-Length': fileSize,
      'Content-Type': contentType,
      'Accept-Ranges': 'bytes',
    });
    fs.createReadStream(movie.filepath).pipe(res);
  }
});

app.listen(PORT, () => {
  console.log(`MovieVault running at http://localhost:${PORT}`);
  console.log(`Movies directory: ${MOVIES_DIR}`);
  scanMovies();
});
