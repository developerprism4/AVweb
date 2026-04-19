import express from 'express';
import { spawn } from 'child_process';
import { readFileSync, writeFileSync, mkdirSync, existsSync, readdirSync, statSync, rmSync, unlinkSync } from 'fs';
import { fileURLToPath } from 'url';
import { dirname, join, basename, extname } from 'path';
import multer from 'multer';
import {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  Table, TableRow, TableCell, ShadingType, AlignmentType,
  WidthType, convertInchesToTwip
} from 'docx';

const __dirname = dirname(fileURLToPath(import.meta.url));
const BASE_DIR = process.env.BASE_DIR || join(__dirname, '..', 'Análisis Empresas');
const SKILL_PATH = process.env.SKILL_PATH || join(__dirname, 'skill.md');

const app = express();
app.use(express.json());
app.use(express.static(join(__dirname, 'public')));

// Multer: guarda archivos subidos en la carpeta de la empresa
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const dir = join(BASE_DIR, req.params.slug);
    mkdirSync(dir, { recursive: true });
    cb(null, dir);
  },
  filename: (req, file, cb) => cb(null, file.originalname),
});
const upload = multer({ storage });

// Lee la skill
function getSkillInstructions() {
  try {
    return readFileSync(SKILL_PATH, 'utf-8');
  } catch {
    return '';
  }
}

function slugify(name) {
  return name.toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '');
}

// Genera Word desde markdown
async function generateDocx(mdPath, outPath) {
  const AZUL = '1F497D';
  const AZUL_CLARO = 'D6E4F0';

  function stripInline(text) {
    return text.replace(/\*\*(.+?)\*\*/g, '$1').replace(/\*(.+?)\*/g, '$1')
      .replace(/`(.+?)`/g, '$1').replace(/\[([^\]]+)\]\([^)]+\)/g, '$1');
  }

  function parseLine(line) {
    const runs = [];
    for (const part of line.split(/(\*\*[^*]+\*\*)/)) {
      const m = part.match(/^\*\*(.+?)\*\*$/);
      if (m) runs.push(new TextRun({ text: m[1], bold: true }));
      else { const t = stripInline(part); if (t) runs.push(new TextRun({ text: t })); }
    }
    return runs.length ? runs : [new TextRun({ text: '' })];
  }

  function parseTable(lines) {
    const headers = [], rows = [];
    for (const l of lines) {
      const t = l.trim();
      if (!t || /^\|[-: |]+\|$/.test(t)) continue;
      const cells = t.replace(/^\||\|$/g, '').split('|').map(c => c.trim());
      if (!headers.length) headers.push(...cells); else rows.push(cells);
    }
    return { headers, rows };
  }

  function buildTable(headers, rows) {
    return new Table({
      rows: [
        new TableRow({ children: headers.map(h => new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: stripInline(h), bold: true, color: 'FFFFFF' })] })], shading: { type: ShadingType.SOLID, color: AZUL, fill: AZUL } })) }),
        ...rows.map((row, ri) => new TableRow({ children: row.slice(0, headers.length).map(cell => new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: stripInline(cell) })] })], shading: ri % 2 === 1 ? { type: ShadingType.SOLID, color: AZUL_CLARO, fill: AZUL_CLARO } : undefined })) }))
      ],
      width: { size: 100, type: WidthType.PERCENTAGE },
    });
  }

  const lines = readFileSync(mdPath, 'utf-8').split('\n');
  const children = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (line.startsWith('# ')) { children.push(new Paragraph({ text: stripInline(line.slice(2)), heading: HeadingLevel.HEADING_1 })); i++; continue; }
    if (line.startsWith('## ')) { children.push(new Paragraph({ text: stripInline(line.slice(3)), heading: HeadingLevel.HEADING_2 })); i++; continue; }
    if (line.startsWith('### ')) { children.push(new Paragraph({ text: stripInline(line.slice(4)), heading: HeadingLevel.HEADING_3 })); i++; continue; }
    if (line.trim().startsWith('|')) {
      const tl = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) tl.push(lines[i++]);
      const { headers, rows } = parseTable(tl);
      if (headers.length) { children.push(buildTable(headers, rows)); children.push(new Paragraph({ text: '' })); }
      continue;
    }
    if (line.startsWith('>')) { children.push(new Paragraph({ children: [new TextRun({ text: stripInline(line.replace(/^>\s*/, '')), italics: true, color: '595959' })], indent: { left: convertInchesToTwip(0.4) } })); i++; continue; }
    if (/^[-*] /.test(line)) { children.push(new Paragraph({ children: parseLine(line.slice(2)), bullet: { level: 0 } })); i++; continue; }
    if (/^\d+\. /.test(line)) { children.push(new Paragraph({ children: parseLine(line.replace(/^\d+\. /, '')), numbering: { reference: 'default-numbering', level: 0 } })); i++; continue; }
    if (/^-{3,}$/.test(line.trim()) || !line.trim()) { i++; continue; }
    children.push(new Paragraph({ children: parseLine(line) }));
    i++;
  }

  const doc = new Document({
    numbering: { config: [{ reference: 'default-numbering', levels: [{ level: 0, format: 'decimal', text: '%1.', alignment: AlignmentType.LEFT }] }] },
    sections: [{ properties: {}, children }],
  });
  writeFileSync(outPath, await Packer.toBuffer(doc));
}

// SSE: análisis en streaming
app.get('/analizar', async (req, res) => {
  const { empresa, url, contexto } = req.query;
  if (!empresa) return res.status(400).json({ error: 'Falta el nombre de la empresa' });

  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');

  const send = (type, data) => res.write(`data: ${JSON.stringify({ type, data })}\n\n`);

  const skill = getSkillInstructions();
  const prompt = `${skill}

---

TAREA: Analiza "${empresa}"${url ? ` (${url})` : ''} como prospecto.${contexto ? ` Contexto adicional: ${contexto}` : ''}

Genera el informe completo en markdown siguiendo el esquema de la skill. NO generes archivos ni ejecutes scripts — solo el informe en markdown.`;

  send('status', 'Investigando ' + empresa + '...');

  let fullText = '';
  let buffer = '';

  // Pasamos el prompt por stdin para evitar límites de longitud de argumento
  const proc = spawn('claude', [
    '--output-format', 'stream-json',
    '--verbose',
    '--allowedTools', 'WebSearch,WebFetch'
  ], { env: { ...process.env } });

  // Escribe el prompt en stdin y cierra
  proc.stdin.write(prompt);
  proc.stdin.end();

  proc.stdout.on('data', (chunk) => {
    buffer += chunk.toString();
    const lines = buffer.split('\n');
    buffer = lines.pop(); // guarda línea incompleta
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const obj = JSON.parse(line);
        if (obj.type === 'assistant' && obj.message?.content) {
          for (const block of obj.message.content) {
            if (block.type === 'text' && block.text) {
              fullText += block.text;
              send('chunk', block.text);
            }
          }
        } else if (obj.type === 'result' && obj.result && !fullText) {
          // fallback: usa el campo result si no hubo chunks
          fullText = obj.result;
          send('chunk', fullText);
        }
      } catch {}
    }
  });

  proc.stderr.on('data', (d) => {
    console.error('[claude stderr]', d.toString());
  });

  proc.on('close', async () => {
    if (!fullText) {
      send('error', 'No se obtuvo respuesta de Claude. Revisa la consola del servidor.');
      return res.end();
    }

    const slug = slugify(empresa);
    const dir = join(BASE_DIR, slug);
    mkdirSync(dir, { recursive: true });

    const mdPath = join(dir, `analisis-${slug}.md`);
    const docxPath = join(dir, `analisis-${slug}.docx`);
    writeFileSync(mdPath, fullText);

    try {
      await generateDocx(mdPath, docxPath);
      send('done', { slug, mdPath, docxPath });
    } catch (e) {
      send('done', { slug, mdPath, docxPath: null, error: e.message });
    }
    res.end();
  });
});

// Lista de empresas analizadas (para el historial)
app.get('/empresas', (req, res) => {
  try {
    const empresas = [];
    if (!existsSync(BASE_DIR)) return res.json([]);
    const dirs = readdirSync(BASE_DIR, { withFileTypes: true })
      .filter(d => d.isDirectory())
      .sort((a, b) => {
        const ta = statSync(join(BASE_DIR, a.name)).mtime;
        const tb = statSync(join(BASE_DIR, b.name)).mtime;
        return tb - ta; // más reciente primero
      });

    for (const dir of dirs) {
      const slug = dir.name;
      const dirPath = join(BASE_DIR, slug);
      const files = readdirSync(dirPath)
        .filter(f => f.endsWith('.md') || f.endsWith('.docx'))
        .map(f => ({ nombre: f, tipo: f.endsWith('.docx') ? 'docx' : 'md' }));
      if (files.length) {
        empresas.push({
          slug,
          nombre: slug.split('-').map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' '),
          archivos: files
        });
      }
    }
    res.json(empresas);
  } catch (e) {
    res.json([]);
  }
});

// Leer contenido de un archivo
app.get('/empresas/:slug/:filename', (req, res) => {
  const filePath = join(BASE_DIR, req.params.slug, req.params.filename);
  if (!existsSync(filePath)) return res.status(404).send('No encontrado');
  res.setHeader('Content-Type', 'text/plain; charset=utf-8');
  res.send(readFileSync(filePath, 'utf-8'));
});

// Subir archivo a una empresa
app.post('/empresas/:slug/upload', upload.array('archivos'), (req, res) => {
  res.json({ ok: true, files: req.files.map(f => f.originalname) });
});

// Borrar archivo concreto de una empresa
app.delete('/empresas/:slug/:filename', (req, res) => {
  const filePath = join(BASE_DIR, req.params.slug, req.params.filename);
  if (!existsSync(filePath)) return res.status(404).json({ error: 'No encontrado' });
  unlinkSync(filePath);
  res.json({ ok: true });
});

// Borrar empresa completa
app.delete('/empresas/:slug', (req, res) => {
  const dir = join(BASE_DIR, req.params.slug);
  if (!existsSync(dir)) return res.status(404).json({ error: 'No encontrado' });
  rmSync(dir, { recursive: true, force: true });
  res.json({ ok: true });
});

// Descarga del Word
app.get('/descargar/:slug', (req, res) => {
  const slug = req.params.slug;
  const docxPath = join(BASE_DIR, slug, `analisis-${slug}.docx`);
  if (!existsSync(docxPath)) return res.status(404).send('Archivo no encontrado');
  res.download(docxPath);
});

const PORT = 3000;
app.listen(PORT, () => console.log(`✅ Asistente Virtual corriendo en http://localhost:${PORT}`));
