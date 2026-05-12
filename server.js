require('dotenv').config();
const express = require('express');
const Database = require('better-sqlite3');
const cors = require('cors');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const axios = require('axios');
const cron = require('node-cron');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3001;
const ANTHROPIC_KEY = process.env.ANTHROPIC_API_KEY || '';
const LOGIN_USER = process.env.LOGIN_USER || 'admin';
const LOGIN_PASS = process.env.LOGIN_PASS || 'greencar2024';

const uploadsDir = path.join(__dirname, 'uploads');
if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir, { recursive: true });
const upload = multer({ dest: uploadsDir, limits: { fileSize: 10 * 1024 * 1024 } });

app.use(cors({ origin: '*' }));
app.use(express.json({ limit: '10mb' }));
app.use('/uploads', express.static(uploadsDir));
app.use(express.static(path.join(__dirname, 'frontend')));

// ─── AUTH ─────────────────────────────────────────────────────────
const sessions = new Set();

app.post('/api/login', (req, res) => {
  const { usuario, senha } = req.body;
  if (usuario === LOGIN_USER && senha === LOGIN_PASS) {
    const token = Date.now() + '-' + Math.random().toString(36).slice(2);
    sessions.add(token);
    setTimeout(() => sessions.delete(token), 24 * 60 * 60 * 1000);
    return res.json({ ok: true, token });
  }
  res.status(401).json({ error: 'Usuário ou senha incorretos' });
});

app.post('/api/logout', (req, res) => {
  sessions.delete(req.headers['x-session-token']);
  res.json({ ok: true });
});

app.use('/api', (req, res, next) => {
  if (req.path === '/login' || req.path === '/logout') return next();
  const token = req.headers['x-session-token'] || req.query.token;
  if (sessions.has(token)) return next();
  res.status(401).json({ error: 'Não autorizado' });
});

// ─── BANCO ────────────────────────────────────────────────────────
const db = new Database(path.join(__dirname, 'crm.db'));
db.exec(`
  PRAGMA journal_mode=WAL;

  CREATE TABLE IF NOT EXISTS leads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nome TEXT NOT NULL,
    telefone TEXT NOT NULL,
    email TEXT,
    carro_interesse TEXT,
    parcela_max REAL,
    tem_troca INTEGER DEFAULT 0,
    carro_troca TEXT,
    etiqueta TEXT DEFAULT 'geral',
    temperatura TEXT DEFAULT 'morno',
    estagio TEXT DEFAULT 'novo',
    origem TEXT DEFAULT 'Meta Ads',
    observacoes TEXT,
    conversa_historico TEXT,
    ai_score INTEGER DEFAULT 0,
    ai_insight TEXT,
    ai_sugestao TEXT,
    duplicado INTEGER DEFAULT 0,
    proximo_contato TEXT,
    ultimo_contato TEXT,
    created_at TEXT DEFAULT (datetime('now','localtime')),
    updated_at TEXT DEFAULT (datetime('now','localtime'))
  );

  CREATE TABLE IF NOT EXISTS tarefas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id INTEGER NOT NULL,
    titulo TEXT NOT NULL,
    descricao TEXT,
    tipo TEXT DEFAULT 'followup',
    data_vencimento TEXT,
    concluida INTEGER DEFAULT 0,
    concluida_em TEXT,
    criada_por_ia INTEGER DEFAULT 0,
    created_at TEXT DEFAULT (datetime('now','localtime')),
    FOREIGN KEY (lead_id) REFERENCES leads(id) ON DELETE CASCADE
  );

  CREATE TABLE IF NOT EXISTS anotacoes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id INTEGER NOT NULL,
    tipo TEXT DEFAULT 'nota',
    conteudo TEXT,
    created_at TEXT DEFAULT (datetime('now','localtime')),
    FOREIGN KEY (lead_id) REFERENCES leads(id) ON DELETE CASCADE
  );

  CREATE TABLE IF NOT EXISTS veiculos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    marca TEXT NOT NULL,
    modelo TEXT NOT NULL,
    ano TEXT,
    versao TEXT,
    cor TEXT,
    km INTEGER DEFAULT 0,
    preco REAL,
    parcela_estimada REAL,
    status TEXT DEFAULT 'disponivel',
    descricao TEXT,
    created_at TEXT DEFAULT (datetime('now','localtime'))
  );

  CREATE TABLE IF NOT EXISTS ai_relatorios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    tipo TEXT NOT NULL,
    conteudo TEXT NOT NULL,
    created_at TEXT DEFAULT (datetime('now','localtime'))
  );
`);

// ─── MIGRATIONS (garante compatibilidade com bancos antigos) ──────
[
  'ALTER TABLE leads ADD COLUMN conversa_historico TEXT',
  'ALTER TABLE leads ADD COLUMN proximo_contato TEXT',
  'ALTER TABLE leads ADD COLUMN ultimo_contato TEXT',
  'ALTER TABLE leads ADD COLUMN ai_insight TEXT',
  'ALTER TABLE leads ADD COLUMN ai_sugestao TEXT',
  'ALTER TABLE leads ADD COLUMN data_nascimento TEXT',
  'ALTER TABLE leads ADD COLUMN motivo_perda TEXT',
  `CREATE TABLE IF NOT EXISTS tarefas (id INTEGER PRIMARY KEY AUTOINCREMENT, lead_id INTEGER NOT NULL, titulo TEXT NOT NULL, descricao TEXT, tipo TEXT DEFAULT 'followup', data_vencimento TEXT, concluida INTEGER DEFAULT 0, concluida_em TEXT, criada_por_ia INTEGER DEFAULT 0, created_at TEXT DEFAULT (datetime('now','localtime')), FOREIGN KEY (lead_id) REFERENCES leads(id) ON DELETE CASCADE)`,
  `CREATE TABLE IF NOT EXISTS anotacoes (id INTEGER PRIMARY KEY AUTOINCREMENT, lead_id INTEGER NOT NULL, tipo TEXT DEFAULT 'nota', conteudo TEXT, created_at TEXT DEFAULT (datetime('now','localtime')), FOREIGN KEY (lead_id) REFERENCES leads(id) ON DELETE CASCADE)`,
].forEach(sql => { try { db.prepare(sql).run(); } catch(e) {} });
console.log('✅ Migrations ok');

// ─── IA ───────────────────────────────────────────────────────────
async function claudeAI(prompt, maxTokens = 800) {
  if (!ANTHROPIC_KEY) return null;
  try {
    const r = await axios.post('https://api.anthropic.com/v1/messages', {
      model: 'claude-haiku-4-5-20251001',
      max_tokens: maxTokens,
      messages: [{ role: 'user', content: prompt }]
    }, {
      headers: { 'x-api-key': ANTHROPIC_KEY, 'anthropic-version': '2023-06-01', 'Content-Type': 'application/json' },
      timeout: 30000
    });
    return r.data.content[0].text;
  } catch (e) {
    console.error('IA erro:', e?.response?.data?.error?.message || e.message);
    return null;
  }
}

// ─── IA: ANALISAR CONVERSA ────────────────────────────────────────
app.post('/api/ia/analisar-conversa', async (req, res) => {
  const { conversa, salvar_lead_id } = req.body;
  if (!conversa) return res.status(400).json({ error: 'Conversa obrigatória' });

  const agora = new Date();
  const hojeISO = agora.toISOString().split('T')[0];
  const hoje = agora.toLocaleDateString('pt-BR', { weekday: 'long', day: '2-digit', month: '2-digit', year: 'numeric' });
  const amanha = new Date(agora); amanha.setDate(amanha.getDate() + 1);
  const amanhaISO = amanha.toISOString().split('T')[0];
  const semana = new Date(agora); semana.setDate(semana.getDate() + 5);
  const semanaISO = semana.toISOString().split('T')[0];

  const prompt = `Você é especialista em vendas de carros usados. Analise cada mensagem desta conversa.

HOJE: ${hoje} (${hojeISO}) | AMANHÃ: ${amanhaISO} | EM 5 DIAS: ${semanaISO}

COMO IDENTIFICAR DATAS:
- WhatsApp mostra timestamps: [DD/MM/AAAA, HH:MM] ou "hoje", "ontem", dia da semana
- "ultimo_contato" = data da última mensagem do CLIENTE na conversa
- "proximo_contato" = data real mencionada pelo cliente OU sua sugestão lógica

CRITÉRIOS DE TEMPERATURA (seja rigoroso e honesto):
- "quente" = cliente pediu preço/proposta, quer agendar visita, pediu financiamento, demonstrou intenção clara de compra NESTA conversa
- "morno" = cliente tem interesse mas só fez perguntas gerais, ainda está pesquisando, não avançou
- "frio" = cliente sumiu após responder, disse "vou pensar", não demonstrou urgência, respondeu pouco

CRITÉRIOS DE URGÊNCIA DO FOLLOW-UP:
- "hoje" = cliente pediu retorno hoje, ou está claramente pronto para fechar
- "amanha" = lead quente comprovado (pediu proposta, quer agendar)
- "essa_semana" = lead morno, interesse mas sem pressa
- "sem_urgencia" = lead frio

CONVERSA:
${conversa}

Retorne APENAS JSON válido sem markdown:
{
  "nome": "nome completo do cliente extraído da conversa ou null",
  "telefone": "número com DDD ou null",
  "cidade": "cidade ou bairro mencionado ou null",
  "carro_interesse": "marca modelo ano exatos mencionados ou null",
  "parcela_max": numero_em_reais_ou_null,
  "entrada": numero_em_reais_ou_null,
  "tem_troca": true_ou_false,
  "carro_troca": "marca modelo ano do carro de troca ou null",
  "etiqueta": "Ka ou Cruze ou HB20 ou Onix ou Toro ou geral",
  "temperatura": "quente ou morno ou frio (seja honesto)",
  "estagio": "novo ou interessado ou pediu_proposta ou em_negociacao ou sumiu",
  "objecoes": "lista das objeções reais detectadas separadas por vírgula ou null",
  "tom_emocional": "animado ou hesitante ou frio ou urgente ou neutro",
  "ultimo_contato": "data YYYY-MM-DD da última mensagem do cliente",
  "proximo_contato": "data YYYY-MM-DD para o próximo contato",
  "resumo": "3-4 frases: quem é, o que quer, situação atual, pontos críticos",
  "proximo_passo": "ação ESPECÍFICA com detalhes do que fazer (mencione nome, carro, valores)",
  "tarefa_titulo": "ex: Ligar Elisiane — agendar visita Cruze",
  "tarefa_descricao": "descrição detalhada baseada na conversa real",
  "urgencia_followup": "hoje ou amanha ou essa_semana ou sem_urgencia",
  "motivo_followup": "justificativa real baseada na conversa"
}`;

  const txt = await claudeAI(prompt, 1200);
  if (!txt) return res.json({ erro: 'IA indisponível' });

  try {
    const data = JSON.parse(txt.replace(/```json|```/g, '').trim());

    // Determina data da tarefa
    // Normaliza urgencia — aceita 'alta/media/baixa' OU 'hoje/amanha/essa_semana'
    const normUrgencia = (u) => {
      if (!u) return 'essa_semana';
      u = u.toLowerCase();
      if (u === 'alta' || u === 'today' || u === 'hoje') return 'hoje';
      if (u === 'media' || u === 'média' || u === 'amanha' || u === 'amanhã') return 'amanha';
      if (u === 'baixa' || u === 'essa_semana' || u === 'semana') return 'essa_semana';
      if (u === 'sem_urgencia' || u === 'nenhuma' || u === 'none') return 'sem_urgencia';
      return 'essa_semana';
    };
    const urgNorm = normUrgencia(data.urgencia_followup);
    const getDataTarefa = () => {
      if (data.proximo_contato) return data.proximo_contato;
      if (urgNorm === 'hoje') return hojeISO;
      if (urgNorm === 'amanha') return amanhaISO;
      return semanaISO;
    };

    if (salvar_lead_id) {
      // Salva TODOS os campos extraídos no lead
      const updates = ["conversa_historico=?", "updated_at=datetime('now','localtime')"];
      const vals = [conversa];

      // Dados básicos (só atualiza se encontrou na conversa)
      if (data.nome) { updates.push('nome=?'); vals.push(data.nome); }
      if (data.telefone) { updates.push('telefone=?'); vals.push(data.telefone.replace(/\D/g,'')); }
      if (data.carro_interesse) { updates.push('carro_interesse=?'); vals.push(data.carro_interesse); }
      if (data.parcela_max) { updates.push('parcela_max=?'); vals.push(data.parcela_max); }
      if (data.tem_troca !== undefined) { updates.push('tem_troca=?'); vals.push(data.tem_troca ? 1 : 0); }
      if (data.carro_troca) { updates.push('carro_troca=?'); vals.push(data.carro_troca); }
      if (data.etiqueta) { updates.push('etiqueta=?'); vals.push(data.etiqueta); }
      if (data.temperatura) { updates.push('temperatura=?'); vals.push(data.temperatura); }
      if (data.estagio) { updates.push('estagio=?'); vals.push(data.estagio); }
      if (data.proximo_contato) { updates.push('proximo_contato=?'); vals.push(data.proximo_contato); }
      if (data.ultimo_contato) { updates.push('ultimo_contato=?'); vals.push(data.ultimo_contato); }
      // Score e insight da IA
      if (data.resumo) { updates.push('ai_insight=?'); vals.push(data.resumo); }
      if (data.proximo_passo) { updates.push('ai_sugestao=?'); vals.push(data.proximo_passo); }

      vals.push(salvar_lead_id);
      db.prepare(`UPDATE leads SET ${updates.join(',')} WHERE id=?`).run(...vals);

      // Registra anotação detalhada
      const anotConteudo = [
        `🤖 IA analisou a conversa`,
        data.resumo ? `Resumo: ${data.resumo}` : null,
        data.objecoes ? `Objeções: ${data.objecoes}` : null,
        data.tom_emocional ? `Tom: ${data.tom_emocional}` : null,
        data.cidade ? `Cidade: ${data.cidade}` : null,
        data.entrada ? `Entrada disponível: R$ ${data.entrada}` : null,
      ].filter(Boolean).join(' | ');
      db.prepare('INSERT INTO anotacoes (lead_id, tipo, conteudo) VALUES (?,?,?)').run(salvar_lead_id, 'ia', anotConteudo);

      // Cria tarefa de follow-up automaticamente (exceto sem_urgencia)
      if (data.tarefa_titulo && data.urgencia_followup !== 'sem_urgencia') {
        const dataVenc = getDataTarefa();
        db.prepare('INSERT INTO tarefas (lead_id, titulo, descricao, tipo, data_vencimento, criada_por_ia) VALUES (?,?,?,?,?,1)')
          .run(salvar_lead_id, data.tarefa_titulo, data.tarefa_descricao || data.proximo_passo || '', 'followup', dataVenc);
        data._tarefa_criada = true;
        data._tarefa_data = dataVenc;
      } else if (!data.tarefa_titulo) {
        // Se IA não gerou título mas tem urgência, cria tarefa genérica
        if (data.urgencia_followup && data.urgencia_followup !== 'sem_urgencia') {
          const dataVenc = getDataTarefa();
          const lead = db.prepare('SELECT nome FROM leads WHERE id=?').get(salvar_lead_id);
          db.prepare('INSERT INTO tarefas (lead_id, titulo, descricao, tipo, data_vencimento, criada_por_ia) VALUES (?,?,?,?,?,1)')
            .run(salvar_lead_id, `Follow-up — ${lead?.nome || 'Lead'}`, data.proximo_passo || 'Retornar contato', 'followup', dataVenc);
          data._tarefa_criada = true;
          data._tarefa_data = dataVenc;
        }
      }
    }

    res.json(data);
  } catch (e) {
    console.error('Erro parse IA:', e.message, '\nRaw:', txt?.substring(0, 400));
    res.status(500).json({ error: 'Erro ao processar resposta da IA. Tente novamente.', raw: txt?.substring(0, 300) });
  }
});

// ─── IA: SCORE DO LEAD ────────────────────────────────────────────
app.post('/api/ia/analisar-lead/:id', async (req, res) => {
  const lead = db.prepare('SELECT * FROM leads WHERE id=?').get(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Não encontrado' });
  const tarefas = db.prepare('SELECT * FROM tarefas WHERE lead_id=? AND concluida=0').all(lead.id);
  const diasParado = Math.floor((Date.now() - new Date(lead.updated_at)) / 86400000);
  const hoje = new Date().toISOString().split('T')[0];

  const prompt = `Analise este lead de venda de carros. Hoje: ${hoje}. Retorne APENAS JSON sem markdown:
Nome:${lead.nome} Carro:${lead.carro_interesse || '?'} Parcela:R$${lead.parcela_max || '?'} Troca:${lead.tem_troca ? 'sim' : 'não'} Temp:${lead.temperatura} Estágio:${lead.estagio} Parado:${diasParado}d ProxContato:${lead.proximo_contato || 'nenhum'} Tarefas pendentes:${tarefas.length}
${lead.conversa_historico ? 'Conversa disponível: sim' : 'Sem conversa salva'}
{"score":0_a_10,"insight":"análise em 2 frases","sugestao":"ação específica agora","urgencia":"alta ou media ou baixa","precisa_followup":true_ou_false,"dias_para_followup":numero}`;

  const txt = await claudeAI(prompt, 300);
  if (!txt) return res.json({ score: 0, insight: 'IA indisponível', sugestao: '', urgencia: 'baixa' });
  try {
    const data = JSON.parse(txt.replace(/```json|```/g, '').trim());
    db.prepare('UPDATE leads SET ai_score=?, ai_insight=?, ai_sugestao=? WHERE id=?')
      .run(data.score || 0, data.insight || '', data.sugestao || '', lead.id);
    if (data.precisa_followup && data.dias_para_followup > 0) {
      const d = new Date();
      d.setDate(d.getDate() + data.dias_para_followup);
      const dataStr = d.toISOString().split('T')[0];
      db.prepare('UPDATE leads SET proximo_contato=? WHERE id=? AND (proximo_contato IS NULL OR proximo_contato < ?)').run(dataStr, lead.id, dataStr);
    }
    res.json(data);
  } catch { res.json({ score: 0, insight: txt?.substring(0, 100), sugestao: '', urgencia: 'baixa' }); }
});

// ─── IA: ANALISAR TODOS ───────────────────────────────────────────
app.post('/api/ia/analisar-todos', async (req, res) => {
  const leads = db.prepare(`SELECT * FROM leads WHERE estagio NOT IN ('fechado','perdido') LIMIT 20`).all();
  res.json({ message: `Analisando ${leads.length} leads...`, total: leads.length });
  (async () => {
    for (const lead of leads) {
      const diasParado = Math.floor((Date.now() - new Date(lead.updated_at)) / 86400000);
      const prompt = `Lead de carros. JSON sem markdown: Nome:${lead.nome} Carro:${lead.carro_interesse || '?'} Temp:${lead.temperatura} Estágio:${lead.estagio} Parado:${diasParado}d
{"score":0_a_10,"insight":"1 frase","sugestao":"ação agora","urgencia":"alta/media/baixa","precisa_followup":true,"dias_para_followup":3}`;
      const txt = await claudeAI(prompt, 150);
      if (txt) {
        try {
          const d = JSON.parse(txt.replace(/```json|```/g, '').trim());
          db.prepare('UPDATE leads SET ai_score=?, ai_insight=?, ai_sugestao=? WHERE id=?').run(d.score || 0, d.insight || '', d.sugestao || '', lead.id);
        } catch {}
      }
      await new Promise(r => setTimeout(r, 600));
    }
  })();
});

// ─── IA: RELATÓRIO DIÁRIO ─────────────────────────────────────────
async function gerarRelatorioDiario() {
  if (!ANTHROPIC_KEY) return;
  const total = db.prepare('SELECT COUNT(*) as n FROM leads').get().n || 0;
  const quentes = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE temperatura='quente'`).get().n || 0;
  const parados = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE updated_at < datetime('now','-2 days','localtime') AND estagio NOT IN ('fechado','perdido')`).get().n || 0;
  const fechados = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE estagio='fechado'`).get().n || 0;
  const semana = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE created_at >= datetime('now','-7 days','localtime')`).get().n || 0;
  const tarefasHoje = db.prepare(`SELECT COUNT(*) as n FROM tarefas WHERE data_vencimento=date('now','localtime') AND concluida=0`).get().n || 0;
  const por_etiqueta = db.prepare('SELECT etiqueta, COUNT(*) as total FROM leads GROUP BY etiqueta ORDER BY total DESC LIMIT 5').all();
  const topLeads = db.prepare(`SELECT nome,carro_interesse,parcela_max,estagio,ai_score FROM leads WHERE temperatura='quente' AND estagio!='fechado' ORDER BY ai_score DESC LIMIT 5`).all();

  const prompt = `Você é consultor de vendas de carros. Relatório diário MOTIVADOR e ACIONÁVEL em português.

DADOS: Total:${total} Quentes:${quentes} Parados+48h:${parados} Fechados:${fechados} SemanaAtual:${semana} TarefasHoje:${tarefasHoje}
Etiquetas: ${por_etiqueta.map(e => `${e.etiqueta}:${e.total}`).join(', ')}
TopLeads: ${topLeads.map(l => `${l.nome}(${l.carro_interesse || '?'}, score:${l.ai_score})`).join('; ')}

Gere:
1. RESUMO DO DIA (2 frases diretas)
2. 3 AÇÕES PRIORITÁRIAS (específicas, com nomes se disponível)
3. OPORTUNIDADES (leads quentes para fechar)
4. DICA DE VENDAS DO DIA`;

  const txt = await claudeAI(prompt, 800);
  if (txt) db.prepare('INSERT INTO ai_relatorios (tipo, conteudo) VALUES (?,?)').run('diario', txt);
}

cron.schedule('0 8 * * *', gerarRelatorioDiario);

app.get('/api/ia/relatorio', (req, res) => {
  const r = db.prepare('SELECT * FROM ai_relatorios ORDER BY created_at DESC LIMIT 1').get();
  res.json(r || { conteudo: 'Clique em "Gerar relatório" para criar a análise do dia.' });
});
app.post('/api/ia/relatorio/gerar', async (req, res) => {
  res.json({ message: 'Gerando...' });
  await gerarRelatorioDiario();
});

// ─── TAREFAS ──────────────────────────────────────────────────────
app.get('/api/tarefas', (req, res) => {
  const { lead_id, pendentes, vencidas } = req.query;
  let q = `SELECT t.*, l.nome as lead_nome, l.telefone as lead_telefone FROM tarefas t JOIN leads l ON t.lead_id=l.id WHERE 1=1`;
  const p = [];
  if (lead_id) { q += ' AND t.lead_id=?'; p.push(lead_id); }
  if (pendentes) q += ' AND t.concluida=0';
  if (vencidas) q += ` AND t.data_vencimento < date('now','localtime') AND t.concluida=0`;
  q += ' ORDER BY t.concluida ASC, t.data_vencimento ASC, t.created_at DESC';
  res.json(db.prepare(q).all(...p));
});

app.post('/api/tarefas', (req, res) => {
  const { lead_id, titulo, descricao, tipo, data_vencimento } = req.body;
  if (!lead_id || !titulo) return res.status(400).json({ error: 'lead_id e titulo obrigatórios' });
  const r = db.prepare('INSERT INTO tarefas (lead_id, titulo, descricao, tipo, data_vencimento) VALUES (?,?,?,?,?)')
    .run(lead_id, titulo, descricao || null, tipo || 'followup', data_vencimento || null);
  res.json({ id: r.lastInsertRowid });
});

app.put('/api/tarefas/:id/concluir', (req, res) => {
  const tarefa = db.prepare('SELECT * FROM tarefas WHERE id=?').get(req.params.id);
  if (!tarefa) return res.status(404).json({ error: 'Não encontrada' });
  db.prepare(`UPDATE tarefas SET concluida=1, concluida_em=datetime('now','localtime') WHERE id=?`).run(req.params.id);
  // Registra no histórico do lead
  db.prepare('INSERT INTO anotacoes (lead_id, tipo, conteudo) VALUES (?,?,?)').run(
    tarefa.lead_id, 'tarefa_concluida', `✅ Tarefa concluída: ${tarefa.titulo}${tarefa.descricao ? ' — ' + tarefa.descricao : ''}`
  );
  db.prepare(`UPDATE leads SET updated_at=datetime('now','localtime') WHERE id=?`).run(tarefa.lead_id);
  res.json({ ok: true });
});

app.delete('/api/tarefas/:id', (req, res) => {
  db.prepare('DELETE FROM tarefas WHERE id=?').run(req.params.id);
  res.json({ ok: true });
});

app.get('/api/tarefas/hoje', (req, res) => {
  const hoje = new Date().toISOString().split('T')[0];
  const tarefas = db.prepare(`SELECT t.*, l.nome as lead_nome, l.telefone as lead_telefone FROM tarefas t JOIN leads l ON t.lead_id=l.id WHERE t.data_vencimento <= ? AND t.concluida=0 ORDER BY t.data_vencimento ASC`).all(hoje);
  res.json(tarefas);
});

// ─── LEADS ────────────────────────────────────────────────────────
app.get('/api/leads', (req, res) => {
  const { temperatura, etiqueta, troca, parcela_max, estagio, busca, ordenar, data_inicio, data_fim, telefone } = req.query;
  let q = `SELECT l.*,
    (SELECT COUNT(*) FROM tarefas WHERE lead_id=l.id AND concluida=0) as tarefas_pendentes,
    (SELECT COUNT(*) FROM tarefas WHERE lead_id=l.id AND concluida=0 AND data_vencimento < date('now','localtime')) as tarefas_vencidas,
    (SELECT COUNT(*) FROM anotacoes WHERE lead_id=l.id) as total_anotacoes,
    CAST(julianday('now','localtime') - julianday(l.updated_at) AS INTEGER) as dias_parado
    FROM leads l WHERE 1=1`;
  const p = [];
  if (temperatura) { q += ' AND l.temperatura=?'; p.push(temperatura); }
  if (etiqueta) { q += ' AND l.etiqueta=?'; p.push(etiqueta); }
  if (troca === '1') q += ' AND l.tem_troca=1';
  if (estagio) { q += ' AND l.estagio=?'; p.push(estagio); }
  if (parcela_max) { q += ' AND (l.parcela_max IS NULL OR l.parcela_max<=?)'; p.push(Number(parcela_max)); }
  if (busca) { q += ' AND (l.nome LIKE ? OR l.carro_interesse LIKE ? OR l.telefone LIKE ?)'; p.push(`%${busca}%`, `%${busca}%`, `%${busca}%`); }
  if (telefone) { q += ' AND replace(replace(replace(l.telefone,"-","")," ",""),"(","") LIKE ?'; p.push(`%${telefone.replace(/\D/g, '').slice(-8)}`); }
  if (data_inicio) { q += ' AND l.created_at >= ?'; p.push(data_inicio); }
  if (data_fim) { q += ' AND l.created_at <= ?'; p.push(data_fim + ' 23:59:59'); }
  if (ordenar === 'score') q += ' ORDER BY l.ai_score DESC, l.updated_at DESC';
  else if (ordenar === 'recente') q += ' ORDER BY l.created_at DESC';
  else if (ordenar === 'nome') q += ' ORDER BY l.nome ASC';
  else if (ordenar === 'parado') q += ' ORDER BY dias_parado DESC';
  else q += ' ORDER BY l.updated_at DESC';
  res.json(db.prepare(q).all(...p));
});

app.get('/api/leads/:id', (req, res) => {
  const lead = db.prepare('SELECT * FROM leads WHERE id=?').get(req.params.id);
  if (!lead) return res.status(404).json({ error: 'Não encontrado' });
  lead.anotacoes = db.prepare('SELECT * FROM anotacoes WHERE lead_id=? ORDER BY created_at DESC').all(req.params.id);
  lead.tarefas = db.prepare('SELECT * FROM tarefas WHERE lead_id=? ORDER BY concluida ASC, data_vencimento ASC').all(req.params.id);
  lead.dias_parado = Math.floor((Date.now() - new Date(lead.updated_at)) / 86400000);
  res.json(lead);
});

app.post('/api/leads', (req, res) => {
  const { nome, telefone, email, carro_interesse, parcela_max, tem_troca, carro_troca, etiqueta, temperatura, estagio, origem, observacoes, conversa_historico } = req.body;
  if (!nome || !telefone) return res.status(400).json({ error: 'Nome e telefone obrigatórios' });
  const telDigits = telefone.replace(/\D/g, '');
  const dup = db.prepare(`SELECT id FROM leads WHERE replace(replace(replace(telefone,'-',''),' ',''),'(','') LIKE ?`).get(`%${telDigits.slice(-8)}`);
  const { data_nascimento } = req.body;
  const r = db.prepare(`INSERT INTO leads (nome,telefone,email,carro_interesse,parcela_max,tem_troca,carro_troca,etiqueta,temperatura,estagio,origem,observacoes,conversa_historico,data_nascimento,duplicado) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`)
    .run(nome, telefone, email || null, carro_interesse || null, parcela_max || null, tem_troca ? 1 : 0, carro_troca || null, etiqueta || 'geral', temperatura || 'morno', estagio || 'novo', origem || 'Meta Ads', observacoes || null, conversa_historico || null, data_nascimento || null, dup ? 1 : 0);
  res.json({ id: r.lastInsertRowid, duplicado: !!dup, duplicado_id: dup?.id });
});

app.put('/api/leads/:id', (req, res) => {
  const { nome, telefone, email, carro_interesse, parcela_max, tem_troca, carro_troca, etiqueta, temperatura, estagio, origem, observacoes, conversa_historico, proximo_contato, ultimo_contato, data_nascimento, motivo_perda } = req.body;
  db.prepare(`UPDATE leads SET nome=?,telefone=?,email=?,carro_interesse=?,parcela_max=?,tem_troca=?,carro_troca=?,etiqueta=?,temperatura=?,estagio=?,origem=?,observacoes=?,conversa_historico=COALESCE(?,conversa_historico),proximo_contato=?,ultimo_contato=?,data_nascimento=?,motivo_perda=?,updated_at=datetime('now','localtime') WHERE id=?`)
    .run(nome, telefone, email || null, carro_interesse || null, parcela_max || null, tem_troca ? 1 : 0, carro_troca || null, etiqueta || 'geral', temperatura || 'morno', estagio || 'novo', origem || 'Meta Ads', observacoes || null, conversa_historico || null, proximo_contato || null, ultimo_contato || null, data_nascimento || null, motivo_perda || null, req.params.id);
  res.json({ ok: true });
});

app.delete('/api/leads/:id', (req, res) => {
  db.prepare('DELETE FROM leads WHERE id=?').run(req.params.id);
  res.json({ ok: true });
});

app.post('/api/leads/:id/anotacao', (req, res) => {
  const { conteudo, tipo } = req.body;
  if (!conteudo) return res.status(400).json({ error: 'Conteúdo obrigatório' });
  db.prepare('INSERT INTO anotacoes (lead_id, tipo, conteudo) VALUES (?,?,?)').run(req.params.id, tipo || 'nota', conteudo);
  db.prepare(`UPDATE leads SET updated_at=datetime('now','localtime') WHERE id=?`).run(req.params.id);
  res.json({ ok: true });
});

app.post('/api/leads/:id/duplicar', (req, res) => {
  const l = db.prepare('SELECT * FROM leads WHERE id=?').get(req.params.id);
  if (!l) return res.status(404).json({ error: 'Não encontrado' });
  const r = db.prepare(`INSERT INTO leads (nome,telefone,email,carro_interesse,parcela_max,tem_troca,carro_troca,etiqueta,temperatura,estagio,origem,observacoes) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)`)
    .run(`${l.nome} (cópia)`, l.telefone, l.email, l.carro_interesse, l.parcela_max, l.tem_troca, l.carro_troca, l.etiqueta, 'morno', 'novo', l.origem, l.observacoes);
  res.json({ id: r.lastInsertRowid });
});

// ─── IMPORTAR ─────────────────────────────────────────────────────
app.post('/api/leads/importar-texto', (req, res) => {
  const { dados, origem } = req.body;
  const linhas = dados.split('\n').map(l => l.trim()).filter(Boolean);
  let criados = 0, duplicados = 0, erros = 0;
  for (const linha of linhas) {
    try {
      const partes = linha.split(/[,;|\t]/);
      const nome = partes.length > 1 ? partes[0].trim() : 'Lead importado';
      const telefone = (partes.length > 1 ? partes[1] : partes[0]).trim().replace(/\D/g, '');
      if (!telefone || telefone.length < 8) { erros++; continue; }
      const dup = db.prepare(`SELECT id FROM leads WHERE replace(replace(telefone,'-',''),' ','') LIKE ?`).get(`%${telefone.slice(-8)}`);
      if (dup) { duplicados++; continue; }
      db.prepare(`INSERT INTO leads (nome,telefone,origem,etiqueta,temperatura,estagio) VALUES (?,?,?,?,?,?)`)
        .run(nome, telefone, origem || 'Importado', 'geral', 'morno', 'novo');
      criados++;
    } catch { erros++; }
  }
  res.json({ criados, duplicados, erros, total: linhas.length });
});

app.post('/api/leads/importar-excel', upload.single('arquivo'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'Arquivo obrigatório' });
  try {
    const wb = XLSX.readFile(req.file.path);
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    fs.unlinkSync(req.file.path);
    const colMap = {
      nome: ['nome', 'name', 'cliente'], telefone: ['telefone', 'celular', 'whatsapp', 'phone'],
      email: ['email'], carro: ['carro', 'veiculo', 'interesse'], parcela: ['parcela', 'valor'],
      etiqueta: ['etiqueta', 'categoria'], temperatura: ['temperatura', 'temp'],
      estagio: ['estagio', 'fase'], origem: ['origem'], observacoes: ['obs', 'observa'],
      troca: ['troca'], carro_troca: ['carro_troca'],
      conversa: ['conversa', 'historico', 'mensagem', 'chat']
    };
    function findCol(row, keys) {
      const rowKeys = Object.keys(row).map(k => k.toLowerCase().trim());
      for (const key of keys) {
        const idx = rowKeys.findIndex(k => k.includes(key));
        if (idx >= 0) return Object.values(row)[idx];
      }
      return '';
    }
    let criados = 0, duplicados = 0, erros = 0;
    for (const row of rows) {
      try {
        const nome = String(findCol(row, colMap.nome) || '').trim() || 'Lead importado';
        const telefone = String(findCol(row, colMap.telefone) || '').replace(/\D/g, '');
        if (!telefone || telefone.length < 8) { erros++; continue; }
        const dup = db.prepare(`SELECT id FROM leads WHERE replace(replace(telefone,'-',''),' ','') LIKE ?`).get(`%${telefone.slice(-8)}`);
        if (dup) { duplicados++; continue; }
        const parcela = parseFloat(String(findCol(row, colMap.parcela)).replace(/[^0-9.]/g, '')) || null;
        const tem_troca = ['sim', 'yes', '1', 'true'].includes(String(findCol(row, colMap.troca)).toLowerCase());
        const conversa = String(findCol(row, colMap.conversa) || '').trim() || null;
        db.prepare(`INSERT INTO leads (nome,telefone,email,carro_interesse,parcela_max,tem_troca,carro_troca,etiqueta,temperatura,estagio,origem,observacoes,conversa_historico) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`)
          .run(nome, telefone, String(findCol(row, colMap.email) || ''), String(findCol(row, colMap.carro) || ''), parcela, tem_troca ? 1 : 0, String(findCol(row, colMap.carro_troca) || ''), String(findCol(row, colMap.etiqueta) || 'geral'), String(findCol(row, colMap.temperatura) || 'morno'), String(findCol(row, colMap.estagio) || 'novo'), String(findCol(row, colMap.origem) || req.body.origem || 'Importado'), String(findCol(row, colMap.observacoes) || ''), conversa);
        criados++;
      } catch { erros++; }
    }
    res.json({ criados, duplicados, erros, total: rows.length });
  } catch (e) { res.status(400).json({ error: 'Erro ao ler arquivo: ' + e.message }); }
});

// ─── EXPORTAR ─────────────────────────────────────────────────────
app.get('/api/leads/exportar/numeros', (req, res) => {
  const { ids } = req.query;
  let leads;
  if (ids) {
    const list = ids.split(',').map(Number);
    leads = db.prepare(`SELECT nome,telefone FROM leads WHERE id IN (${list.map(() => '?').join(',')})`).all(...list);
  } else {
    leads = db.prepare('SELECT nome,telefone FROM leads').all();
  }
  res.setHeader('Content-Type', 'text/plain');
  res.send(leads.map(l => l.telefone.replace(/\D/g, '')).join('\n'));
});

app.get('/api/leads/exportar/excel', (req, res) => {
  const { ids } = req.query;
  let leads;
  if (ids) {
    const list = ids.split(',').map(Number);
    leads = db.prepare(`SELECT l.*, (SELECT GROUP_CONCAT(tipo||': '||conteudo, ' | ') FROM anotacoes WHERE lead_id=l.id LIMIT 5) as historico FROM leads l WHERE l.id IN (${list.map(() => '?').join(',')})`).all(...list);
  } else {
    leads = db.prepare(`SELECT l.*, (SELECT GROUP_CONCAT(tipo||': '||conteudo, ' | ') FROM anotacoes WHERE lead_id=l.id LIMIT 5) as historico FROM leads l ORDER BY l.updated_at DESC`).all();
  }
  const wb = XLSX.utils.book_new();
  const estagioLabel = { novo: 'Novo', interessado: 'Interessado', pediu_proposta: 'Pediu proposta', em_negociacao: 'Em negociação', sumiu: 'Sumiu', fechado: 'Fechado' };
  const data = leads.map(l => ({
    'Nome': l.nome, 'Telefone': l.telefone, 'Email': l.email || '',
    'Carro de Interesse': l.carro_interesse || '', 'Parcela Máxima (R$)': l.parcela_max || '',
    'Tem Troca': l.tem_troca ? 'Sim' : 'Não', 'Carro de Troca': l.carro_troca || '',
    'Etiqueta': l.etiqueta || '', 'Temperatura': l.temperatura || '',
    'Estágio': estagioLabel[l.estagio] || l.estagio || '', 'Origem': l.origem || '',
    'Score IA': l.ai_score || 0, 'Insight IA': l.ai_insight || '', 'Sugestão IA': l.ai_sugestao || '',
    'Próximo Contato': l.proximo_contato || '', 'Último Contato': l.ultimo_contato || '',
    'Histórico': l.historico || '', 'Observações': l.observacoes || '',
    'Cadastrado em': l.created_at || '', 'Atualizado em': l.updated_at || '',
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  ws['!cols'] = Array(20).fill({ wch: 20 });
  XLSX.utils.book_append_sheet(wb, ws, 'Leads');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="leads_${new Date().toISOString().split('T')[0]}.xlsx"`);
  res.send(buf);
});

app.get('/api/leads/template/excel', (req, res) => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet([{
    nome: 'João Silva',
    telefone: '48999998888',
    email: 'joao@email.com',
    carro_interesse: 'Ka 2020',
    parcela_max: 700,
    tem_troca: 'sim',
    carro_troca: 'Gol 2018',
    etiqueta: 'Ka',
    temperatura: 'quente',
    estagio: 'interessado',
    origem: 'Meta Ads',
    observacoes: 'Quer financiar 80%',
    conversa_historico: '[10:30] Cliente: Oi vi o Ka 2020...'
  }]);
  ws['!cols'] = Array(13).fill({ wch: 20 });
  XLSX.utils.book_append_sheet(wb, ws, 'Template');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename="template_leads.xlsx"');
  res.send(buf);
});

// ─── VEÍCULOS ─────────────────────────────────────────────────────
app.get('/api/veiculos', (req, res) => res.json(db.prepare('SELECT * FROM veiculos ORDER BY created_at DESC').all()));
app.post('/api/veiculos', (req, res) => {
  const { marca, modelo, ano, versao, cor, km, preco, parcela_estimada, status, descricao } = req.body;
  if (!marca || !modelo) return res.status(400).json({ error: 'Marca e modelo obrigatórios' });
  const r = db.prepare('INSERT INTO veiculos (marca,modelo,ano,versao,cor,km,preco,parcela_estimada,status,descricao) VALUES (?,?,?,?,?,?,?,?,?,?)')
    .run(marca, modelo, ano || null, versao || null, cor || null, km || 0, preco || null, parcela_estimada || null, status || 'disponivel', descricao || null);
  const matches = db.prepare(`SELECT * FROM leads WHERE (LOWER(carro_interesse) LIKE ? OR LOWER(etiqueta)=LOWER(?)) AND estagio NOT IN ('fechado','perdido') AND (parcela_max IS NULL OR parcela_max >= ?) ORDER BY ai_score DESC`)
    .all(`%${modelo.toLowerCase()}%`, modelo, parcela_estimada || 0);
  res.json({ id: r.lastInsertRowid, matches: matches.length, leads_match: matches });
});
app.put('/api/veiculos/:id', (req, res) => {
  const { marca, modelo, ano, versao, cor, km, preco, parcela_estimada, status, descricao } = req.body;
  db.prepare('UPDATE veiculos SET marca=?,modelo=?,ano=?,versao=?,cor=?,km=?,preco=?,parcela_estimada=?,status=?,descricao=? WHERE id=?')
    .run(marca, modelo, ano, versao, cor, km, preco, parcela_estimada, status, descricao, req.params.id);
  res.json({ ok: true });
});
app.delete('/api/veiculos/:id', (req, res) => {
  db.prepare('DELETE FROM veiculos WHERE id=?').run(req.params.id);
  res.json({ ok: true });
});
app.get('/api/veiculos/:id/match', (req, res) => {
  const v = db.prepare('SELECT * FROM veiculos WHERE id=?').get(req.params.id);
  if (!v) return res.status(404).json({ error: 'Não encontrado' });
  const matches = db.prepare(`SELECT * FROM leads WHERE (LOWER(carro_interesse) LIKE ? OR LOWER(etiqueta)=LOWER(?)) AND estagio NOT IN ('fechado','perdido') AND (parcela_max IS NULL OR parcela_max >= ?) ORDER BY ai_score DESC`)
    .all(`%${v.modelo.toLowerCase()}%`, v.modelo, v.parcela_estimada || 0);
  res.json({ veiculo: v, matches });
});
app.get('/api/veiculos/exportar/excel', (req, res) => {
  const veiculos = db.prepare('SELECT * FROM veiculos ORDER BY created_at DESC').all();
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(veiculos.map(v => ({ Marca: v.marca, Modelo: v.modelo, Ano: v.ano || '', Versão: v.versao || '', Cor: v.cor || '', KM: v.km || 0, 'Preço R$': v.preco || '', 'Parcela R$': v.parcela_estimada || '', Status: v.status, Descrição: v.descricao || '', 'Cadastrado em': v.created_at || '' })));
  ws['!cols'] = Array(11).fill({ wch: 16 });
  XLSX.utils.book_append_sheet(wb, ws, 'Estoque');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="estoque_${new Date().toISOString().split('T')[0]}.xlsx"`);
  res.send(buf);
});
app.get('/api/veiculos/template/excel', (req, res) => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet([{ marca: 'Ford', modelo: 'Ka', ano: '2020', versao: 'SE', cor: 'Branco', km: 45000, preco: 58000, parcela_estimada: 720, status: 'disponivel', descricao: 'Único dono' }]);
  ws['!cols'] = Array(10).fill({ wch: 16 });
  XLSX.utils.book_append_sheet(wb, ws, 'Template');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename="template_estoque.xlsx"');
  res.send(buf);
});
app.post('/api/veiculos/importar-excel', upload.single('arquivo'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'Arquivo obrigatório' });
  try {
    const wb = XLSX.readFile(req.file.path);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
    fs.unlinkSync(req.file.path);
    let criados = 0, duplicados = 0, erros = 0;
    for (const row of rows) {
      try {
        const keys = Object.keys(row).map(k => k.toLowerCase());
        const get = (...names) => { for (const n of names) { const i = keys.findIndex(k => k.includes(n)); if (i >= 0) return Object.values(row)[i]; } return ''; };
        const marca = String(get('marca') || '').trim();
        const modelo = String(get('modelo') || '').trim();
        if (!marca || !modelo) { erros++; continue; }
        const ano = String(get('ano') || '').trim();
        const dup = db.prepare('SELECT id FROM veiculos WHERE LOWER(marca)=LOWER(?) AND LOWER(modelo)=LOWER(?)').get(marca, modelo);
        if (dup) { duplicados++; continue; }
        db.prepare('INSERT INTO veiculos (marca,modelo,ano,versao,cor,km,preco,parcela_estimada,status,descricao) VALUES (?,?,?,?,?,?,?,?,?,?)')
          .run(marca, modelo, ano || null, String(get('versao', 'versão') || ''), String(get('cor') || ''), parseInt(String(get('km') || '0').replace(/\D/g, '')) || 0, parseFloat(String(get('preco', 'preço') || '').replace(/[^0-9.]/g, '')) || null, parseFloat(String(get('parcela') || '').replace(/[^0-9.]/g, '')) || null, String(get('status') || 'disponivel'), String(get('descricao', 'descrição', 'obs') || ''));
        criados++;
      } catch { erros++; }
    }
    res.json({ criados, duplicados, erros, total: rows.length });
  } catch (e) { res.status(400).json({ error: e.message }); }
});


// ─── IA: ANALISAR EM LOTE (leads com conversa) ───────────────────
// Armazena status do processo em memória
const loteStatus = { rodando: false, total: 0, processados: 0, erros: 0, log: [] };

app.get('/api/ia/lote/status', (req, res) => {
  res.json(loteStatus);
});

app.post('/api/ia/lote/iniciar', async (req, res) => {
  if (loteStatus.rodando) return res.json({ message: 'Já está rodando', status: loteStatus });

  // Busca leads com conversa salva e sem score ou score 0
  const leads = db.prepare(`SELECT * FROM leads WHERE conversa_historico IS NOT NULL AND conversa_historico != '' AND estagio NOT IN ('fechado') ORDER BY ai_score ASC LIMIT 50`).all();

  if (!leads.length) return res.json({ message: 'Nenhum lead com conversa para analisar', total: 0 });

  loteStatus.rodando = true;
  loteStatus.total = leads.length;
  loteStatus.processados = 0;
  loteStatus.erros = 0;
  loteStatus.log = [];

  res.json({ message: `Iniciando análise de ${leads.length} leads...`, total: leads.length });

  // Processa em background
  (async () => {
    const agora = new Date();
    const hojeISO = agora.toISOString().split('T')[0];
    const amanha = new Date(agora); amanha.setDate(amanha.getDate() + 1);
    const amanhaISO = amanha.toISOString().split('T')[0];
    const semana = new Date(agora); semana.setDate(semana.getDate() + 5);
    const semanaISO = semana.toISOString().split('T')[0];

    for (const lead of leads) {
      try {
        loteStatus.log.push(`🔄 Analisando: ${lead.nome}...`);

        const prompt = `Você é especialista em vendas de carros. Analise esta conversa do WhatsApp.
HOJE: ${hojeISO} | AMANHÃ: ${amanhaISO} | EM 5 DIAS: ${semanaISO}

CRITÉRIOS DE TEMPERATURA:
- quente: pediu preço/proposta/visita/financiamento com intenção clara
- morno: interesse mas sem avanço concreto
- frio: sumiu, vai pensar sem data, respondeu pouco

CONVERSA:
${lead.conversa_historico.substring(0, 3000)}

Retorne APENAS JSON sem markdown:
{"nome":"nome do cliente ou null","telefone":"número ou null","cidade":"cidade ou null","carro_interesse":"marca modelo ou null","parcela_max":numero_ou_null,"tem_troca":true_ou_false,"carro_troca":"ou null","etiqueta":"Ka/Cruze/HB20/Onix/Toro/geral","temperatura":"quente/morno/frio","estagio":"novo/interessado/pediu_proposta/em_negociacao/sumiu","objecoes":"ou null","ultimo_contato":"YYYY-MM-DD ou null","proximo_contato":"YYYY-MM-DD ou null","resumo":"2-3 frases","proximo_passo":"ação concreta","tarefa_titulo":"título curto ou null","tarefa_descricao":"detalhes ou null","urgencia_followup":"hoje/amanha/essa_semana/sem_urgencia"}`;

        const txt = await claudeAI(prompt, 800);
        if (!txt) { loteStatus.erros++; loteStatus.log.push(`❌ ${lead.nome}: IA indisponível`); continue; }

        const data = JSON.parse(txt.replace(/```json|```/g, '').trim());

        // Atualiza lead com todos os dados
        const updates = ["updated_at=datetime('now','localtime')"];
        const vals = [];
        if (data.nome && data.nome !== lead.nome) { updates.push('nome=?'); vals.push(data.nome); }
        if (data.carro_interesse) { updates.push('carro_interesse=?'); vals.push(data.carro_interesse); }
        if (data.parcela_max) { updates.push('parcela_max=?'); vals.push(data.parcela_max); }
        if (data.tem_troca !== undefined) { updates.push('tem_troca=?'); vals.push(data.tem_troca ? 1 : 0); }
        if (data.carro_troca) { updates.push('carro_troca=?'); vals.push(data.carro_troca); }
        if (data.etiqueta) { updates.push('etiqueta=?'); vals.push(data.etiqueta); }
        if (data.temperatura) { updates.push('temperatura=?'); vals.push(data.temperatura); }
        if (data.estagio) { updates.push('estagio=?'); vals.push(data.estagio); }
        if (data.proximo_contato) { updates.push('proximo_contato=?'); vals.push(data.proximo_contato); }
        if (data.ultimo_contato) { updates.push('ultimo_contato=?'); vals.push(data.ultimo_contato); }
        if (data.resumo) { updates.push('ai_insight=?'); vals.push(data.resumo); }
        if (data.proximo_passo) { updates.push('ai_sugestao=?'); vals.push(data.proximo_passo); }
        updates.push('ai_score=?'); vals.push(data.temperatura === 'quente' ? 8 : data.temperatura === 'morno' ? 5 : 2);
        vals.push(lead.id);
        db.prepare(`UPDATE leads SET ${updates.join(',')} WHERE id=?`).run(...vals);

        // Anotação
        db.prepare('INSERT INTO anotacoes (lead_id, tipo, conteudo) VALUES (?,?,?)').run(
          lead.id, 'ia', `🤖 Análise em lote: ${data.resumo || ''}${data.objecoes ? ' | Objeções: ' + data.objecoes : ''}${data.cidade ? ' | Cidade: ' + data.cidade : ''}`
        );

        // Normaliza urgencia — aceita qualquer formato que a IA retorne
        const urg = (() => {
          const u = (data.urgencia_followup || '').toLowerCase();
          if (u === 'alta' || u === 'hoje' || u === 'today') return 'amanha';
          if (u === 'media' || u === 'média' || u === 'amanha') return 'amanha';
          if (u === 'baixa' || u === 'essa_semana') return 'essa_semana';
          if (u === 'sem_urgencia' || u === 'nenhuma') return 'sem_urgencia';
          return 'essa_semana'; // padrão: sempre cria tarefa
        })();

        // Cria tarefa SEMPRE (exceto sem_urgencia explícita)
        const titulo_tarefa = data.tarefa_titulo || `Follow-up — ${lead.nome}`;
        if (urg !== 'sem_urgencia') {
          const dataVenc = data.proximo_contato || (urg === 'hoje' ? hojeISO : urg === 'amanha' ? amanhaISO : semanaISO);
          const jaTemTarefa = db.prepare('SELECT id FROM tarefas WHERE lead_id=? AND concluida=0').get(lead.id);
          if (!jaTemTarefa) {
            db.prepare('INSERT INTO tarefas (lead_id, titulo, descricao, tipo, data_vencimento, criada_por_ia) VALUES (?,?,?,?,?,1)')
              .run(lead.id, titulo_tarefa, data.tarefa_descricao || data.proximo_passo || 'Retornar contato com o lead', 'followup', dataVenc);
          }
        }

        loteStatus.processados++;
        loteStatus.log.push(`✅ ${lead.nome}: ${data.temperatura} | ${data.estagio}${data.tarefa_titulo ? ' | 📋 tarefa criada' : ''}`);
        if (loteStatus.log.length > 100) loteStatus.log = loteStatus.log.slice(-100);

      } catch (e) {
        loteStatus.erros++;
        loteStatus.log.push(`❌ ${lead.nome}: ${e.message}`);
      }
      await new Promise(r => setTimeout(r, 800)); // Pausa entre requests
    }
    loteStatus.rodando = false;
    loteStatus.log.push(`🎉 Concluído! ${loteStatus.processados} analisados, ${loteStatus.erros} erros`);
  })();
});

// ─── DASHBOARD ────────────────────────────────────────────────────
app.get('/api/dashboard', (req, res) => {
  try {
    const hoje = new Date().toISOString().split('T')[0];
    const total = db.prepare('SELECT COUNT(*) as n FROM leads').get().n || 0;
    const quentes = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE temperatura='quente'`).get().n || 0;
    const frios = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE temperatura='frio'`).get().n || 0;
    // Follow-up: leads ativos sem contato há mais de 48h OU leads novos sem score
    const followup = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE estagio NOT IN ('fechado','comprou_outro','desqualificado','perdido') AND (updated_at < datetime('now','-2 days','localtime') OR ai_score=0)`).get().n || 0;
    const fechados = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE estagio IN ('fechado','fechado_ganho')`).get().n || 0;
    const semana = db.prepare(`SELECT COUNT(*) as n FROM leads WHERE created_at >= datetime('now','-7 days','localtime')`).get().n || 0;
    let tarefas_hoje = 0, tarefas_vencidas = 0;
    try {
      tarefas_hoje = db.prepare(`SELECT COUNT(*) as n FROM tarefas WHERE data_vencimento <= ? AND concluida=0`).get(hoje).n || 0;
      tarefas_vencidas = db.prepare(`SELECT COUNT(*) as n FROM tarefas WHERE data_vencimento < ? AND concluida=0`).get(hoje).n || 0;
    } catch(e) { console.log('tarefas query error:', e.message); }
    const por_etiqueta = db.prepare('SELECT etiqueta, COUNT(*) as total FROM leads GROUP BY etiqueta ORDER BY total DESC').all();
    const por_estagio = db.prepare('SELECT estagio, COUNT(*) as total FROM leads GROUP BY estagio ORDER BY total DESC').all();
    const por_origem = db.prepare('SELECT origem, COUNT(*) as total, SUM(CASE WHEN estagio="fechado" THEN 1 ELSE 0 END) as fechados FROM leads GROUP BY origem ORDER BY total DESC').all();
    const leads_followup = db.prepare(`SELECT l.*, CAST(julianday('now','localtime') - julianday(l.updated_at) AS INTEGER) as dias_parado FROM leads l WHERE l.estagio NOT IN ('fechado','fechado_ganho','comprou_outro','desqualificado','perdido') ORDER BY l.updated_at ASC, l.ai_score DESC LIMIT 30`).all();
    const contato_hoje = db.prepare(`SELECT * FROM leads WHERE proximo_contato <= ? AND estagio NOT IN ('fechado','fechado_ganho','comprou_outro','desqualificado','perdido') ORDER BY proximo_contato ASC`).all(hoje);
    // Aniversários de hoje
    const hoje_mmdd = hoje.slice(5); // MM-DD
    let aniversarios = [];
    try {
      aniversarios = db.prepare(`SELECT id, nome, telefone, data_nascimento FROM leads WHERE data_nascimento IS NOT NULL AND substr(data_nascimento,6,5)=?`).all(hoje_mmdd);
    } catch(e) {}
    const veiculos_disponiveis = db.prepare(`SELECT COUNT(*) as n FROM veiculos WHERE status='disponivel'`).get().n || 0;
    const taxa_conversao = total > 0 ? ((fechados / total) * 100).toFixed(1) : '0.0';
    res.json({ total, quentes, frios, followup, fechados, semana, taxa_conversao, tarefas_hoje, tarefas_vencidas, por_etiqueta, por_estagio, por_origem, leads_followup, contato_hoje, aniversarios, veiculos_disponiveis });
  } catch(e) {
    console.error('Dashboard erro:', e.message);
    res.status(500).json({ error: e.message, total: 0, quentes: 0, frios: 0, followup: 0, fechados: 0, semana: 0, taxa_conversao: '0.0', tarefas_hoje: 0, tarefas_vencidas: 0, por_etiqueta: [], por_estagio: [], por_origem: [], leads_followup: [], contato_hoje: [], veiculos_disponiveis: 0 });
  }
});

app.get('/api/relatorio/semanal', (req, res) => {
  res.json({
    leads_semana: db.prepare(`SELECT COUNT(*) as n FROM leads WHERE created_at >= datetime('now','-7 days','localtime')`).get().n || 0,
    quentes_semana: db.prepare(`SELECT COUNT(*) as n FROM leads WHERE created_at >= datetime('now','-7 days','localtime') AND temperatura='quente'`).get().n || 0,
    fechados_semana: db.prepare(`SELECT COUNT(*) as n FROM leads WHERE created_at >= datetime('now','-7 days','localtime') AND estagio='fechado'`).get().n || 0,
    tarefas_concluidas: db.prepare(`SELECT COUNT(*) as n FROM tarefas WHERE concluida=1 AND concluida_em >= datetime('now','-7 days','localtime')`).get().n || 0,
    melhor_etiqueta: db.prepare(`SELECT etiqueta, COUNT(*) as total FROM leads WHERE created_at >= datetime('now','-7 days','localtime') GROUP BY etiqueta ORDER BY total DESC LIMIT 1`).get() || null,
  });
});

// ─── GOOGLE SHEETS ────────────────────────────────────────────────
const configPath = path.join(__dirname, 'config.json');
function getConfig() { try { return JSON.parse(fs.readFileSync(configPath, 'utf8')); } catch { return {}; } }
function saveConfig(c) { fs.writeFileSync(configPath, JSON.stringify(c, null, 2)); }
app.get('/api/config', (req, res) => res.json(getConfig()));
app.post('/api/config', (req, res) => { saveConfig(req.body); res.json({ ok: true }); });

app.post('/api/sheets/sync', async (req, res) => {
  const cfg = getConfig();
  if (!cfg.sheets_url) return res.status(400).json({ error: 'URL do Google Sheets não configurada' });
  const match = cfg.sheets_url.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (!match) return res.status(400).json({ error: 'URL inválida' });
  const sheetId = match[1];
  const tabName = cfg.sheets_tab || 'Sheet1';
  try {
    const csvUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(tabName)}`;
    const r = await axios.get(csvUrl, { timeout: 15000, responseType: 'text' });
    const linhas = r.data.split('\n').map(l => l.replace(/"/g, '').trim()).filter(Boolean);
    if (linhas.length < 2) return res.status(400).json({ error: 'Planilha vazia' });
    const header = linhas[0].split(',').map(h => h.toLowerCase().trim());
    const findIdx = (keys) => { for (const k of keys) { const i = header.findIndex(h => h.includes(k)); if (i >= 0) return i; } return -1; };
    const iTel = findIdx(['telefone', 'celular', 'whatsapp', 'phone']);
    const iNome = findIdx(['nome', 'name', 'cliente']);
    if (iTel < 0) return res.status(400).json({ error: 'Coluna de telefone não encontrada' });
    let criados = 0, duplicados = 0, erros = 0;
    for (let i = 1; i < linhas.length; i++) {
      try {
        const cols = linhas[i].split(',');
        const tel = cols[iTel]?.replace(/\D/g, '') || '';
        if (!tel || tel.length < 8) { erros++; continue; }
        const dup = db.prepare(`SELECT id FROM leads WHERE replace(replace(telefone,'-',''),' ','') LIKE ?`).get(`%${tel.slice(-8)}`);
        if (dup) { duplicados++; continue; }
        db.prepare(`INSERT INTO leads (nome,telefone,origem,etiqueta,temperatura,estagio) VALUES (?,?,?,?,?,?)`)
          .run(iNome >= 0 ? cols[iNome]?.trim() || 'Lead do Sheets' : 'Lead do Sheets', tel, 'Google Sheets', 'geral', 'morno', 'novo');
        criados++;
      } catch { erros++; }
    }
    res.json({ criados, duplicados, erros, total: linhas.length - 1 });
  } catch (e) {
    res.status(500).json({ error: 'Erro ao acessar planilha. Verifique se está pública.' });
  }
});

// ─── WEBHOOK WASPEED ──────────────────────────────────────────────
// Endpoint público — sem autenticação de sessão (usa API key)
app.post('/api/webhook/waspeed', async (req, res) => {
  try {
    const payload = req.body;
    console.log('📨 Webhook Waspeed recebido:', JSON.stringify(payload).substring(0, 300));

    // Extrai campos do payload do Waspeed
    // Formatos possíveis: { numero, nome, etiqueta, mensagens, evento }
    const numero = payload.numero || payload.phone || payload.telefone || payload.number || '';
    const nome = payload.nome || payload.name || payload.contato || 'Lead WhatsApp';
    const etiqueta = payload.etiqueta || payload.label || payload.tag || 'geral';
    const evento = payload.evento || payload.event || payload.tipo || '';
    const mensagem = Array.isArray(payload.mensagens)
      ? payload.mensagens.map(m => m.texto || m.text || m.body || m).filter(Boolean).join('\n')
      : (payload.mensagem || payload.message || payload.body || '');

    // Limpa o número
    const tel = String(numero).replace(/\D/g, '');
    if (!tel || tel.length < 8) {
      return res.status(400).json({ error: 'Número inválido', recebido: numero });
    }

    // Verifica duplicado por telefone
    const dup = db.prepare(`SELECT id, nome FROM leads WHERE replace(replace(replace(telefone,'-',''),' ',''),'(','') LIKE ?`).get(`%${tel.slice(-8)}`);

    if (dup) {
      // Lead já existe — registra nova mensagem como anotação se tiver conteúdo
      if (mensagem) {
        db.prepare('INSERT INTO anotacoes (lead_id, tipo, conteudo) VALUES (?,?,?)').run(
          dup.id, 'nota', `📱 Nova mensagem via WhatsApp: ${mensagem.substring(0, 500)}`
        );
        db.prepare(`UPDATE leads SET updated_at=datetime('now','localtime') WHERE id=?`).run(dup.id);
      }
      console.log(`✅ Lead existente atualizado: ${dup.nome} (id=${dup.id})`);
      return res.json({ ok: true, acao: 'atualizado', lead_id: dup.id, nome: dup.nome });
    }

    // Mapeia etiqueta do Waspeed para etiqueta do CRM
    const etiquetaMap = {
      'ka': 'Ka', 'cruze': 'Cruze', 'hb20': 'HB20', 'onix': 'Onix', 'toro': 'Toro'
    };
    const etiqCRM = etiquetaMap[etiqueta.toLowerCase()] || 'geral';

    // Cria novo lead
    const r = db.prepare(`INSERT INTO leads (nome, telefone, origem, etiqueta, temperatura, estagio, observacoes, conversa_historico) VALUES (?,?,?,?,?,?,?,?)`)
      .run(
        nome.trim() || 'Lead WhatsApp',
        tel,
        'WhatsApp / Waspeed',
        etiqCRM,
        'morno',
        'novo',
        `Lead recebido via Waspeed. Evento: ${evento}`,
        mensagem || null
      );

    // Salva mensagem como conversa_historico para IA analisar depois
    if (mensagem && leadId) {
      db.prepare('UPDATE leads SET conversa_historico=? WHERE id=?').run(mensagem, leadId);
    }

    const leadId = r.lastInsertRowid;

    // Se tiver mensagem, cria tarefa de follow-up automática
    if (mensagem) {
      const amanha = new Date(); amanha.setDate(amanha.getDate() + 1);
      const amanhaISO = amanha.toISOString().split('T')[0];
      db.prepare('INSERT INTO tarefas (lead_id, titulo, descricao, tipo, data_vencimento, criada_por_ia) VALUES (?,?,?,?,?,0)')
        .run(leadId, `Retornar contato — ${nome}`, `Novo lead via WhatsApp. Mensagem: ${mensagem.substring(0, 200)}`, 'followup', amanhaISO);
    }

    console.log(`✅ Novo lead criado via Waspeed: ${nome} (${tel}) id=${leadId}`);
    res.json({ ok: true, acao: 'criado', lead_id: leadId, nome, telefone: tel });

  } catch (e) {
    console.error('❌ Erro webhook Waspeed:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// Endpoint de teste do webhook (GET para verificar se está ativo)
app.get('/api/webhook/waspeed', (req, res) => {
  res.json({ ok: true, status: 'Webhook CRM Autos Pro ativo', timestamp: new Date().toISOString() });
});


// ─── KANBAN ───────────────────────────────────────────────────────
app.get('/api/kanban', (req, res) => {
  const estagios = ['novo', 'interessado', 'pediu_proposta', 'em_negociacao', 'sumiu', 'fechado'];
  const resultado = {};
  estagios.forEach(est => {
    resultado[est] = db.prepare(`
      SELECT id, nome, telefone, carro_interesse, parcela_max, temperatura, etiqueta, ai_score,
        CAST(julianday('now','localtime') - julianday(updated_at) AS INTEGER) as dias_parado,
        (SELECT COUNT(*) FROM tarefas WHERE lead_id=leads.id AND concluida=0) as tarefas_pendentes
      FROM leads WHERE estagio=? ORDER BY ai_score DESC, updated_at DESC LIMIT 30
    `).all(est);
  });
  res.json(resultado);
});

app.put('/api/leads/:id/estagio', (req, res) => {
  const { estagio } = req.body;
  const estagios = ['novo','interessado','pediu_proposta','em_negociacao','sumiu','fechado'];
  if (!estagios.includes(estagio)) return res.status(400).json({ error: 'Estágio inválido' });
  db.prepare(`UPDATE leads SET estagio=?, updated_at=datetime('now','localtime') WHERE id=?`).run(estagio, req.params.id);
  res.json({ ok: true });
});

app.get('*', (req, res) => res.sendFile(path.join(__dirname, 'frontend', 'index.html')));

app.listen(PORT, () => {
  console.log(`🚗 CRM Autos Pro v3 rodando na porta ${PORT}`);
  const hoje = new Date().toISOString().split('T')[0];
  const relHoje = db.prepare(`SELECT id FROM ai_relatorios WHERE created_at LIKE ? AND tipo='diario'`).get(`${hoje}%`);
  if (!relHoje && ANTHROPIC_KEY) setTimeout(gerarRelatorioDiario, 8000);
});
