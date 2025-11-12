import wppconnect from '@wppconnect-team/wppconnect';
import { GoogleSpreadsheet } from 'google-spreadsheet';
import { JWT } from 'google-auth-library';
import fs from 'fs/promises';
import path from 'path';

// ──────────────────────────────────────────────────────────────────────────────
// CONFIGURAÇÃO
// ──────────────────────────────────────────────────────────────────────────────
const SPREADSHEET_ID = '1QrlmoSDOPfqQC8sfXWPrxCCxz98yyh-XSfMWO9UKjJM';

// Limite diário de contas por número (aplicado para “demo” e “mais uma”)
const LIMITE_DIARIO = 3;

// Tempo (ms) para expirar o estado de escolha de plataforma
const ESCOLHA_TIMEOUT_MS = 10 * 60 * 1000; // 10 minutos

// ──────────────────────────────────────────────────────────────────────────────
// ESTADO EM MEMÓRIA
// ──────────────────────────────────────────────────────────────────────────────
let autorizados = [];              // [ '5599999999999', ... ]
let demos = [];                    // [ { login, senha, plataforma }, ... ]
let registros = [];                // [ { numero, login, data }, ... ]
let sheetDemos;                    // referência aba ContasDemo
let sheetRegistros;               // referência aba Registros

// Estado por usuário
const aguardandoPlataforma = new Map();     // numero -> true/false
const aguardandoTimer = new Map();          // numero -> timeoutId
const ultimaPlataformaUsada = new Map();    // numero -> 'V5Moon', 'V5Gift', etc.

// ──────────────────────────────────────────────────────────────────────────────
// CARREGAMENTO DA PLANILHA
// ──────────────────────────────────────────────────────────────────────────────
async function carregarDados(credentials) {
  try {
    const serviceAccountAuth = new JWT({
      email: credentials.client_email,
      key: credentials.private_key.replace(/\\n/g, '\n'),
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });

    const doc = new GoogleSpreadsheet(SPREADSHEET_ID, serviceAccountAuth);
    await doc.loadInfo();

    const sheetAutorizados = doc.sheetsByTitle['NumerosAutorizados'];
    sheetDemos = doc.sheetsByTitle['ContasDemo'];
    sheetRegistros = doc.sheetsByTitle['Registros'];

    const autorizadosRows = await sheetAutorizados.getRows();
    const demosRows = await sheetDemos.getRows();
    const registrosRows = await sheetRegistros.getRows();

    autorizados = autorizadosRows.map(row => {
      const idx = row._worksheet._headerValues.indexOf('numero');
      return row._rawData[idx];
    }).filter(Boolean);

    demos = demosRows.map(row => {
      const ws = row._worksheet;
      return {
        login: row._rawData[ws._headerValues.indexOf('usuario')],
        senha: row._rawData[ws._headerValues.indexOf('senha')],
        plataforma: row._rawData[ws._headerValues.indexOf('plataforma')]
      };
    }).filter(d => d.login && d.senha && d.plataforma);

    registros = (registrosRows || []).map(row => {
      const ws = row._worksheet;
      return {
        numero: row._rawData[ws._headerValues.indexOf('numero')],
        login: row._rawData[ws._headerValues.indexOf('conta')],
        data: row._rawData[ws._headerValues.indexOf('data')]
      };
    }).filter(r => r.numero && r.login && r.data);

    console.log('📊 Dados da planilha carregados:', new Date().toLocaleString());
    console.log(`Autorizados: ${autorizados.length} | Demos: ${demos.length} | Registros: ${registros.length}`);
  } catch (e) {
    console.error('❌ Erro ao carregar dados da planilha:', e);
  }
}

// ──────────────────────────────────────────────────────────────────────────────
// HELPERS
// ──────────────────────────────────────────────────────────────────────────────
function agoraBrasil() {
  const agora = new Date();
  return agora.toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' });
}

function normalizarTexto(txt) {
  return (txt || '')
    .toString()
    .trim()
    .toLowerCase();
}

function setAguardando(numero, ativo) {
  // limpa timer anterior
  if (aguardandoTimer.has(numero)) {
    clearTimeout(aguardandoTimer.get(numero));
    aguardandoTimer.delete(numero);
  }
  if (ativo) {
    aguardandoPlataforma.set(numero, true);
    const t = setTimeout(() => {
      aguardandoPlataforma.delete(numero);
      aguardandoTimer.delete(numero);
    }, ESCOLHA_TIMEOUT_MS);
    aguardandoTimer.set(numero, t);
  } else {
    aguardandoPlataforma.delete(numero);
  }
}

function plataformasDisponiveis() {
  // plataformas únicas com pelo menos 1 demo no pool atual
  const set = new Set();
  for (const d of demos) {
    if (d && d.plataforma) set.add(d.plataforma);
  }
  return Array.from(set);
}

async function registrarEntrega(numero, login, data) {
  try {
    await sheetRegistros.addRow({ numero, conta: login, data });
    registros.push({ numero, login, data });
  } catch (e) {
    console.error('❌ Erro ao registrar entrega na aba Registros:', e);
  }
}

async function removerDemoDaPlanilha(demo) {
  try {
    const linhasDemos = await sheetDemos.getRows();
    const ws = sheetDemos;
    const colUsuario = ws._headerValues.indexOf('usuario');
    const colSenha = ws._headerValues.indexOf('senha');
    const linha = linhasDemos.find(l =>
      l._rawData[colUsuario] === demo.login && l._rawData[colSenha] === demo.senha
    );
    if (linha) await linha.delete();
    // Atualiza cache local
    demos = demos.filter(d => !(d.login === demo.login && d.senha === demo.senha));
  } catch (e) {
    console.error('❌ Erro ao remover demo da planilha ContasDemo:', e);
  }
}

function checarLimite(numero) {
  const hoje = agoraBrasil();
  const qtdHoje = registros.filter(r => r.numero === numero && r.data === hoje).length;
  return qtdHoje < LIMITE_DIARIO;
}

// Envia uma demo da plataforma especificada
async function enviarDemo(numero, plataforma, chatId, client) {
  const hoje = agoraBrasil();

  if (!autorizados.includes(numero)) {
    await client.sendText(chatId, '❌ Você não está autorizado a receber uma conta demo.');
    return;
  }

  if (!checarLimite(numero)) {
    await client.sendText(chatId, '⚠️ Você já recebeu suas contas demo hoje.');
    return;
  }

  const demo = demos.find(d => d.plataforma === plataforma);
  if (!demo) {
    await client.sendText(chatId, `❌ Não há demos disponíveis para a plataforma ${plataforma}. Envie "demo" para escolher outra plataforma.`);
    return;
  }

  await client.sendText(
    chatId,
    `✅ Aqui está sua demo da plataforma ${plataforma}:\nLogin: ${demo.login}\nSenha: ${demo.senha}`
  );

  await registrarEntrega(numero, demo.login, hoje);
  await removerDemoDaPlanilha(demo);

  // guarda última plataforma usada
  ultimaPlataformaUsada.set(numero, plataforma);
}

// ──────────────────────────────────────────────────────────────────────────────
// MAIN
// ──────────────────────────────────────────────────────────────────────────────
async function main() {
  try {
    const credentialsPath = path.resolve('./credentials.json');
    const credentialsRaw = await fs.readFile(credentialsPath, 'utf-8');
    const credentials = JSON.parse(credentialsRaw);

    await carregarDados(credentials);

    const client = await wppconnect.create({
      session: 'bot-session',
      browserArgs: [
        '--no-sandbox',
        '--disable-setuid-sandbox',
        '--disable-dev-shm-usage',
        '--disable-accelerated-2d-canvas',
        '--no-first-run',
        '--no-zygote',
        '--single-process',
        '--disable-gpu',
        '--headless=new',
      ],
      headless: true,
      useChrome: true,
      logQR: true,
    });

    // Recarrega dados a cada 5 minutos
    setInterval(async () => {
      try { await carregarDados(credentials); } catch {}
    }, 300000);

    client.onMessage(async (message) => {
      const numero = ((message && message.from) || '').replace(/\D/g, '');
      const texto = normalizarTexto(message && message.body);

      console.log('📩', numero, '=>', texto);

      // 1) Usuário está escolhendo plataforma (responde com número)
      if (aguardandoPlataforma.get(numero)) {
        const pick = parseInt(texto.replace(/[^0-9]/g, ''), 10);
        const plataformas = plataformasDisponiveis();

        if (!Number.isFinite(pick)) {
          await client.sendText(message.from, '❌ Responda com o número da plataforma.');
          return;
        }
        if (pick < 1 || pick > plataformas.length) {
          await client.sendText(message.from, '❌ Opção inválida. Envie o número conforme a lista.');
          return;
        }

        const plataformaEscolhida = plataformas[pick - 1];
        setAguardando(numero, false);
        await enviarDemo(numero, plataformaEscolhida, message.from, client);
        return;
      }

      // 2) Comando EXATO: "mais uma"
      if (texto === 'mais uma') {
        const plataforma = ultimaPlataformaUsada.get(numero);
        if (!plataforma) {
          await client.sendText(message.from, '⚠️ Você ainda não escolheu uma plataforma. Envie "demo" para escolher.');
          return;
        }
        await enviarDemo(numero, plataforma, message.from, client);
        return;
      }

      // 3) Comando EXATO: "demo" → pergunta a plataforma
      if (texto === 'demo') {
        if (!autorizados.includes(numero)) {
          await client.sendText(message.from, '❌ Você não está autorizado a receber uma conta demo.');
          return;
        }
        if (!checarLimite(numero)) {
          await client.sendText(message.from, '⚠️ Você já recebeu suas contas demo hoje.');
          return;
        }
        if (demos.length === 0) {
          await client.sendText(message.from, '❌ Sem demos disponíveis no momento.');
          return;
        }

        const plataformas = plataformasDisponiveis();
        if (plataformas.length === 0) {
          await client.sendText(message.from, '❌ Não há plataformas com demos disponíveis agora.');
          return;
        }

        let lista = 'Qual plataforma você precisa de demo? (Responda com o número)\n';
        plataformas.forEach((p, i) => { lista += `${i + 1} - ${p}\n`; });

        setAguardando(numero, true);
        await client.sendText(message.from, lista);
        return;
      }

      // (Opcional) Mensagem de ajuda quando o texto parecer próximo mas não exato
      if (texto.includes('demo') || texto.includes('mais uma')) {
        await client.sendText(message.from, 'ℹ️ Use os comandos exatos: "demo" ou "mais uma".');
      }
    });
  } catch (e) {
    console.error('❌ Erro no main:', e);
  }
}

main();
