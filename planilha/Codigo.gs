// Reserva de livros do convite
// Para liberar um livro, apague a linha dele

const LIVROS = [
  'Adversária do vilão',
  'Tudo ou nada',
  'Jogos vorazes',
  'Coração de cristal partido',
  'Dungeons e drama',
  'Apostando no amor',
  'Patinando no amor',
  'Não é como nos filmes',
  'Aprendendo a fingir',
  'Aquorea',
  'Lágrima de vidro',
  'O despertar da lua caída',
  'Jogos de herança',
  'Manual de assassinato para boas garotas'
];

// Lista os livros e diz quais já foram escolhidos (nunca devolve os nomes)
function doGet() {
  return responder({ ok: true, livros: listarLivros(lerReservas(abrirAba())) });
}

// Reserva um livro: recebe { livro, nome }
function doPost(e) {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(15000)) return responder({ ok: false, erro: 'ocupado' });
  try {
    const dados = JSON.parse(e.postData.contents);
    const livro = String(dados.livro || '').trim();
    const nome = String(dados.nome || '').trim().slice(0, 60);
    if (!nome || LIVROS.indexOf(livro) === -1) {
      return responder({ ok: false, erro: 'invalido' });
    }

    const aba = abrirAba();
    const reservas = lerReservas(aba);
    const existente = reservas.find(r => r.livro === livro);
    if (existente) {
      // Mesma pessoa tentando de novo (ex.: a internet caiu na resposta): já está reservado
      const mesmaPessoa = existente.nome.toLowerCase() === nome.toLowerCase();
      return responder({
        ok: mesmaPessoa,
        erro: mesmaPessoa ? undefined : 'ja_escolhido',
        livros: listarLivros(reservas)
      });
    }

    const linha = aba.getLastRow() + 1;
    // Formato de texto: impede que um nome começando com "=" vire fórmula
    aba.getRange(linha, 1, 1, 2).setNumberFormat('@').setValues([[livro, nome]]);
    aba.getRange(linha, 3).setValue(new Date());
    SpreadsheetApp.flush();
    reservas.push({ livro: livro, nome: nome });
    return responder({ ok: true, livros: listarLivros(reservas) });
  } catch (erro) {
    console.error(erro);
    return responder({ ok: false, erro: 'falha' });
  } finally {
    trava.releaseLock();
  }
}

function abrirAba() {
  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  let aba = planilha.getSheetByName('Reservas');
  if (!aba) {
    aba = planilha.insertSheet('Reservas');
    aba.appendRow(['Livro', 'Quem vai dar', 'Data']);
  }
  return aba;
}

function lerReservas(aba) {
  const total = aba.getLastRow() - 1;
  if (total < 1) return [];
  return aba.getRange(2, 1, total, 2).getValues()
    .map(l => ({ livro: String(l[0]).trim(), nome: String(l[1]).trim() }))
    .filter(r => r.livro);
}

function listarLivros(reservas) {
  return LIVROS.map(titulo => ({
    titulo: titulo,
    escolhido: reservas.some(r => r.livro === titulo)
  }));
}

function responder(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}
