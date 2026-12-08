// Teste de regras do gerador de escala (lógica extraída do app/index.html)
const fs = require("fs");
const html = fs.readFileSync(__dirname + "/../app/index.html", "utf8");
const m = html.match(/<script>([\s\S]*)<\/script>/);
let code = m[1];

// stubs mínimos de DOM/localStorage
const stubEl = () => ({ value:"", innerHTML:"", style:{}, classList:{toggle(){}}, addEventListener(){}, add(){} });
global.document = {
  getElementById: stubEl,
  createElement: () => ({ click(){}, set href(v){}, set download(v){} })
};
global.localStorage = { getItem:()=>null, setItem(){}, };
global.alert = ()=>{};
global.URL = { createObjectURL: ()=>"" };
global.Option = class Option { constructor(l,v){ this.label=l; this.value=v; } };

eval(code + `
global.__T = {
  gerarEscala,
  get escala(){ return escala; },
  FUNCIONARIOS, HORAS_DIA, calcularAlertas,
  get alerts(){ return alerts; },
  get overrides(){ return overrides; },
  set overrides(v){ overrides = v; }
};`);

const { gerarEscala: gerar, FUNCIONARIOS: FUNCS, HORAS_DIA: HORA_DIA } = global.__T; const calcularAlertas2 = () => { calcularAlertas(); };
let falhas = 0;
const check = (cond, msg) => { if(!cond){ falhas++; console.log("FALHOU:", msg); } };

for (const [a, mmes] of [[2025,1],[2025,2],[2025,7],[2025,11],[2026,3]]) {
  global.__T.overrides = {};
  gerar(a, mmes, 1);
  const escala = global.__T.escala;
  check(escala.length === FUNCS.length * new Date(a, mmes, 0).getDate(), `${a}-${mmes}: total de registros`);

  // 1) dois domingos de folga por funcionário
  const domFolga = {};
  escala.forEach(r => { if (r.domingoFolga === "Sim") domFolga[r.nome] = (domFolga[r.nome]||0)+1; });
  FUNCS.forEach(f => check(domFolga[f.nome] === 2, `${a}-${mmes}: ${f.nome} tem ${domFolga[f.nome]||0} domingos de folga (esperado 2)`));

  // 2) 5x2 e 42h: por semana seg-dom com os 7 dias no mês, cada funcionário tem exatamente 2 folgas e 42h
  const semanas = {};
  escala.forEach(r => {
    const d = new Date(r.data + "T00:00");
    const alvo = new Date(d); alvo.setDate(d.getDate() - ((d.getDay()+6)%7));
    const k = alvo.toISOString().slice(0,10);
    semanas[k] = semanas[k] || {};
    semanas[k][r.nome] = semanas[k][r.nome] || {folga:0, trab:0, dias:0};
    semanas[k][r.nome].dias++;
    if (r.situacao === "Folga") semanas[k][r.nome].folga++;
    if (r.situacao === "Trabalhando") semanas[k][r.nome].trab++;
  });
  Object.entries(semanas).forEach(([s, funcs]) => {
    Object.entries(funcs).forEach(([n, v]) => {
      if (v.dias === 7) {
        check(v.folga === 2, `${a}-${mmes}: semana ${s} — ${n} tem ${v.folga} folgas (esperado 2)`);
        check(Math.abs(v.trab * HORA_DIA - 42) < 0.01, `${a}-${mmes}: semana ${s} — ${n} com ${((v.trab*HORA_DIA)).toFixed(1)}h (esperado 42h)`);
      }
    });
  });

  // 3) nunca todos do mesmo setor de folga no mesmo dia (setores com >=3 pessoas)
  const offDiaSetor = {};
  escala.forEach(r => {
    if (r.situacao === "Folga") offDiaSetor[r.data+"|"+r.setor] = (offDiaSetor[r.data+"|"+r.setor]||0)+1;
  });
  const nSetor = {};
  FUNCS.forEach(f => nSetor[f.setor] = (nSetor[f.setor]||0)+1);
  Object.entries(offDiaSetor).forEach(([k, v]) => {
    const setor = k.split("|")[1];
    if (nSetor[setor] >= 3) check(v < nSetor[setor], `${a}-${mmes}: ${k} — todos de folga`);
  });

  // 4) cobertura mínima: alertas apenas onde matematicamente inevitável (setores de 1-2 pessoas)
  calcularAlertas();
  const setoresCriticos = new Set(["CPD","Motorista","Hortifrúti","Prevenção de Perdas"]);
  global.__T.alerts.forEach(al => check(setoresCriticos.has(al.setor), `${a}-${mmes}: alerta inesperado em ${al.setor} (${al.data})`));

  // 5) sem 7+ dias consecutivos de trabalho
  const porFunc = {};
  escala.forEach(r => { (porFunc[r.nome] = porFunc[r.nome] || []).push(r); });
  Object.values(porFunc).forEach(rs => {
    rs.sort((x,y) => x.data.localeCompare(y.data));
    let seq = 0, maxSeq = 0;
    rs.forEach(r => {
      if (r.situacao === "Trabalhando") { seq++; maxSeq = Math.max(maxSeq, seq); }
      else seq = 0;
    });
    check(maxSeq <= 6, `${a}-${mmes}: ${rs[0].nome} com sequência de ${maxSeq} dias trabalhados`);
  });

  console.log(`OK ${a}-${mmes}: ${escala.length} registros, ${global.__T.alerts.length} alertas de cobertura`);
}

console.log(falhas === 0 ? "\n✅ TODOS OS TESTES PASSARAM" : `\n❌ ${falhas} verificações falharam`);
process.exit(falhas ? 1 : 0);
