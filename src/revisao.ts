import { lerFormas } from "./formas";
import type { IdiomaCompleto } from "./idioma";
import { chave, type Aba, type Planilha } from "./model";
import { indiceParaColuna } from "./xlsx";

/** Revisão: estatísticas da pasta, verificação de acessibilidade, ortografia e sinônimos. Só contas; as janelas ficam em ferramentasRevisao. */

const deChave = (k: string): [number, number] => {
  const i = k.indexOf(",");
  return [+k.slice(0, i), +k.slice(i + 1)];
};

// ------------------------------------------------------------------ estatísticas

export interface Estatisticas {
  fim: string;
  celulas: number;
  formulas: number;
  tabelas: number;
  dinamicas: number;
  graficos: number;
  imagens: number;
  formas: number;
  comentarios: number;
}

export function estatisticasDaAba(a: Aba, tema: string[] = []): Estatisticas {
  let celulas = 0;
  let formulas = 0;
  let l2 = -1;
  let c2 = -1;
  for (const [k, cel] of a.celulas) {
    if (cel.formula === undefined && (cel.valor === null || cel.valor === "") && !cel.imagem) continue;
    const [l, c] = deChave(k);
    celulas++;
    if (cel.formula !== undefined) formulas++;
    if (l > l2) l2 = l;
    if (c > c2) c2 = c;
  }
  return {
    fim: l2 < 0 ? "A1" : `${indiceParaColuna(c2)}${l2 + 1}`,
    celulas, formulas,
    tabelas: a.tabelas?.length ?? 0,
    dinamicas: a.dinamica ? 1 : 0,
    graficos: a.graficos?.length ?? 0,
    imagens: a.imagens?.length ?? 0,
    formas: lerFormas(a.preservado?.formas ?? [], tema).filter((f) => !f.noGrupo).length,
    comentarios: a.comentarios?.size ?? 0,
  };
}

// ------------------------------------------------------------------ acessibilidade

export interface ProblemaDeAcesso {
  nivel: "erro" | "aviso";
  /** O título do grupo, igual para todos do mesmo tipo. */
  tipo: string;
  aba: Aba;
  l: number;
  c: number;
  onde: string;
  /** Imagem, gráfico ou forma a que falta o texto alternativo. */
  objeto?: { tipo: "imagem" | "grafico" | "forma"; indice: number };
}

const luz = (hex: string): number => {
  const n = parseInt(hex.slice(1, 7), 16);
  const f = (v: number): number => {
    const x = v / 255;
    return x <= 0.04045 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * f((n >> 16) & 255) + 0.7152 * f((n >> 8) & 255) + 0.0722 * f(n & 255);
};
/** Contraste entre duas cores (WCAG): de 1 a 21. */
export function contraste(a: string, b: string): number {
  const [x, y] = [luz(a), luz(b)];
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
}

/** O que atrapalha quem usa leitor de tela ou enxerga pouco. No máximo 50 de cada tipo por aba. */
export function verificarAcessibilidade(p: Planilha): ProblemaDeAcesso[] {
  const saida: ProblemaDeAcesso[] = [];
  const cores = /^#[0-9a-f]{6}/i;
  for (const aba of p.abas) {
    if (aba.oculta) continue;
    const conta = new Map<string, number>();
    const poe = (nivel: "erro" | "aviso", tipo: string, l: number, c: number, onde?: string, objeto?: ProblemaDeAcesso["objeto"]): void => {
      const n = (conta.get(tipo) ?? 0) + 1;
      conta.set(tipo, n);
      if (n <= 50) saida.push({ nivel, tipo, aba, l, c, onde: onde ?? `${indiceParaColuna(c)}${l + 1}`, ...(objeto ? { objeto } : {}) });
    };
    (aba.imagens ?? []).forEach((g, indice) => !g.oculto && !g.alt?.trim() && poe("erro", "Falta o texto alternativo", g.l, g.c, g.nome ?? "Imagem", { tipo: "imagem", indice }));
    (aba.graficos ?? []).forEach((g, indice) => !g.oculto && !g.alt?.trim() && !g.titulo?.trim() && poe("erro", "Falta o texto alternativo", g.l, g.c, g.nome ?? "Gráfico", { tipo: "grafico", indice }));
    // forma com texto já é lida pelo próprio texto; linhas e enfeites também contam no Excel
    const formas = lerFormas(aba.preservado?.formas ?? [], p.tema ?? []);
    for (const f of formas) {
      if (f.noGrupo || f.oculto || f.alt?.trim() || f.paragrafos.some((x) => x.texto.trim())) continue;
      poe("erro", "Falta o texto alternativo", f.de.l, f.de.c, f.nome ?? "Forma", { tipo: "forma", indice: f.indice });
    }
    for (const t of aba.tabelas ?? []) if (!t.cabecalho) poe("erro", "Tabela sem linha de cabeçalho", t.intervalo.l1, t.intervalo.c1, t.nome);
    if (p.abas.length > 1 && /^(planilha|sheet|hoja|plan)\s*\d+$/i.test(aba.nome) && aba.celulas.size) poe("aviso", "Aba com nome padrão", 0, 0, aba.nome);
    for (const m of aba.mesclagens) poe("aviso", "Células mescladas", m.l1, m.c1, `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`);
    const fraco = new Map<number, boolean>();
    for (const [k, cel] of aba.celulas) {
      if (!cel.texto) continue;
      let ruim = fraco.get(cel.estilo);
      if (ruim === undefined) {
        const e = p.estilos[cel.estilo];
        const fundo = e?.fundo && cores.test(e.fundo) ? e.fundo : "#FFFFFF";
        const cor = e?.corAutomatica ? "#000000" : (e?.cor ?? "#000000");
        const grande = !!e && (e.tamanho >= 18 || (e.negrito && e.tamanho >= 14));
        ruim = cores.test(cor) && contraste(cor, fundo) < (grande ? 3 : 4.5);
        fraco.set(cel.estilo, ruim);
      }
      if (!ruim) continue;
      const [l, c] = deChave(k);
      if (!aba.ocultaLinhas.has(l) && !aba.ocultaColunas.has(c)) poe("aviso", "Texto difícil de ler (pouco contraste)", l, c);
    }
  }
  return saida;
}

// ------------------------------------------------------------------ ortografia

/** Erros comuns, "errado:certo". Só palavras que não existem com a grafia da esquerda. */
const ERROS: Record<IdiomaCompleto, string> = {
  "pt-BR": `nao:não voce:você voces:vocês tambem:também ja:já ate:até alem:além atraves:através porem:porém ninguem:ninguém alguem:alguém
    numero:número numeros:números preco:preço precos:preços descricao:descrição quantitade:quantidade cliete:cliente endereco:endereço
    codigo:código codigos:códigos orcamento:orçamento relatorio:relatório relatorios:relatórios funcionario:funcionário funcionarios:funcionários
    salario:salário salarios:salários servico:serviço servicos:serviços comissao:comissão producao:produção informacao:informação informacoes:informações
    situacao:situação operacao:operação operacoes:operações transacao:transação transacoes:transações alteracao:alteração alteracoes:alterações
    observacao:observação observacoes:observações acao:ação acoes:ações opcao:opção opcoes:opções conclusao:conclusão versao:versão previsao:previsão
    credito:crédito debito:débito saida:saída saidas:saídas periodo:período horario:horário calendario:calendário usuario:usuário usuarios:usuários
    diario:diário necessario:necessário unico:único unica:única proximo:próximo proxima:próxima minimo:mínimo maximo:máximo
    basico:básico publico:público tecnico:técnico analise:análise analises:análises graficos:gráficos pagina:página paginas:páginas
    titulo:título titulos:títulos conteudo:conteúdo inicio:início familia:família historico:histórico responsavel:responsável disponivel:disponível possivel:possível
    impossivel:impossível nivel:nível agencia:agência experiencia:experiência referencia:referência urgencia:urgência frequencia:frequência
     terca:terça sabado:sábado joao:joão excessão:exceção exessão:exceção excecao:exceção concerteza:com|certeza derrepente:de|repente apartir:a|partir porisso:por|isso
     beneficiente:beneficente cabelereiro:cabeleireiro mecher:mexer enxer:encher previlégio:privilégio previlegio:privilégio disperça:dispersa
    ancioso:ansioso ansiozo:ansioso analizar:analisar pesquizar:pesquisar pesquiza:pesquisa paralizar:paralisar paralizado:paralisado atrazo:atraso atrazado:atrasado atraz:atrás 
    expontâneo:espontâneo expontaneo:espontâneo extrategia:estratégia estrategia:estratégia extranho:estranho exitar:hesitar ezemplo:exemplo exenplo:exemplo
    encima:em|cima embaicho:embaixo menas:menos seje:seja esteje:esteja poblema:problema probrema:problema pobrema:problema suceço:sucesso 
    recisão:rescisão recisao:rescisão reinvindicar:reivindicar reinvindicação:reivindicação idéia:ideia idéias:ideias vôo:voo vôos:voos freqüência:frequência freqüente:frequente
    lingüiça:linguiça conseqüência:consequência tranqüilo:tranquilo assembléia:assembleia européia:europeia microondas:micro-ondas ítem:item ítens:itens itém:item
    recebimeto:recebimento pagameto:pagamento pagamneto:pagamento recebimneto:recebimento vendass:vendas prodto:produto produdo:produto forneçedor:fornecedor`,
  en: `teh:the recieve:receive recieved:received reciept:receipt recieving:receiving seperate:separate seperated:separated seperately:separately definately:definitely definatly:definitely
    occured:occurred occuring:occurring occurence:occurrence occurance:occurrence accomodate:accommodate accomodation:accommodation acommodate:accommodate adress:address adresses:addresses
    calender:calendar catagory:category categorys:categories commitee:committee comittee:committee concious:conscious embarass:embarrass enviroment:environment existance:existence
    foriegn:foreign goverment:government grammer:grammar garantee:guarantee gaurantee:guarantee guarentee:guarantee immediatly:immediately independant:independent
    knowlege:knowledge liason:liaison maintainance:maintenance maintenence:maintenance managment:management millenium:millennium neccessary:necessary necesary:necessary neccesary:necessary
    noticable:noticeable ocasion:occasion ocassion:occasion occassion:occasion paralel:parallel parrallel:parallel percieve:perceive persistant:persistent posession:possession
    prefered:preferred priviledge:privilege privelege:privilege probaly:probably publically:publicly quantaty:quantity quanity:quantity questionaire:questionnaire
    realy:really recomend:recommend reccomend:recommend refered:referred referance:reference relevent:relevant responsability:responsibility responsable:responsible scedule:schedule shedule:schedule
    succesful:successful successfull:successful sucessful:successful suprise:surprise tommorow:tomorrow tommorrow:tomorrow tomorow:tomorrow transfered:transferred truely:truly untill:until
    usefull:useful wierd:weird writting:writing wich:which whith:with thier:their ammount:amount ammounts:amounts anual:annual aquire:acquire assesment:assessment availible:available avaliable:available
    begining:beginning beleive:believe buisness:business bussiness:business busness:business custumer:customer delievery:delivery delivary:delivery discription:description
    employe:employee equiptment:equipment expences:expenses expence:expense febuary:february wendesday:wednesday wensday:wednesday inventry:inventory invoce:invoice invioce:invoice
    paymet:payment payement:payment pruchase:purchase purchace:purchase quarterley:quarterly reccord:record revenu:revenue salery:salary statment:statement suplier:supplier totle:total warrenty:warranty alot:a|lot`,
  es: `numero:número numeros:números codigo:código codigos:códigos direccion:dirección descripcion:descripción informacion:información operacion:operación 
    situacion:situación produccion:producción accion:acción opcion:opción version:versión prevision:previsión comision:comisión observacion:observación transaccion:transacción
    credito:crédito debito:débito telefono:teléfono pagina:página paginas:páginas titulo:título titulos:títulos grafico:gráfico graficos:gráficos analisis:análisis
    ultimo:último ultima:última proximo:próximo proxima:próxima minimo:mínimo maximo:máximo basico:básico publico:público tecnico:técnico unico:único
    categoria:categoría garantia:garantía compañia:compañía economia:economía dia:día dias:días miercoles:miércoles sabado:sábado tambien:también despues:después ademas:además
    segun:según aqui:aquí alli:allí asi:así ningun:ningún algun:algún jamas:jamás adios:adiós articulos:artículos 
    vehiculo:vehículo periodico:periódico disponble:disponible haiga:haya nadien:nadie enserio:en|serio aveces:a|veces atravez:a|través
    osea:o|sea travez:través nesecario:necesario nescesario:necesario desicion:decisión decicion:decisión decision:decisión ocacion:ocasión ocasion:ocasión
    vizita:visita recivir:recibir recivo:recibo resivo:recibo embio:envío hize:hice quizo:quiso cituacion:situación presio:precio serbicio:servicio servisio:servicio
       area:área areas:áreas linea:línea lineas:líneas pais:país paises:países logistica:logística`,
};

const TABELAS = new Map<IdiomaCompleto, Map<string, string>>();
function errosComuns(i: IdiomaCompleto): Map<string, string> {
  let m = TABELAS.get(i);
  if (!m) {
    m = new Map();
    // entradas em que os dois lados são iguais não contam; "|" vale um espaço
    for (const par of ERROS[i].split(/\s+/)) {
      const [de, para] = par.split(":");
      if (de && para && de !== para) m.set(de, para.replace(/\|/g, " "));
    }
    TABELAS.set(i, m);
  }
  return m;
}

export interface Achado {
  de: number;
  ate: number;
  palavra: string;
  sugestoes: string[];
  motivo: "Erro comum" | "Palavra repetida" | "Fora do dicionário";
}

const PALAVRA = /[\p{L}\p{M}]+(?:['’-][\p{L}\p{M}]+)*/gu;
/** Palavras que se repetem de propósito. */
const REPETE = /^(blá|bla|muito|very|muy|that|had|nos|se|sim|yes|no|não)$/i;

const comoEra = (certo: string, palavra: string): string =>
  palavra.length > 1 && palavra === palavra.toUpperCase() ? certo.toUpperCase() : palavra[0] !== palavra[0]!.toLowerCase() ? certo[0]!.toUpperCase() + certo.slice(1) : certo;

/** O que parece errado num texto. `dicionario`: palavras (em minúsculas) que o sistema disse estarem erradas, com sugestões. */
export function verificarTexto(texto: string, idioma: IdiomaCompleto, dicionario?: Map<string, string[]>, ignorar?: ReadonlySet<string>): Achado[] {
  const erros = errosComuns(idioma);
  const saida: Achado[] = [];
  let antes: { palavra: string; fim: number } | null = null;
  // endereços, e-mails e códigos (letra com número) não são palavras
  const pular = [...texto.matchAll(/\S*(?:@|:\/\/|www\.|[\\_#])\S*|\S*\d\S*/g)].map((m) => [m.index!, m.index! + m[0].length] as const);
  for (const m of texto.matchAll(PALAVRA)) {
    const palavra = m[0];
    const de = m.index!;
    const ate = de + palavra.length;
    const min = palavra.toLowerCase();
    const anterior: { palavra: string; fim: number } | null = antes;
    antes = { palavra: min, fim: ate };
    if (pular.some(([a, b]) => de >= a && ate <= b) || ignorar?.has(min)) continue;
    const certo = erros.get(min);
    if (certo) saida.push({ de, ate, palavra, sugestoes: [comoEra(certo, palavra)], motivo: "Erro comum" });
    else if (dicionario?.has(min)) saida.push({ de, ate, palavra, sugestoes: dicionario.get(min)!.map((x) => comoEra(x, palavra)), motivo: "Fora do dicionário" });
    else if (anterior?.palavra === min && min.length > 1 && /^\s+$/.test(texto.slice(anterior.fim, de)) && !REPETE.test(min)) saida.push({ de: anterior.fim, ate, palavra: `${palavra} ${palavra}`, sugestoes: [""], motivo: "Palavra repetida" });
  }
  return saida;
}

export const corrigirTexto = (texto: string, a: Pick<Achado, "de" | "ate">, novo: string): string => texto.slice(0, a.de) + novo + texto.slice(a.ate);

/** As células com texto digitado (fórmulas e números não), na ordem de leitura. */
export function celulasDeTexto(aba: Aba, limite = 20_000): Array<{ l: number; c: number; texto: string }> {
  const saida: Array<{ l: number; c: number; texto: string }> = [];
  for (const [k, cel] of aba.celulas) {
    if (cel.formula !== undefined || typeof cel.valor !== "string" || cel.erro || !/\p{L}{2}/u.test(cel.valor)) continue;
    const [l, c] = deChave(k);
    saida.push({ l, c, texto: cel.valor });
  }
  saida.sort((a, b) => a.l - b.l || a.c - b.c);
  return saida.slice(0, limite);
}

/** As palavras diferentes de um conjunto de textos, em minúsculas (o que se manda para um dicionário de fora). */
export function palavrasDe(textos: Iterable<string>): string[] {
  const s = new Set<string>();
  for (const t of textos) for (const m of t.matchAll(PALAVRA)) if (m[0].length > 1) s.add(m[0].toLowerCase());
  return [...s];
}

// ------------------------------------------------------------------ sinônimos

/** Grupos de palavras parecidas, para planilhas do dia a dia. */
const SINONIMOS: Record<IdiomaCompleto, string> = {
  "pt-BR": `total,soma,montante,somatório;valor,preço,quantia,importância;preço,custo,valor,tarifa;custo,gasto,despesa,dispêndio;despesa,gasto,custo,saída;receita,faturamento,entrada,ganho;lucro,ganho,rendimento,resultado;prejuízo,perda,déficit
    cliente,comprador,consumidor,freguês;fornecedor,abastecedor,distribuidor,vendedor;vendedor,representante,comerciante,atendente;funcionário,colaborador,empregado,trabalhador;chefe,gerente,líder,gestor,diretor;equipe,time,grupo,pessoal;empresa,companhia,firma,organização,negócio
    produto,item,mercadoria,artigo;estoque,depósito,inventário,armazém;pedido,encomenda,ordem,solicitação;compra,aquisição;venda,comercialização,negociação;entrega,envio,remessa,despacho;pagamento,quitação,liquidação,acerto;dívida,débito,pendência;crédito,saldo,haver;desconto,abatimento,redução
    aumento,crescimento,alta,elevação,acréscimo;redução,queda,diminuição,baixa,corte;média,padrão;meta,objetivo,alvo,propósito;resultado,desfecho,efeito,produto;prazo,limite,vencimento;data,dia;início,começo,abertura,partida;fim,término,final,conclusão,encerramento
    grande,amplo,enorme,vasto;pequeno,reduzido,mínimo,menor;importante,relevante,essencial,fundamental,significativo;urgente,imediato,prioritário;rápido,veloz,ágil,ligeiro;lento,vagaroso,demorado;bom,ótimo,excelente,adequado;ruim,péssimo,inadequado,mau;novo,recente,inédito,atual;antigo,velho,anterior,ultrapassado;fácil,simples,descomplicado;difícil,complicado,complexo,árduo
    fazer,realizar,executar,efetuar;mostrar,exibir,apresentar,expor;aumentar,ampliar,elevar,crescer;reduzir,diminuir,baixar,cortar;verificar,conferir,checar,examinar;analisar,avaliar,estudar,examinar;enviar,mandar,remeter,encaminhar;receber,obter,ganhar,acolher;pagar,quitar,saldar,liquidar;comprar,adquirir;vender,comercializar,negociar;aprovar,autorizar,aceitar,validar;cancelar,anular,suspender,revogar;criar,elaborar,produzir,desenvolver;melhorar,aprimorar,aperfeiçoar
    problema,questão,dificuldade,obstáculo;solução,resposta,saída,resolução;tarefa,atividade,trabalho,incumbência;projeto,plano,programa,iniciativa;relatório,informe,parecer,balanço;reunião,encontro,assembleia;observação,nota,comentário,apontamento;situação,estado,condição,status;categoria,classe,tipo,grupo;região,área,zona,território;pendente,aberto,aguardando;concluído,finalizado,encerrado,pronto;atrasado,vencido,tardio`,
  en: `total,sum,amount,aggregate;value,price,worth,amount;price,cost,rate,charge;cost,expense,outlay,price;expense,cost,spending,outlay;revenue,income,sales,earnings,turnover;profit,gain,earnings,margin;loss,deficit,shortfall
    customer,client,buyer,consumer;supplier,vendor,provider,seller;employee,worker,staff member,associate;manager,supervisor,leader,director,head;team,group,crew,staff;company,firm,business,organization,enterprise
    product,item,good,article;stock,inventory,supply;order,request,purchase;purchase,acquisition,buy;sale,transaction,deal;delivery,shipment,dispatch;payment,settlement,remittance;debt,liability,obligation;discount,reduction,rebate
    increase,growth,rise,gain;decrease,decline,drop,reduction,fall;average,mean,norm;goal,target,objective,aim;result,outcome,effect,consequence;deadline,due date,limit;start,beginning,opening,launch;end,finish,close,conclusion
    big,large,huge,substantial;small,little,minor,tiny;important,significant,essential,key,crucial;urgent,pressing,immediate,critical;fast,quick,rapid,swift;slow,gradual,unhurried;good,excellent,great,suitable;bad,poor,inadequate,unsatisfactory;new,recent,fresh,current;old,former,previous,outdated;easy,simple,straightforward,effortless;difficult,hard,complex,challenging
    make,create,build,produce;show,display,present,exhibit;increase,raise,grow,expand;reduce,decrease,cut,lower;check,verify,examine,review;analyze,evaluate,study,assess;send,dispatch,forward,ship;receive,get,obtain,accept;pay,settle,remit;buy,purchase,acquire;sell,market,trade;approve,authorize,accept,endorse;cancel,void,revoke,annul;improve,enhance,refine,upgrade
    problem,issue,difficulty,obstacle;solution,answer,resolution,fix;task,job,assignment,activity;project,plan,program,initiative;report,summary,statement,account;meeting,gathering,conference;note,comment,remark,observation;status,state,condition,situation;category,class,type,group;region,area,zone,territory;pending,open,outstanding,awaiting;done,complete,finished,closed;late,overdue,delayed`,
  es: `total,suma,monto,importe;valor,precio,importe,cuantía;precio,costo,tarifa,valor;costo,gasto,coste,desembolso;gasto,costo,egreso,desembolso;ingreso,facturación,entrada,ganancia;beneficio,ganancia,utilidad,rendimiento;pérdida,déficit,quebranto
    cliente,comprador,consumidor;proveedor,abastecedor,distribuidor;vendedor,comerciante,representante;empleado,trabajador,colaborador;jefe,gerente,líder,director;equipo,grupo,personal;empresa,compañía,firma,organización,negocio
    producto,artículo,mercancía,ítem;inventario,existencias,almacén;pedido,orden,encargo,solicitud;compra,adquisición;venta,comercialización,negociación;entrega,envío,despacho,remesa;pago,abono,liquidación;deuda,débito,obligación;descuento,rebaja,reducción
    aumento,crecimiento,alza,incremento,subida;reducción,caída,disminución,baja,recorte;promedio,media;meta,objetivo,propósito;resultado,efecto,desenlace;plazo,límite,vencimiento;inicio,comienzo,apertura,principio;fin,final,término,conclusión,cierre
    grande,amplio,enorme,vasto;pequeño,reducido,menor,mínimo;importante,relevante,esencial,fundamental;urgente,inmediato,prioritario;rápido,veloz,ágil;lento,pausado,tardo;bueno,excelente,óptimo,adecuado;malo,pésimo,deficiente,inadecuado;nuevo,reciente,actual;antiguo,viejo,anterior;fácil,sencillo,simple;difícil,complicado,complejo,arduo
    hacer,realizar,ejecutar,efectuar;mostrar,exhibir,presentar,enseñar;aumentar,ampliar,elevar,incrementar;reducir,disminuir,bajar,recortar;verificar,comprobar,revisar,examinar;analizar,evaluar,estudiar;enviar,mandar,remitir,despachar;recibir,obtener,aceptar;pagar,abonar,saldar,liquidar;comprar,adquirir;vender,comercializar;aprobar,autorizar,aceptar,validar;cancelar,anular,suspender,revocar;crear,elaborar,producir,desarrollar;mejorar,perfeccionar,optimizar
    problema,dificultad,obstáculo,inconveniente;solución,respuesta,resolución;tarea,actividad,trabajo,labor;proyecto,plan,programa,iniciativa;informe,reporte,balance;reunión,encuentro,junta;nota,comentario,observación,apunte;situación,estado,condición;categoría,clase,tipo,grupo;región,área,zona,territorio;pendiente,abierto,en espera;terminado,finalizado,concluido,listo;atrasado,vencido,tardío`,
};

/** Palavras parecidas (cada grupo é um sentido). Vazio se a palavra não está na lista. */
export function sinonimosDe(palavra: string, idioma: IdiomaCompleto): string[][] {
  const p = palavra.trim().toLowerCase();
  if (!p) return [];
  const achados = SINONIMOS[idioma].split(/[;\n]/).map((g) => g.trim().split(",")).filter((g) => g.includes(p)).map((g) => g.filter((x) => x !== p));
  const vistos = new Set<string>();
  return achados.map((g) => g.filter((x) => !vistos.has(x) && !!vistos.add(x)).map((x) => comoEra(x, palavra.trim()))).filter((g) => g.length);
}

// ------------------------------------------------------------------ comentários

/** Todas as notas e conversas, na ordem das abas e da leitura. */
export function comentariosDaPasta(p: Planilha): Array<{ aba: Aba; l: number; c: number; k: string }> {
  return p.abas.flatMap((aba) => (aba.oculta ? [] : [...(aba.comentarios?.keys() ?? [])].map((k) => {
    const [l, c] = deChave(k);
    return { aba, l, c, k: chave(l, c) };
  }).sort((a, b) => a.l - b.l || a.c - b.c)));
}
