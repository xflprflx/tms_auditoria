(() => {
  const el = id => document.getElementById(id);
  const estadoCotacao = { importacao: null, arquivos: [] };
  const real = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' });
  const numero = new Intl.NumberFormat('pt-BR', { maximumFractionDigits: 3 });

  function mensagem(texto) {
    el('cotacaoStatus').textContent = texto;
  }

  function campo(tag, texto) {
    const elemento = document.createElement(tag);
    if (texto !== undefined) elemento.textContent = texto;
    return elemento;
  }

  function tabela(rotulos, linhas) {
    const grade = campo('table');
    const cabecalho = grade.createTHead().insertRow();
    for (const rotulo of rotulos) cabecalho.append(campo('th', rotulo));
    const corpo = grade.createTBody();
    for (const linha of linhas) {
      const row = corpo.insertRow();
      for (const valor of linha) row.append(campo('td', valor));
    }
    return grade;
  }

  function modo(importar) {
    el('cotacaoForm').hidden = importar;
    el('cotacaoImportar').hidden = !importar;
    el('cotacaoManual').setAttribute('aria-pressed', String(!importar));
    el('cotacaoArquivo').setAttribute('aria-pressed', String(importar));
    mensagem('');
  }

  function mostrarCotacao() {
    if (!el('telaCotacao').hidden) return;
    if (!el('freteEditor').hidden && !confirm('Sair sem salvar a tabela?')) return;
    el('areaAuditoriaFrete').hidden = true;
    el('telaCotacao').hidden = false;
    for (const id of ['btnAuditoria', 'btnFrete']) el(id).removeAttribute('aria-current');
    el('btnCotacao').setAttribute('aria-current', 'page');
  }

  function hojeLocal() {
    const hoje = new Date();
    const deslocamento = hoje.getTimezoneOffset() * 60000;
    return new Date(hoje.getTime() - deslocamento).toISOString().slice(0, 10);
  }

  function mesclarXML(lista) {
    const colunas = [...new Set(lista.flatMap(item => item.colunas))];
    const registros = [];
    const sugestoes = {};
    for (const item of lista) {
      const posicoes = new Map(item.colunas.map((nome, i) => [nome, i]));
      for (const [id, posicao] of Object.entries(item.sugestoes)) {
        const coluna = colunas.indexOf(item.colunas[posicao]);
        if (!(id in sugestoes)) sugestoes[id] = coluna;
        else if (sugestoes[id] !== coluna) sugestoes[id] = -1;
      }
      for (const registro of item.registros) {
        registros.push({ linha: registros.length + 1, valores: colunas.map(nome => registro.valores[posicoes.get(nome)] ?? '') });
      }
    }
    if (registros.length > 1000) throw Error('Importe até 1.000 entregas por vez.');
    if (colunas.length > 200) throw Error('O conjunto de XMLs tem mais de 200 campos.');
    return { campos: lista[0].campos, colunas, registros, sugestoes };
  }

  async function lerArquivo(arquivo, aba) {
    const params = new URLSearchParams({ nome: arquivo.name });
    if (aba) params.set('aba', aba);
    const resposta = await fetch('/api/cotacao/importar?' + params, {
      method: 'POST',
      headers: { 'X-Requested-With': 'etiquetas' },
      body: arquivo
    });
    const dados = await resposta.json();
    if (!resposta.ok) throw Error((arquivo.webkitRelativePath || arquivo.name) + ': ' + (dados.erro || 'erro de leitura'));
    return dados;
  }

  function bloquearImportacao(bloqueado) {
    for (const id of ['cotacaoUpload', 'cotacaoEscolherPasta', 'cotacaoAba']) {
      el(id).disabled = bloqueado;
    }
  }

  async function lerPastaArrastada(pasta, arquivos) {
    const leitor = pasta.createReader();
    while (true) {
      const entradas = await new Promise((resolver, rejeitar) => leitor.readEntries(resolver, rejeitar));
      if (!entradas.length) return;
      for (const entrada of entradas) {
        if (entrada.isDirectory) {
          await lerPastaArrastada(entrada, arquivos);
        } else if (entrada.isFile && /\.xml$/i.test(entrada.name)) {
          if (arquivos.length >= 1000) throw Error('Importe até 1.000 XMLs por vez.');
          arquivos.push(await new Promise((resolver, rejeitar) => entrada.file(resolver, rejeitar)));
        }
      }
    }
  }

  async function receberArraste(evento) {
    evento.preventDefault();
    el('cotacaoSoltar').classList.remove('is-arrastando');
    if (el('cotacaoUpload').disabled) return;
    const transferencia = evento.dataTransfer;
    const arquivosDiretos = Array.from(transferencia.files);
    const entradas = Array.from(transferencia.items || []).filter(item => item.kind === 'file')
      .map(item => ({
        entrada: (item.getAsEntry || item.webkitGetAsEntry)?.call(item),
        arquivo: item.getAsFile()
      }));
    const temPasta = entradas.some(({entrada}) => entrada?.isDirectory);
    el('cotacaoUpload').value = '';
    el('cotacaoPasta').value = '';
    if (!temPasta) {
      if (!arquivosDiretos.length) {
        mensagem('Arraste arquivos ou use o seletor de pasta.');
        return;
      }
      estadoCotacao.arquivos = arquivosDiretos;
      await importar();
      return;
    }

    estadoCotacao.importacao = null;
    el('cotacaoMapeamento').hidden = true;
    el('cotacaoAbaLinha').hidden = true;
    bloquearImportacao(true);
    mensagem('Procurando XMLs nas pastas…');
    const arquivos = [];
    try {
      for (const {entrada, arquivo} of entradas) {
        if (entrada?.isDirectory) await lerPastaArrastada(entrada, arquivos);
        else if (arquivo) arquivos.push(arquivo);
        if (arquivos.length > 1000) throw Error('Importe até 1.000 XMLs por vez.');
      }
    } catch (erro) {
      mensagem('Falha ao ler a pasta: ' + erro.message);
      return;
    } finally {
      bloquearImportacao(false);
    }
    estadoCotacao.arquivos = arquivos;
    await importar(undefined, true);
  }

  async function importar(aba, daPasta = false) {
    const arquivos = estadoCotacao.arquivos;
    estadoCotacao.importacao = null;
    el('cotacaoMapeamento').hidden = true;
    el('cotacaoAbaLinha').hidden = true;
    if (!arquivos.length) {
      if (daPasta) mensagem('Nenhum XML encontrado na pasta selecionada.');
      return;
    }
    if (arquivos.length > 1000 || (arquivos.length > 1 && arquivos.some(f => !f.name.toLowerCase().endsWith('.xml')))) {
      mensagem('Selecione um XLSX, um CSV, um ZIP com XMLs ou até 1.000 arquivos XML.');
      return;
    }
    mensagem('Lendo os arquivos de entregas…');
    bloquearImportacao(true);
    try {
      let dados;
      if (arquivos.length === 1) dados = await lerArquivo(arquivos[0], aba);
      else {
        const partes = [];
        for (const arquivo of arquivos) partes.push(await lerArquivo(arquivo));
        dados = mesclarXML(partes);
      }
      estadoCotacao.importacao = dados;
      el('cotacaoAbaLinha').hidden = !dados.abas || dados.abas.length < 2;
      el('cotacaoAba').replaceChildren(...(dados.abas || []).map(nome => new Option(nome, nome)));
      if (dados.aba) el('cotacaoAba').value = dados.aba;
      if (dados.aviso) {
        mensagem(dados.aviso);
        return;
      }
      prepararCampos(dados);
      mensagem(numero.format(dados.registros.length) + ' entregas lidas. Confira o mapeamento antes de calcular.');
    } catch (erro) {
      mensagem(erro.message);
    } finally {
      bloquearImportacao(false);
    }
  }

  function prepararCampos(dados) {
    const preview = tabela(dados.colunas, dados.registros.slice(0, 5).map(r => dados.colunas.map((_, i) => r.valores[i] || '')));
    el('cotacaoPreview').replaceChildren(preview);
    const grade = tabela(['Campo da entrega', 'Coluna do arquivo', 'Valor quando faltar'], []);
    for (const schema of dados.campos) {
      const row = grade.tBodies[0].insertRow();
      const label = campo('label', schema.rotulo + (schema.obrigatorio ? ' *' : ''));
      label.htmlFor = 'cotacao-campo-' + schema.id;
      row.insertCell().append(label);
      const select = campo('select');
      select.id = label.htmlFor;
      select.dataset.coluna = schema.id;
      select.append(new Option('Nenhuma', ''), ...dados.colunas.map((nome, i) => new Option((i + 1) + ' · ' + nome, i)));
      select.value = dados.sugestoes[schema.id] >= 0 ? dados.sugestoes[schema.id] : '';
      row.insertCell().append(select);
      const padrao = campo('input');
      padrao.type = 'text';
      padrao.setAttribute('aria-label', 'Valor padrão de ' + schema.rotulo);
      padrao.dataset.padrao = schema.id;
      row.insertCell().append(padrao);
    }
    el('cotacaoCampos').replaceChildren(grade);
    el('cotacaoMapeamento').hidden = false;
  }

  async function calcular(dados, botao) {
    botao.disabled = true;
    el('cotacaoResultados').replaceChildren();
    mensagem('Calculando as tabelas aplicáveis…');
    try {
      const resultado = await api('/api/cotacao/calcular', dados);
      renderizar(resultado);
      const atendidas = resultado.entregas.filter(e => e.cotacoes?.length).length;
      mensagem(atendidas + ' de ' + resultado.entregas.length + ' entregas com cotação · ' +
        resultado.transportadoras_cadastradas + ' transportadoras com tabelas cadastradas.');
    } catch (erro) {
      mensagem(erro.message);
    } finally {
      botao.disabled = false;
    }
  }

  function renderizar({ entregas }) {
    const area = el('cotacaoResultados');
    const porTransportadora = new Map();
    const linhas = entregas.map(e => {
      for (const cotacao of e.cotacoes || []) {
        const chave = cotacao.transportadora.toLowerCase();
        const soma = porTransportadora.get(chave) || { nome: cotacao.transportadora, n: 0, centavos: 0 };
        soma.n++;
        soma.centavos += Math.round(cotacao.total * 100);
        porTransportadora.set(chave, soma);
      }
      const melhor = e.cotacoes?.[0];
      return [
        e.referencia, e.entrega ? e.entrega.uf_ini + ' → ' + e.entrega.uf_fim : '—',
        melhor?.transportadora || '—', melhor ? real.format(melhor.total) : '—',
        e.erro || (melhor ? e.cotacoes.length + ' opção(ões)' : 'Sem tabela ou tarifa aplicável')
      ];
    });
    area.append(campo('h3', 'Resultado por entrega'), tabela(['Entrega', 'Rota', 'Menor cotação', 'Frete total', 'Situação'], linhas));
    if (entregas.length > 1 && porTransportadora.size) {
      const consolidado = [...porTransportadora.values()].sort((a, b) => b.n - a.n || a.centavos - b.centavos);
      area.append(campo('h3', 'Cobertura e total por transportadora'),
        tabela(['Transportadora', 'Entregas atendidas', 'Total das entregas atendidas'],
          consolidado.map(c => [c.nome, c.n + ' / ' + entregas.length, real.format(c.centavos / 100)])));
    }
    for (const entrega of entregas) {
      if (!entrega.cotacoes?.length) continue;
      const detalhes = campo('details');
      detalhes.className = 'painel';
      detalhes.append(campo('summary', 'Todas as cotações · ' + entrega.referencia));
      detalhes.addEventListener('toggle', () => {
        if (!detalhes.open || detalhes.children.length > 1) return;
        detalhes.append(tabela(['Transportadora', 'Tabela', 'Peso taxado (kg)', 'Sem ICMS', 'ICMS calculado', 'Total'],
          entrega.cotacoes.map(c => [c.transportadora, c.tabela, numero.format(c.peso_taxado),
            real.format(c.soma), real.format(c.icms), real.format(c.total)])));
        for (const c of entrega.cotacoes) {
          const memoria = campo('details');
          memoria.append(campo('summary', 'Memória de cálculo · ' + c.transportadora));
          memoria.append(tabela(['Taxa', 'Memória', 'Valor'],
            c.itens.filter(i => i.ativa).map(i => [i.nome, i.memoria, real.format(i.valor)])));
          for (const aviso of c.avisos || []) memoria.append(campo('p', aviso));
          detalhes.append(memoria);
        }
      });
      detalhes.open = entregas.length === 1;
      area.append(detalhes);
    }
  }

  el('btnCotacao').onclick = mostrarCotacao;
  el('cotacaoManual').onclick = () => modo(false);
  el('cotacaoArquivo').onclick = () => modo(true);
  el('cotacaoData').value = hojeLocal();
  el('cotacaoForm').onsubmit = evento => {
    evento.preventDefault();
    const entrega = Object.fromEntries(new FormData(evento.currentTarget));
    calcular({ entregas: [entrega] }, el('cotacaoCalcularManual'));
  };
  el('cotacaoUpload').onchange = evento => {
    el('cotacaoPasta').value = '';
    estadoCotacao.arquivos = [...evento.currentTarget.files];
    importar();
  };
  const seletorPasta = el('cotacaoPasta');
  const botaoPasta = el('cotacaoEscolherPasta');
  botaoPasta.hidden = !('webkitdirectory' in seletorPasta);
  botaoPasta.onclick = () => {
    seletorPasta.value = '';
    seletorPasta.click();
  };
  seletorPasta.onchange = () => {
    el('cotacaoUpload').value = '';
    estadoCotacao.arquivos = Array.from(seletorPasta.files).filter(arquivo => /\.xml$/i.test(arquivo.name));
    importar(undefined, true);
  };
  const areaSoltar = el('cotacaoSoltar');
  areaSoltar.ondragover = evento => {
    evento.preventDefault();
    evento.dataTransfer.dropEffect = el('cotacaoUpload').disabled ? 'none' : 'copy';
    areaSoltar.classList.toggle('is-arrastando', !el('cotacaoUpload').disabled);
  };
  areaSoltar.ondragleave = evento => {
    if (!areaSoltar.contains(evento.relatedTarget)) areaSoltar.classList.remove('is-arrastando');
  };
  areaSoltar.ondrop = receberArraste;
  el('cotacaoAba').onchange = evento => importar(evento.currentTarget.value);
  el('cotacaoCalcularArquivo').onclick = () => {
    const dados = estadoCotacao.importacao;
    if (!dados) return;
    const mapa = {}, padroes = {};
    for (const select of el('cotacaoCampos').querySelectorAll('[data-coluna]')) {
      if (select.value !== '') mapa[select.dataset.coluna] = Number(select.value);
    }
    for (const input of el('cotacaoCampos').querySelectorAll('[data-padrao]')) {
      if (input.value.trim()) padroes[input.dataset.padrao] = input.value.trim();
    }
    calcular({ mapa, padroes, registros: dados.registros }, el('cotacaoCalcularArquivo'));
  };
})();
