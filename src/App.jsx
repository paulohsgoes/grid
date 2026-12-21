import { useState, useEffect, useRef, useMemo, useCallback } from 'react';
import { AgGridReact } from 'ag-grid-react';
import { ModuleRegistry, AllCommunityModule, themeQuartz } from 'ag-grid-community';
import { AG_GRID_LOCALE_PT_BR } from '@ag-grid-community/locale';
import * as XLSX from 'xlsx';

ModuleRegistry.registerModules([AllCommunityModule]);

const API_URL = import.meta.env.VITE_API_URL || 'http://127.0.0.1:8000';

const localeTextPTBR = {
  ...AG_GRID_LOCALE_PT_BR,
  noRowsToShow: 'Nenhum registro encontrado',
};

// Opções exatas dos Enums do Backend (Processos)
const OPCOES_STATUS = [
  'Aguardando distribuição',
  'Aguardando relato',
  'Em diligência',
  'Votado',
  'Aguardando Votação',
  'Outros',
  'Extinto',
  'Aguardando relato Plenário CEP-CAU/RJ',
  'Aguardando diligência',
  'Devolvido à GERFIS',
  'Regularizado antes da distribuição',
];

const OPCOES_ORIGEM = ['GERFIS', 'GERTEC'];

const OPCOES_ASSUNTO = [
  'Consulta',
  'AI à revelia',
  'AI com defesa',
  'Contestação de exigência em CAT',
  'Sugestão de processo ético de ofício',
  'RDA',
  'Sui Generis',
];

const OPCOES_INFRACAO = [
  'Ausência de RRT',
  'Exercício Ilegal',
  'Ausência de registro de PJ no CAU',
  'Ausência de registro de PJ no CAU e no CREA',
  'Ausência de responsável técnico pela empresa',
  'Ausência de responsável técnico pela atividade',
  'Uso indevido da designação arquitetura e/ou urbanismo',
  'Obstrução de fiscalização',
  'Sonegação de informações',
  'Descumprimento de piso salarial',
  'Ausência de responsável técnico para atividade R198',
  'Exercício ilegal da profissão PJ R198',
  'Exercício ilegal da profissão PF R198',
  'Ausência ou Utilização Irregular de Placa',
  'Reserva Técnica',
  'Exercício irregular da profissão',
  'Publicidade em desacordo com o registro da atividade',
  'Omissão de responsável técnico em publicação',
  'RRT registrado em desacordo',
  'Não se aplica',
];

const OPCOES_RESOLUCAO = ['22', '198'];

const OPCOES_RELATOR = [
  '',
  'Saad',
  'Teresa',
  'Jam',
  'Júnia',
  'Alexia',
  'Marllon',
  'Renata',
  'Millena',
  'Vivianne',
  'Rogério Caderman',
  'Sofia Eder',
  'Paulo Tadeu',
  'Tayane Nogueira',
  'Gabriella Facciolli',
  'Katia Farah',
  'Sandra Sayão',
];

// Cores das Badges de Status (Processos CEP)
const BADGE_STATUS_PROCESSO = {
  'Aguardando distribuição': { bg: '#fff3cd', color: '#856404', border: '#ffeeba' },
  'Aguardando relato': { bg: '#cfe2ff', color: '#084298', border: '#b6d4fe' },
  'Aguardando votação': { bg: '#cff4fc', color: '#055160', border: '#b6effb' },
  'Aguardando relato Plenário CEP-CAU/RJ': { bg: '#e0cffc', color: '#3d0a91', border: '#c5b3e6' },
  'Em diligência': { bg: '#ffe5d0', color: '#984c0c', border: '#fecba1' },
  'Aguardando diligência': { bg: '#ffe5d0', color: '#984c0c', border: '#fecba1' },
  Votado: { bg: '#d1e7dd', color: '#0f5132', border: '#badbcc' },
  'Regularizado antes da distribuição': { bg: '#d1e7dd', color: '#0f5132', border: '#badbcc' },
  'Devolvido à GERFIS': { bg: '#e2e3e5', color: '#41464b', border: '#d3d6d8' },
  Extinto: { bg: '#f8d7da', color: '#842029', border: '#f5c2c7' },
  Outros: { bg: '#f8f9fa', color: '#495057', border: '#dee2e6' },
};

// Mapeamento visual para o módulo legado de Tarefas (Todos)
const TODO_STATUS_LABELS = {
  draft: 'Rascunho',
  todo: 'A Fazer',
  doing: 'Em Andamento',
  done: 'Concluído',
  trash: 'Lixeira',
};

// Formata ISO (YYYY-MM-DD) para exibição PT-BR (DD/MM/YYYY)
const formatarDataBR = (valor) => {
  if (!valor) return '';
  const str = String(valor).slice(0, 10);
  const partes = str.split('-');
  if (partes.length === 3) {
    return `${partes[2]}/${partes[1]}/${partes[0]}`;
  }
  return str;
};

// Converte entrada DD/MM/YYYY ou YYYY-MM-DD para ISO (YYYY-MM-DD) antes de enviar ao FastAPI
const normalizarDataParaAPI = (valor) => {
  if (!valor || String(valor).trim() === '') return null;
  const texto = String(valor).trim();
  const matchBR = texto.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (matchBR) {
    return `${matchBR[3]}-${matchBR[2]}-${matchBR[1]}`;
  }
  return texto;
};
function App() {
  const gridRef = useRef();
  const novoRegistroIdRef = useRef(null);

  const [token, setToken] = useState(() => localStorage.getItem('fastzero_token') || '');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [erroLogin, setErroLogin] = useState('');

  // Seletor de módulo: 'processos' (principal) ou 'todos'
  const [moduloAtivo, setModuloAtivo] = useState('processos');

  const [rowData, setRowData] = useState([]);
  const [qtdSelecionados, setQtdSelecionados] = useState(0);
  const [menuColunasAberto, setMenuColunasAberto] = useState(false);
  const [buscaColuna, setBuscaColuna] = useState('');
  const [listaColunas, setListaColunas] = useState([]);
  const [incluindo, setIncluindo] = useState(false);
  const [toast, setToast] = useState(null);

  const mostrarToast = (mensagem, tipo = 'info') => {
    setToast({ mensagem, tipo });
  };

  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(null), 4000);
    return () => clearTimeout(timer);
  }, [toast]);

  // Wake-up ping inicial + keep-alive a cada 10 minutos enquanto a aba estiver aberta
  useEffect(() => {
    const pingServidor = () => fetch(`${API_URL}/`).catch(() => {});
    pingServidor(); // Acorda imediatamente ao abrir a página

    const intervalo = setInterval(pingServidor, 10 * 60 * 1000);
    return () => clearInterval(intervalo); // Limpa o timer se fechar o componente
  }, []);

  const authHeaders = (json = true) => ({
    ...(json ? { 'Content-Type': 'application/json' } : {}),
    Authorization: `Bearer ${token}`,
  });

  // LOGIN
  const fazerLogin = async (e) => {
    e.preventDefault();
    setErroLogin('');

    const formData = new URLSearchParams();
    formData.append('username', email);
    formData.append('password', password);

    try {
      const res = await fetch(`${API_URL}/auth/token`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: formData,
      });

      if (!res.ok) {
        setErroLogin('E-mail ou senha incorretos.');
        return;
      }

      const data = await res.json();
      localStorage.setItem('fastzero_token', data.access_token);
      setToken(data.access_token);
    } catch (err) {
      setErroLogin('Erro de conexão com o FastAPI. Verifique se o servidor e o CORS estão ativos.');
    }
  };

  const sair = () => {
    localStorage.removeItem('fastzero_token');
    setToken('');
    setRowData([]);
  };

  // CARREGAR DADOS (Processos ou Tarefas)
  const carregarDados = async () => {
    if (!token) return;

    // Limpa a grade imediatamente ao trocar de aba para não misturar colunas/dados
    setRowData([]);
    setQtdSelecionados(0);

    const endpoint = moduloAtivo === 'processos' ? '/processos/?limit=1000' : '/todos/?limit=100';
    const chaveLista = moduloAtivo === 'processos' ? 'processos' : 'todos';

    try {
      const res = await fetch(`${API_URL}${endpoint}`, {
        headers: authHeaders(false),
      });

      if (res.status === 401) {
        sair();
        return;
      }

      if (!res.ok) {
        mostrarToast(`Erro ao carregar registros (Status: ${res.status}).`, 'erro');
        return;
      }

      const data = await res.json();
      setRowData(data[chaveLista] || []);
      setQtdSelecionados(0);
    } catch (err) {
      mostrarToast('Não foi possível carregar os registros do servidor.', 'erro');
    }
  };

  useEffect(() => {
    carregarDados();
  }, [token, moduloAtivo]);

  // INCLUIR NOVO REGISTRO
  const adicionarLinha = async () => {
    if (incluindo) return;

    if (gridRef.current?.api) {
      gridRef.current.api.stopEditing();
    }

    setIncluindo(true);

    const hojeISO = new Date().toISOString().slice(0, 10);
    const endpoint = moduloAtivo === 'processos' ? '/processos/' : '/todos/';
    const payload =
      moduloAtivo === 'processos'
        ? {
            processo: 'NOVO-PROCESSO',
            inicio: hojeISO,
            status: 'Aguardando distribuição',
            origem: 'GERFIS',
            assunto: 'AI à revelia',
            infracao: 'Não se aplica',
            resolucao: '22',
            interessado: '',
            local: '',
          }
        : {
            title: 'Nova Tarefa',
            description: 'Clique duplo para editar descrição',
            state: 'todo',
          };

    try {
      const res = await fetch(`${API_URL}${endpoint}`, {
        method: 'POST',
        headers: authHeaders(true),
        body: JSON.stringify(payload),
      });

      if (res.ok) {
        const criada = await res.json();
        novoRegistroIdRef.current = String(criada.id);
        setRowData((prev) => [criada, ...prev]);
        mostrarToast(
          moduloAtivo === 'processos'
            ? 'Processo criado! Digite o número do processo.'
            : 'Tarefa criada! Digite o título.',
          'sucesso'
        );
      } else {
        mostrarToast(`Erro ao criar registro (Status: ${res.status}).`, 'erro');
      }
    } catch (err) {
      mostrarToast('Falha de rede ao tentar criar registro.', 'erro');
    } finally {
      setIncluindo(false);
    }
  };

  // Foca na linha recém-criada respeitando ordenação e paginação
  const aoAtualizarDadosGrid = useCallback(
    (params) => {
      atualizarListaColunas();
      const idAlvo = novoRegistroIdRef.current;
      if (!idAlvo) return;

      const rowNode = params.api.getRowNode(idAlvo);
      if (!rowNode || rowNode.rowIndex === null || rowNode.rowIndex === undefined) return;

      novoRegistroIdRef.current = null;
      const colInicial = moduloAtivo === 'processos' ? 'processo' : 'title';

      const pageSize = params.api.paginationGetPageSize();
      const paginaDoRegistro = Math.floor(rowNode.rowIndex / pageSize);

      params.api.paginationGoToPage(paginaDoRegistro);
      params.api.ensureIndexVisible(rowNode.rowIndex);
      params.api.setFocusedCell(rowNode.rowIndex, colInicial);
      params.api.startEditingCell({
        rowIndex: rowNode.rowIndex,
        colKey: colInicial,
      });
    },
    [moduloAtivo]
  );

  // EDITAR CÉLULA INLINE (PATCH)
  const aoEditarCelula = async (event) => {
    if (event.oldValue === event.newValue) return;

    const campo = event.colDef.field;
    const { id } = event.data;
    const camposData = new Set(['inicio', 'encaminhamento', 'designacao', 'ddeliberacao']);

    let valorEnviar = event.newValue;
    if (camposData.has(campo)) {
      valorEnviar = normalizarDataParaAPI(event.newValue);
    }

    const endpoint =
      moduloAtivo === 'processos' ? `/processos/${id}` : `/todos/${id}`;

    try {
      const res = await fetch(`${API_URL}${endpoint}`, {
        method: 'PATCH',
        headers: authHeaders(true),
        body: JSON.stringify({ [campo]: valorEnviar }),
      });

      if (!res.ok) {
        throw new Error('Falha no servidor');
      }

      const atualizado = await res.json();
      if (camposData.has(campo)) {
        event.data[campo] = atualizado[campo];
        event.api.refreshCells({ rowNodes: [event.node], force: true });
      }
      mostrarToast('Alteração salva.', 'sucesso');
    } catch (err) {
      mostrarToast('Erro ao salvar no banco (verifique o valor informado ou aguarde o servidor).', 'erro');
      event.data[campo] = event.oldValue;
      event.api.refreshCells({ rowNodes: [event.node], force: true });
    }
  };

  // EXCLUIR INDIVIDUAL
  const excluirLinha = async (idParaRemover) => {
    if (!window.confirm(`Excluir registro #${idParaRemover}?`)) return;

    const endpoint =
      moduloAtivo === 'processos' ? `/processos/${idParaRemover}` : `/todos/${idParaRemover}`;

    try {
      const res = await fetch(`${API_URL}${endpoint}`, {
        method: 'DELETE',
        headers: authHeaders(false),
      });

      if (res.ok) {
        setRowData((prev) => prev.filter((item) => item.id !== idParaRemover));
        mostrarToast(`Registro #${idParaRemover} excluído.`, 'sucesso');
      } else {
        mostrarToast(`Erro ao excluir no servidor! Status: ${res.status}`, 'erro');
      }
    } catch (err) {
      mostrarToast('Erro de conexão ao excluir registro.', 'erro');
    }
  };

  // EXCLUIR EM LOTE
  const excluirSelecionados = async () => {
    const linhasMarcadas = gridRef.current.api.getSelectedRows();
    if (linhasMarcadas.length === 0) return;

    if (!window.confirm(`Excluir ${linhasMarcadas.length} registro(s) selecionado(s)?`)) return;

    const baseEndpoint = moduloAtivo === 'processos' ? '/processos' : '/todos';

    try {
      await Promise.all(
        linhasMarcadas.map((linha) =>
          fetch(`${API_URL}${baseEndpoint}/${linha.id}`, {
            method: 'DELETE',
            headers: authHeaders(false),
          })
        )
      );

      const idsRemovidos = new Set(linhasMarcadas.map((l) => l.id));
      setRowData((prev) => prev.filter((item) => !idsRemovidos.has(item.id)));
      setQtdSelecionados(0);
      mostrarToast(`${linhasMarcadas.length} registro(s) excluído(s).`, 'sucesso');
    } catch (err) {
      mostrarToast('Erro ao excluir registros em lote.', 'erro');
    }
  };

  // DEFINIÇÃO DAS COLUNAS (PROCESSOS vs TAREFAS)
  const columnDefs = useMemo(() => {
    const colAcoes = {
      field: 'acoes',
      headerName: 'AÇÕES',
      width: 105,
      pinned: 'right',
      editable: false,
      filter: false,
      sortable: false,
      cellRenderer: (params) => (
        <button
          onClick={() => excluirLinha(params.data.id)}
          style={{
            backgroundColor: '#dc3545',
            color: 'white',
            border: 'none',
            borderRadius: '4px',
            padding: '4px 10px',
            cursor: 'pointer',
          }}
        >
          Excluir
        </button>
      ),
    };

    if (moduloAtivo === 'todos') {
      return [
        {
          field: 'id',
          headerName: 'ID',
          width: 80,
          pinned: 'left',
          editable: false,
          sort: 'desc',
          filter: 'agNumberColumnFilter',
        },
        { field: 'title', headerName: 'TÍTULO', minWidth: 220 },
        { field: 'description', headerName: 'DESCRIÇÃO', minWidth: 350, flex: 1 },
        {
          field: 'state',
          headerName: 'STATUS',
          width: 150,
          valueFormatter: (params) => TODO_STATUS_LABELS[params.value] || params.value,
          filterValueGetter: (params) =>
            TODO_STATUS_LABELS[params.data?.state] || params.data?.state,
          cellEditor: 'agSelectCellEditor',
          cellEditorParams: {
            values: ['draft', 'todo', 'doing', 'done', 'trash'],
          },
        },
        colAcoes,
      ];
    }

    return [
      {
        field: 'id',
        headerName: 'ID',
        width: 75,
        pinned: 'left',
        editable: false,
        sort: 'desc',
        filter: 'agNumberColumnFilter',
      },
      {
        field: 'processo',
        headerName: 'N. PROCESSO',
        width: 155,
        pinned: 'left',
      },
      {
        field: 'inicio',
        headerName: 'INÍCIO',
        width: 125,
        valueFormatter: (params) => formatarDataBR(params.value),
      },
      {
        field: 'encaminhamento',
        headerName: 'DATA DE ENC.',
        width: 130,
        valueFormatter: (params) => formatarDataBR(params.value),
      },
      {
        field: 'status',
        headerName: 'STATUS',
        width: 240,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: { values: OPCOES_STATUS },
        cellRenderer: (params) => {
          const val = params.value || '';
          const estilo = BADGE_STATUS_PROCESSO[val] || BADGE_STATUS_PROCESSO.Outros;
          return (
            <span
              style={{
                backgroundColor: estilo.bg,
                color: estilo.color,
                borderWidth: '1px',
                borderStyle: 'solid',
                borderColor: estilo.border,
                padding: '2px 8px',
                borderRadius: '12px',
                fontSize: '12px',
                fontWeight: '600',
                whiteSpace: 'nowrap',
              }}
            >
              {val}
            </span>
          );
        },
      },
      {
        field: 'origem',
        headerName: 'ORIGEM',
        width: 115,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: { values: OPCOES_ORIGEM },
      },
      {
        field: 'assunto',
        headerName: 'ASSUNTO',
        width: 220,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: { values: OPCOES_ASSUNTO },
      },
      {
        field: 'infracao',
        headerName: 'INFRAÇÃO',
        width: 280,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: { values: OPCOES_INFRACAO },
      },
      {
        field: 'resolucao',
        headerName: 'RESOLUÇÃO',
        width: 120,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: { values: OPCOES_RESOLUCAO },
      },
      {
        field: 'interessado',
        headerName: 'INTERESSADO(A)',
        minWidth: 240,
      },
      {
        field: 'local',
        headerName: 'LOCAL',
        width: 160,
      },
      {
        field: 'relator',
        headerName: 'RELATOR(A)',
        width: 135,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: { values: OPCOES_RELATOR },
      },
      {
        field: 'designacao',
        headerName: 'DESIGNAÇÃO',
        width: 130,
        valueFormatter: (params) => formatarDataBR(params.value),
      },
      {
        field: 'decisao',
        headerName: 'DECISÃO CEP',
        minWidth: 220,
      },
      {
        field: 'ndeliberacao',
        headerName: 'N. DELIBERAÇÃO',
        width: 155,
      },
      {
        field: 'ddeliberacao',
        headerName: 'DATA DELIB.',
        width: 130,
        valueFormatter: (params) => formatarDataBR(params.value),
      },
      {
        field: 'sei',
        headerName: 'SEI',
        width: 175,
      },
      {
        field: 'oficio',
        headerName: 'OFÍCIO',
        width: 155,
      },
      colAcoes,
    ];
  }, [token, moduloAtivo]);

  const defaultColDef = useMemo(
    () => ({
      sortable: true,
      sortingOrder: ['asc', 'desc'],
      resizable: true,
      editable: true,
      filter: true,
      floatingFilter: true,
    }),
    []
  );

  const atualizarListaColunas = () => {
    if (!gridRef.current?.api) return;
    const cols = gridRef.current.api
      .getColumns()
      .filter((col) => col.getColDef().field)
      .map((col) => ({
        field: col.getColDef().field,
        headerName: col.getColDef().headerName || col.getColDef().field,
        visible: col.isVisible(),
      }));
    setListaColunas(cols);
  };

  const alternarColuna = (field, visivelAtual) => {
    gridRef.current.api.setColumnsVisible([field], !visivelAtual);
    atualizarListaColunas();
  };

  const alternarTodasColunas = (mostrar) => {
    const todosOsCampos = listaColunas.map((c) => c.field);
    gridRef.current.api.setColumnsVisible(todosOsCampos, mostrar);
    atualizarListaColunas();
  };

  const obterColunasExportaveis = () => {
    return gridRef.current.api
      .getAllDisplayedColumns()
      .filter((col) => col.getColDef().field && col.getColDef().field !== 'acoes')
      .map((col) => ({
        field: col.getColDef().field,
        headerName: col.getColDef().headerName || col.getColDef().field,
      }));
  };

  const exportarCSV = () => {
    const colunasParaExportar = obterColunasExportaveis().map((c) => c.field);
    const nomeArquivo =
      moduloAtivo === 'processos' ? 'processos_cep_filtrados.csv' : 'tarefas_filtradas.csv';

    gridRef.current.api.exportDataAsCsv({
      fileName: nomeArquivo,
      columnKeys: colunasParaExportar,
    });
    mostrarToast('Arquivo CSV exportado.', 'info');
  };

  const exportarExcel = () => {
    const colunasVisiveis = obterColunasExportaveis();
    const linhasParaExportar = [];
    const camposData = new Set(['inicio', 'encaminhamento', 'designacao', 'ddeliberacao']);

    gridRef.current.api.forEachNodeAfterFilterAndSort((node) => {
      if (node.data) {
        const linhaFormatada = {};
        colunasVisiveis.forEach((col) => {
          const valorBruto = node.data[col.field];
          if (moduloAtivo === 'todos' && col.field === 'state') {
            linhaFormatada[col.headerName] = TODO_STATUS_LABELS[valorBruto] || valorBruto;
          } else if (camposData.has(col.field)) {
            linhaFormatada[col.headerName] = formatarDataBR(valorBruto);
          } else {
            linhaFormatada[col.headerName] = valorBruto ?? '';
          }
        });
        linhasParaExportar.push(linhaFormatada);
      }
    });

    if (linhasParaExportar.length === 0) {
      mostrarToast('Não há registros visíveis para exportar.', 'erro');
      return;
    }

    const worksheet = XLSX.utils.json_to_sheet(linhasParaExportar);
    const workbook = XLSX.utils.book_new();
    const nomeAba = moduloAtivo === 'processos' ? 'Processos CEP' : 'Tarefas';
    const nomeArquivo =
      moduloAtivo === 'processos' ? 'processos_cep_filtrados.xlsx' : 'tarefas_filtradas.xlsx';

    XLSX.utils.book_append_sheet(workbook, worksheet, nomeAba);
    XLSX.writeFile(workbook, nomeArquivo);
    mostrarToast('Planilha Excel exportada.', 'info');
  };

  const coresToast = {
    sucesso: { bg: '#198754', border: '#146c43' },
    erro: { bg: '#dc3545', border: '#b02a37' },
    info: { bg: '#0d6efd', border: '#0a58ca' },
  };

  // TELA DE LOGIN
  if (!token) {
    return (
      <div
        style={{
          maxWidth: 360,
          margin: '80px auto',
          fontFamily: 'sans-serif',
          padding: 20,
          border: '1px solid #ccc',
          borderRadius: 6,
        }}
      >
        <h2>Login - Fast Zero</h2>
        <form onSubmit={fazerLogin} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
          <input
            type="email"
            placeholder="E-mail cadastrado no PostgreSQL"
            value={email}
            onChange={(e) => setEmail(e.target.value)}
            required
            style={{ padding: 8 }}
          />
          <input
            type="password"
            placeholder="Senha"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            required
            style={{ padding: 8 }}
          />
          {erroLogin && <span style={{ color: 'red', fontSize: 14 }}>{erroLogin}</span>}
          <button type="submit" style={{ padding: 10, fontWeight: 'bold', cursor: 'pointer' }}>
            Entrar
          </button>
        </form>
      </div>
    );
  }

  // TELA PRINCIPAL COM AG GRID
  return (
    <div style={{ padding: '20px', fontFamily: 'sans-serif', position: 'relative' }}>
      {toast && (
        <div
          onClick={() => setToast(null)}
          style={{
            position: 'fixed',
            top: '16px',
            left: '50%',
            transform: 'translateX(-50%)',
            backgroundColor: coresToast[toast.tipo]?.bg || '#333',
            borderWidth: '1px',
            borderStyle: 'solid',
            borderColor: coresToast[toast.tipo]?.border || '#222',
            color: '#fff',
            padding: '10px 20px',
            borderRadius: '6px',
            boxShadow: '0 4px 12px rgba(0,0,0,0.2)',
            zIndex: 9999,
            fontWeight: 'bold',
            fontSize: '14px',
            cursor: 'pointer',
          }}
        >
          {toast.mensagem}
        </div>
      )}

      {/* Cabeçalho com Seletor de Módulo */}
      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          flexWrap: 'wrap',
          gap: '10px',
          marginBottom: '10px',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: '16px', flexWrap: 'wrap' }}>
          <h2 style={{ margin: 0 }}>
            {moduloAtivo === 'processos'
              ? 'Controle de Processos — CEP-CAU/RJ'
              : 'Minhas Tarefas'}
          </h2>

          <div style={{ display: 'flex', gap: '6px' }}>
            <button
              type="button"
              onClick={() => setModuloAtivo('processos')}
              style={{
                padding: '6px 12px',
                cursor: 'pointer',
                borderRadius: '4px',
                border: '1px solid #0d6efd',
                backgroundColor: moduloAtivo === 'processos' ? '#0d6efd' : '#ffffff',
                color: moduloAtivo === 'processos' ? '#ffffff' : '#0d6efd',
                fontWeight: 'bold',
              }}
            >
              Processos CEP
            </button>
            <button
              type="button"
              onClick={() => setModuloAtivo('todos')}
              style={{
                padding: '6px 12px',
                cursor: 'pointer',
                borderRadius: '4px',
                border: '1px solid #6c757d',
                backgroundColor: moduloAtivo === 'todos' ? '#6c757d' : '#ffffff',
                color: moduloAtivo === 'todos' ? '#ffffff' : '#6c757d',
                fontWeight: 'bold',
              }}
            >
              Tarefas
            </button>
          </div>
        </div>

        <button onClick={sair} style={{ padding: '6px 12px', cursor: 'pointer' }}>
          Sair
        </button>
      </div>

      {/* Barra de Ferramentas */}
      <div
        style={{
          marginBottom: '15px',
          padding: '10px',
          backgroundColor: '#f4f6f8',
          color: '#1a1a1a',
          borderRadius: '6px',
          display: 'flex',
          flexWrap: 'wrap',
          gap: '15px',
          alignItems: 'center',
        }}
      >
        <button
          onClick={adicionarLinha}
          disabled={incluindo}
          style={{
            padding: '8px 14px',
            cursor: incluindo ? 'not-allowed' : 'pointer',
            fontWeight: 'bold',
            opacity: incluindo ? 0.7 : 1,
          }}
        >
          {incluindo
            ? 'Salvando...'
            : moduloAtivo === 'processos'
              ? '+ Incluir Processo'
              : '+ Incluir Tarefa'}
        </button>

        <button
          onClick={exportarCSV}
          style={{
            padding: '8px 14px',
            cursor: 'pointer',
            backgroundColor: '#198754',
            color: 'white',
            border: 'none',
            borderRadius: '4px',
          }}
        >
          Exportar CSV
        </button>

        <button
          onClick={exportarExcel}
          style={{
            padding: '8px 14px',
            cursor: 'pointer',
            backgroundColor: '#0d6efd',
            color: 'white',
            border: 'none',
            borderRadius: '4px',
          }}
        >
          Exportar Excel (.xlsx)
        </button>

        {qtdSelecionados > 0 && (
          <button
            onClick={excluirSelecionados}
            style={{
              padding: '8px 14px',
              cursor: 'pointer',
              fontWeight: 'bold',
              backgroundColor: '#dc3545',
              color: 'white',
              border: 'none',
              borderRadius: '4px',
            }}
          >
            Excluir selecionados ({qtdSelecionados})
          </button>
        )}

        {/* MENU DROPDOWN COMPACTO DE COLUNAS */}
        <div style={{ position: 'relative', marginLeft: 'auto' }}>
          <button
            type="button"
            onClick={() => setMenuColunasAberto(!menuColunasAberto)}
            style={{
              padding: '8px 14px',
              cursor: 'pointer',
              backgroundColor: '#ffffff',
              color: '#1a1a1a',
              border: '1px solid #ccc',
              borderRadius: '4px',
              fontWeight: 'bold',
            }}
          >
            Colunas ({listaColunas.filter((c) => c.visible).length}/{listaColunas.length})
          </button>

          {menuColunasAberto && (
            <div
              style={{
                position: 'absolute',
                right: 0,
                top: '42px',
                width: '260px',
                backgroundColor: '#ffffff',
                border: '1px solid #ccc',
                borderRadius: '6px',
                boxShadow: '0 4px 12px rgba(0,0,0,0.15)',
                padding: '10px',
                zIndex: 1000,
              }}
            >
              <input
                type="text"
                placeholder="Buscar coluna..."
                value={buscaColuna}
                onChange={(e) => setBuscaColuna(e.target.value)}
                style={{
                  width: '100%',
                  padding: '6px',
                  marginBottom: '8px',
                  boxSizing: 'border-box',
                  border: '1px solid #ddd',
                  borderRadius: '4px',
                }}
              />

              <div
                style={{
                  display: 'flex',
                  justifyContent: 'space-between',
                  marginBottom: '8px',
                  fontSize: '12px',
                }}
              >
                <button
                  type="button"
                  onClick={() => alternarTodasColunas(true)}
                  style={{ cursor: 'pointer' }}
                >
                  Marcar Todas
                </button>
                <button
                  type="button"
                  onClick={() => alternarTodasColunas(false)}
                  style={{ cursor: 'pointer' }}
                >
                  Desmarcar todas
                </button>
              </div>

              <div
                style={{
                  maxHeight: '240px',
                  overflowY: 'auto',
                  display: 'flex',
                  flexDirection: 'column',
                  gap: '6px',
                }}
              >
                {listaColunas
                  .filter((col) => col.headerName.toLowerCase().includes(buscaColuna.toLowerCase()))
                  .map((col) => (
                    <label
                      key={col.field}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px',
                        cursor: 'pointer',
                        fontSize: '14px',
                        color: '#1a1a1a',
                      }}
                    >
                      <input
                        type="checkbox"
                        checked={col.visible}
                        onChange={() => alternarColuna(col.field, col.visible)}
                      />
                      {col.headerName}
                    </label>
                  ))}
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Grade de dados */}
      <div style={{ height: 'calc(100vh - 190px)', minHeight: '400px', width: '100%' }}>
        <AgGridReact
          key={moduloAtivo}
          ref={gridRef}
          theme={themeQuartz}
          localeText={localeTextPTBR}
          rowData={rowData}
          getRowId={(params) => String(params.data.id)}
          columnDefs={columnDefs}
          defaultColDef={defaultColDef}
          onCellValueChanged={aoEditarCelula}
          onRowDataUpdated={aoAtualizarDadosGrid}
          undoRedoCellEditing={true}
          undoRedoCellEditingLimit={20}
          rowSelection={{ mode: 'multiRow' }}
          onSelectionChanged={(event) => setQtdSelecionados(event.api.getSelectedRows().length)}
          onGridReady={atualizarListaColunas}
          pagination={true}
          paginationAutoPageSize={true}
        />
      </div>
    </div>
  );
}

export default App;
