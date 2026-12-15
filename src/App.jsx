import { useState, useEffect, useRef, useMemo, useCallback } from 'react';
import { AgGridReact } from 'ag-grid-react';
import { ModuleRegistry, AllCommunityModule, themeQuartz } from 'ag-grid-community';
import { AG_GRID_LOCALE_PT_BR } from '@ag-grid-community/locale';
import * as XLSX from 'xlsx';

ModuleRegistry.registerModules([AllCommunityModule]);

const API_URL = import.meta.env.VITE_API_URL || 'http://127.0.0.1:8000';

// Ajuste fino de PT (Portugal) para PT-BR (Brasil)
const localeTextPTBR = {
  ...AG_GRID_LOCALE_PT_BR,
  loadingOoo: 'Carregando...',
  noRowsToShow: 'Nenhuma tarefa encontrada',
  page: 'Página',
  more: 'Mais',
  to: 'a',
  of: 'de',
  next: 'Próxima',
  last: 'Última',
  first: 'Primeira',
  previous: 'Anterior',
  pageSizeSelectorLabel: 'Itens por página:',
  filterOoo: 'Filtrar...',
  applyFilter: 'Aplicar',
  resetFilter: 'Limpar',
  clearFilter: 'Limpar',
  contains: 'Contém',
  notContains: 'Não contém',
  equals: 'Igual a',
  notEqual: 'Diferente de',
  startsWith: 'Começa com',
  endsWith: 'Termina com',
  blank: 'Em branco',
  notBlank: 'Preenchido',
  andCondition: 'E',
  orCondition: 'OU',
};

// Mapeamento visual PT-BR <-> Valores do Banco PostgreSQL
const STATUS_LABELS = {
  draft: 'Rascunho',
  todo: 'A Fazer',
  doing: 'Em Andamento',
  done: 'Concluído',
  trash: 'Lixeira',
};

function App() {
  const gridRef = useRef();
  const novoRegistroIdRef = useRef(null);

  // Estado de autenticação
  const [token, setToken] = useState(() => localStorage.getItem('fastzero_token') || '');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [erroLogin, setErroLogin] = useState('');

  // Estados da planilha e UX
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

  const authHeaders = (json = true) => ({
    ...(json ? { 'Content-Type': 'application/json' } : {}),
    Authorization: `Bearer ${token}`,
  });

  // 1. LOGIN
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

  // 2. CARREGAR REGISTROS
  const carregarTodos = async () => {
    if (!token) return;

    try {
      const res = await fetch(`${API_URL}/todos/?limit=100`, {
        headers: authHeaders(false),
      });

      if (res.status === 401) {
        sair();
        return;
      }

      const data = await res.json();
      setRowData(data.todos || []);
    } catch (err) {
      mostrarToast('Não foi possível carregar as tarefas do servidor.', 'erro');
    }
  };

  useEffect(() => {
    carregarTodos();
  }, [token]);

  // 3. INCLUIR NOVO REGISTRO
  const adicionarLinha = async () => {
    if (incluindo) return;

    if (gridRef.current?.api) {
      gridRef.current.api.stopEditing();
    }

    setIncluindo(true);

    const novaTarefa = {
      title: 'Nova Tarefa',
      description: 'Clique duplo para editar descrição',
      state: 'todo',
    };

    try {
      const res = await fetch(`${API_URL}/todos/`, {
        method: 'POST',
        headers: authHeaders(true),
        body: JSON.stringify(novaTarefa),
      });

      if (res.ok) {
        const criada = await res.json();
        novoRegistroIdRef.current = String(criada.id);
        setRowData((prev) => [criada, ...prev]);
        mostrarToast('Tarefa criada! Digite o título.', 'sucesso');
      } else {
        mostrarToast(`Erro ao criar tarefa (Status: ${res.status}).`, 'erro');
      }
    } catch (err) {
      mostrarToast('Falha de rede ao tentar criar tarefa.', 'erro');
    } finally {
      setIncluindo(false);
    }
  };

  // Foca na linha recém-criada respeitando ordenação e paginação atuais
  const aoAtualizarDadosGrid = useCallback((params) => {
    const idAlvo = novoRegistroIdRef.current;
    if (!idAlvo) return;

    const rowNode = params.api.getRowNode(idAlvo);
    if (!rowNode || rowNode.rowIndex === null || rowNode.rowIndex === undefined) return;

    novoRegistroIdRef.current = null;

    const pageSize = params.api.paginationGetPageSize();
    const paginaDoRegistro = Math.floor(rowNode.rowIndex / pageSize);

    params.api.paginationGoToPage(paginaDoRegistro);
    params.api.ensureIndexVisible(rowNode.rowIndex);
    params.api.setFocusedCell(rowNode.rowIndex, 'title');
    params.api.startEditingCell({
      rowIndex: rowNode.rowIndex,
      colKey: 'title',
    });
  }, []);

  // 4. EDITAR CÉLULA INLINE (PATCH)
  const aoEditarCelula = async (event) => {
    if (event.oldValue === event.newValue) return;

    const campo = event.colDef.field;
    const { id } = event.data;

    try {
      const res = await fetch(`${API_URL}/todos/${id}`, {
        method: 'PATCH',
        headers: authHeaders(true),
        body: JSON.stringify({ [campo]: event.newValue }),
      });

      if (!res.ok) {
        throw new Error('Falha no servidor');
      }
      mostrarToast('Alteração salva.', 'sucesso');
    } catch (err) {
      mostrarToast('Erro ao salvar edição no banco de dados. Valor restaurado.', 'erro');
      event.data[campo] = event.oldValue;
      event.api.refreshCells({ rowNodes: [event.node], force: true });
    }
  };

  // 5. EXCLUIR INDIVIDUAL
  const excluirLinha = async (idParaRemover) => {
    if (!window.confirm(`Excluir tarefa ${idParaRemover}?`)) return;

    try {
      const res = await fetch(`${API_URL}/todos/${idParaRemover}`, {
        method: 'DELETE',
        headers: authHeaders(false),
      });

      if (res.ok) {
        setRowData((prev) => prev.filter((item) => item.id !== idParaRemover));
        mostrarToast(`Tarefa #${idParaRemover} excluída.`, 'sucesso');
      } else {
        mostrarToast(`Erro ao excluir no servidor! Status: ${res.status}`, 'erro');
      }
    } catch (err) {
      mostrarToast('Erro de conexão ao excluir tarefa.', 'erro');
    }
  };

  // 6. EXCLUIR EM LOTE
  const excluirSelecionados = async () => {
    const linhasMarcadas = gridRef.current.api.getSelectedRows();
    if (linhasMarcadas.length === 0) return;

    if (!window.confirm(`Excluir ${linhasMarcadas.length} tarefa(s) selecionada(s)?`)) return;

    try {
      await Promise.all(
        linhasMarcadas.map((linha) =>
          fetch(`${API_URL}/todos/${linha.id}`, {
            method: 'DELETE',
            headers: authHeaders(false),
          })
        )
      );

      const idsRemovidos = new Set(linhasMarcadas.map((l) => l.id));
      setRowData((prev) => prev.filter((item) => !idsRemovidos.has(item.id)));
      setQtdSelecionados(0);
      mostrarToast(`${linhasMarcadas.length} tarefa(s) excluída(s) com sucesso.`, 'sucesso');
    } catch (err) {
      mostrarToast('Erro ao excluir tarefas em lote.', 'erro');
    }
  };

  // Definição das colunas
  const columnDefs = useMemo(
    () => [
      {
        field: 'id',
        headerName: 'ID',
        width: 80,
        pinned: 'left',
        editable: false,
        sort: 'desc',
        filter: 'agNumberColumnFilter',
      },
      { field: 'title', headerName: 'Título', minWidth: 220 },
      { field: 'description', headerName: 'Descrição', minWidth: 350, flex: 1 },
      {
        field: 'state',
        headerName: 'Status',
        width: 150,
        valueFormatter: (params) => STATUS_LABELS[params.value] || params.value,
        filterValueGetter: (params) => STATUS_LABELS[params.data?.state] || params.data?.state,
        cellEditor: 'agSelectCellEditor',
        cellEditorParams: {
          values: ['draft', 'todo', 'doing', 'done', 'trash'],
        },
      },
      {
        field: 'acoes',
        headerName: 'Ações',
        width: 110,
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
      },
    ],
    [token]
  );

  const defaultColDef = useMemo(
    () => ({
      sortable: true,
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

    gridRef.current.api.exportDataAsCsv({
      fileName: 'tarefas_filtradas.csv',
      columnKeys: colunasParaExportar,
    });
    mostrarToast('Arquivo CSV exportado.', 'info');
  };

  const exportarExcel = () => {
    const colunasVisiveis = obterColunasExportaveis();
    const linhasParaExportar = [];
    gridRef.current.api.forEachNodeAfterFilterAndSort((node) => {
      if (node.data) {
        const linhaFormatada = {};
        colunasVisiveis.forEach((col) => {
          const valorBruto = node.data[col.field];
          linhaFormatada[col.headerName] =
            col.field === 'state' ? STATUS_LABELS[valorBruto] || valorBruto : valorBruto;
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
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Tarefas');
    XLSX.writeFile(workbook, 'tarefas_filtradas.xlsx');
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

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <h2>Minhas Tarefas (PostgreSQL + AG Grid)</h2>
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
          {incluindo ? 'Salvando...' : '+ Incluir Tarefa'}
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
                width: '250px',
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
                  maxHeight: '200px',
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

      {/* Grade responsiva com Paginação Automática, ID estável e Localização PT-BR */}
      <div style={{ height: 'calc(100vh - 180px)', minHeight: '400px', width: '100%' }}>
        <AgGridReact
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
