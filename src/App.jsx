import { useState, useEffect, useRef, useMemo } from 'react';
import { AgGridReact } from 'ag-grid-react';
import { ModuleRegistry, AllCommunityModule, themeQuartz } from 'ag-grid-community';
import * as XLSX from 'xlsx';

ModuleRegistry.registerModules([AllCommunityModule]);

const API_URL = import.meta.env.VITE_API_URL || 'http://127.0.0.1:8000';

function App() {
  const gridRef = useRef();

  // Estado de autenticação (salvo no localStorage para não desligar ao dar F5)
  const [token, setToken] = useState(() => localStorage.getItem('fastzero_token') || '');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [erroLogin, setErroLogin] = useState('');

  // Estados da planilha
  const [rowData, setRowData] = useState([]);
  const [qtdSelecionados, setQtdSelecionados] = useState(0);
  const [menuColunasAberto, setMenuColunasAberto] = useState(false);
  const [buscaColuna, setBuscaColuna] = useState('');
  const [listaColunas, setListaColunas] = useState([]);

  // Helper para montar cabeçalhos com o Token JWT
  const authHeaders = ( json = true ) => ({
    ...(json ? { 'Content-Type': 'application/json' } : {}),
    Authorization: `Bearer ${token}`,
  });

  // 1. LOGIN (POST /auth/token - formato form-urlencoded exigido pelo OAuth2PasswordRequestForm)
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

  // 2. CARREGAR REGISTROS DO POSTGRESQL (GET /todos/)
  const carregarTodos = async () => {
    if (!token) return;

    const res = await fetch(`${API_URL}/todos/?limit=100`, {
      headers: authHeaders(false),
    });

    if (res.status === 401) {
      sair(); // Token expirado (30 minutos definidos no security.py)
      return;
    }

    const data = await res.json();
    // O schema TodoList do curso retorna { "todos": [...] }
    setRowData(data.todos || []);
  };

  useEffect(() => {
    carregarTodos();
  }, [token]);

  // 3. INCLUIR NOVO REGISTRO {POST /todos/ }
  const adicionarLinha = async () => {
    const novaTarefa = {
      title: 'Nova Tarefa',
      description: 'Clique duplo para editar descrição',
      state: 'todo', // Valores válidos no Enum TodoState: draft, todo, doing, done, trash
    };

    const res = await fetch(`${API_URL}/todos/`, {
      method: 'POST',
      headers: authHeaders(true),
      body: JSON.stringify(novaTarefa),
    });

    if (res.ok) {
      const criada = await res.json();
      setRowData((prev) => [criada, ...prev]);
    }
  };

  // 4. EDITAR CÉLULA INLINE (PATCH /todos/{id})
  const aoEditarCelula = async (event) => {
    const campo = event.colDef.field;
    const { id } = event.data;

    // Envia apenas o campo alterado (aproveitando o TodoUpdate com exlcude unset=True)
    const res = await fetch(`${API_URL}/todos/${id}`, {
      method: 'PATCH',
      headers: authHeaders(true),
      body: JSON.stringify({ [campo]: event.newValue }),
    });

    if (!res.ok) {
      alert('Erro ao salvar edição no banco de dados.');
      // Reverte o valor na grade caso o backend recuse
      event.node.setDataValue(campo, event.oldValue);
    }
  };

  // 5. EXCLUIR INDIVIDUAL (DELETE /todos/{id})
  const excluirLinha = async (idParaRemover) => {
    if (!window.confirm(`Exlcuir tarefa ${idParaRemover}?`)) return;

    const res = await fetch(`${API_URL}/todos/${idParaRemover}`, {
      method: 'DELETE',
      headers: authHeaders(false),
    });

    if (res.ok) {
      setRowData((prev) => prev.filter((item) => item.id !== idParaRemover));
    } else {
      alert(`Erro ao excluir no servidor! Status: ${res.status}`);
    }
  };

  // 6. EXCLUIR EM LOTE (Dispara DELETE para cada ID marcado)
  const excluirSelecionados = async () => {
    const linhasMarcadas = gridRef.current.api.getSelectedRows();
    if (linhasMarcadas.length === 0) return;

    if (!window.confirm(`Excluir ${linhasMarcadas.length} tarefa(s) selecionada(s)?`)) return;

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
  };
    
  // Definição das colunas mapeadas para o modelo Todo do PostgreSQL
  const columnDefs = useMemo(() => [
    { field: 'id', 
      headerName: 'ID', 
      width: 80, 
      pinned: 'left', // Fixa à esquerda durante rolagem horizontal
      editable: false,
      filter: 'agNumberColumnFilter' 
    },
    { field: 'title', headerName: 'Título', minWidth: 220 },
    { field: 'description', headerName: 'Descrição', minWidth: 350 },
    {
      field: 'state',
      headerName: 'Status',
      width: 140,
      cellEditor: 'agSelectCellEditor',
      cellEditorParams: {
        values: ['draft', 'todo', 'doing', 'done', 'trash'],
      },
    },
    {
      field: 'acoes',
      headerName: 'Ações',
      width: 110,
      pinned: 'right', // Fixa à direita durante rolagem horizontal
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
  ], [token]);

  const defaultColDef = useMemo(() => ({
    sortable: true,
    resizable: true,
    editable: true,
    filter: true,
    floatingFilter: true,
    }), []);

//  const alternarColuna = (field) => {
//    const novoEstado = !colunasVisiveis[field];
//    setColunasVisiveis((prev) => ({ ...prev, [field]: novoEstado }));
//    gridRef.current.api.setColumnsVisible([field], novoEstado);
//  };

  // Sincroniza a lista de colunas lendo diretamente da API do AG Grind
  const atualizarListaColunas = () => {
    if (!gridRef.current?.api) return;
    const cols = gridRef.current.api
    .getColumns()
    .filter((col) => col.getColDef().field) // Ignora a coluna automática
    .map((col) => ({
      field: col.getColDef().field,
      headerName: col.getColDef().headerName || col.getColDef().field,
      visible: col.isVisible(),
    }));
    setListaColunas(cols);
  };

  // Alterna uma coluna específica
  const alternarColuna = (field, visivelAtual) => {
    gridRef.current.api.setColumnsVisible([field], !visivelAtual);
    atualizarListaColunas();
  };

  // Marca os desmarca todas as colunas de uma vez
  const alternarTodasColunas = (mostrar) => {
    const todosOsCampos = listaColunas.map((c) => c.field);
    gridRef.current.api.setColumnsVisible(todosOsCampos, mostrar);
    atualizarListaColunas();
  }

  // Helper que lê apenas as colunas visíveis (excluindo 'ações') e usa o título amigável (headerName)
  const obterColunasExportaveis = () => {
    return gridRef.current.api
    .getAllDisplayedColumns()
    .filter((col) => col.getColDef().field && col.getColDef().field !== 'acoes')
    .map((col) => ({
        field: col.getColDef().field,
        headerName: col.getColDef().headerName || col.getColDef().field
      }));
  };

  // EXPORTAR CSV (Nativo do AG Grid - respeita filtros, ordenação e colunas visíveis)
  const exportarCSV = () => {
    const colunasParaExportar = obterColunasExportaveis().map((c) => c.field);

    gridRef.current.api.exportDataAsCsv({
      fileName: 'tarefas_filtradas.csv',
      columnKeys: colunasParaExportar, // Exporta SOMENTE as colunas atualmente visíveis (sem 'ações')
    });
  };

  // EXPORTAR EXCEL (.xlsx) - Respeita filtros, ordenação e colunas visíveis
  const exportarExcel = () => {
    const colunasVisiveis = obterColunasExportaveis();
    const linhasParaExportar = [];

    // Percorre APENAS as linhas que passaram nos filtros e na ordenação atual
    gridRef.current.api.forEachNodeAfterFilterAndSort((node) => {
      if (node.data) {
        const linhaFormatada = {};
        colunasVisiveis.forEach((col) => {
          // Usa o cabeçalho em Português ("Título", "Status") como nome da coluna no Excel
          linhaFormatada[col.headerName] = node.data[col.field];
        });
        linhasParaExportar.push(linhaFormatada);
      }
    });

    if (linhasParaExportar.length === 0) {
      alert('Não há registros visíveis para exportar.');
      return;
    }

    const worksheet = XLSX.utils.json_to_sheet(linhasParaExportar);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Tarefas');
    XLSX.writeFile(workbook, 'tarefas_filtradas.xlsx')
  }

  // TELA DE LOGIN (Exibida se não houver token JWT)
  if (!token) {
    return (
      <div style={{ maxWidth: 360, margin: '80px auto', fontFamily: 'sans-serif', padding: 20, border: '1px solid #ccc', borderRadius: 0 }}>
        <h2>Login - Fast Zero</h2>
        <form onSubmit={fazerLogin} style={{ display: 'flex', flexDirection: 'column', gap: 12}} >
          <input 
            type='email'
            placeholder='E-mail cadastrado no PostgreSQL'
            value={email}
            onChange={(e) => setEmail(e.target.value)}
            required
            style={{ padding: 8 }}
          />
          <input 
            type='password'
            placeholder='Senha'
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            required
            style={{ padding: 8 }}
          />
          {erroLogin && <span style={{ color: 'red', fontSize: 14 }}>{erroLogin}</span>}
          <button type='submit' style={{ padding: 10, fontWeight: 'bold', cursor: 'pointer' }}>
            Entrar
          </button>
        </form>
      </div>
    );
  }

  // TELA PRINCIPAL COM AG GRID CONECTADO COM O POSTGRESQL
  return (
    <div style={{ padding: '20px', fontFamily: 'sans-serif' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <h2>Minhas Tarefas (PostgreSQL + AG Grid)</h2>
        <button onClick={sair} style={{ padding: '6px 12px', cursor: 'pointer' }}>
          Sair
        </button>
      </div>

      {/* Barra de Ferramentas */}
    
      <div style={{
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
        <button onClick={adicionarLinha} style={{ padding: '8px 14px', cursor: 'pointer', fontWeight: 'bold' }}>
          + Incluir Tarefa
        </button>

        {/*  NOVOS BOTÕES DE EXPORTAÇÃO */}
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
            backgroundColor: '#0d6efd' ,
            color: 'white',
            border: 'none' ,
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


      {/* MENU DROPDOWN COMPACTO DE COLUNAS (v2.0) */}
      <div style={{ position: 'relative', marginLeft: 'auto' }}>
        <buton 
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
          </buton>
            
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
              boxShadow: '0 4px 12px rgba(0,0,0.15)',
              padding: '10px',
              zIndex: 1000,
            }}
            >
            {/* Campo de busca de colunas */ }
            <input 
              type='text'
              placeholder='Buscar coluna...'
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

              {/* Atalhos todas / nenhuma */ }
              <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '8px', fontSize: '12px' }}>
                <button type='button' onClick={() => alternarTodasColunas(true)} style={{ cursor: 'pointer' }}>
                  Marcar Todas
                </button>
                <button type='button' onClick={() => alternarTodasColunas(false)} style={{ cursor: 'pointer' }}>
                  Desmarcar todas
                </button>
              </div>

              {/* Lista rolável filtrada */ }
              <div style={{ maxHeight: '200px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '6px' }}>
                {listaColunas
                  .filter((col) => col.headerName.toLowerCase().includes(buscaColuna.toLowerCase()))
                  .map((col) => (
                    <label key={col.field} style={{ cursor: 'pointer', userSelect: 'none', display: 'flex', alignItems: 'center', gap: '6px'}}>
                      <input
                        type='checkbox'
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

    {/* Grade de dados com Tema Quartz nativo da v36 */}
    <div style={{ height: 500, width: '100%' }}>
      <AgGridReact 
        ref={gridRef}
        theme={themeQuartz}
        rowData={rowData}
        columnDefs={columnDefs}
        defaultColDef={defaultColDef}
        onCellValueChanged={aoEditarCelula}
        undoRedoCellEditing={true}
        undoRedoCellEditingLimit={20}
        // NOVO: Ativa checkboxes de seleção múltipla na sintaxe v33+
        rowSelection={{ mode: 'multiRow'}}
        onSelectionChanged={(event) => setQtdSelecionados(event.api.getSelectedRows().length)}
        onGridReady={atualizarListaColunas}
      />
    </div>  
  </div>
  );
}
export default App;
