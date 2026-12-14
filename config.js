/*
 * CONFIGURAÇÃO DO SUPLEMENTO — Chamados Expansão RIO
 * Este é o único arquivo que normalmente precisa ser editado.
 */
window.CHAMADOS_CONFIG = {

  // Analistas. Vazio = a interface usa os nomes que aparecem na coluna "Responsável" da planilha
  // (nenhum nome ou e-mail fica publicado no site).
  // Só é preciso preencher se o login automático pela conta Microsoft for configurado. Exemplo:
  //   { nome: "Nome como está na coluna Responsável", email: "nome@empresa.com" }
  analistas: [],

  // true  = só abre para quem for reconhecido pelo login (exige o login automático configurado pelo TI)
  // false = se o login automático não estiver disponível, o analista escolhe o próprio nome na entrada
  exigirLogin: false,

  // Nomes das tabelas do Excel (Design da Tabela > Nome da Tabela)
  tabelas: {
    ativos: "tbChamados",
    historico: "tbHistorico",
    categorias: "tbCategorias"
  },

  // Ordem das colunas do Kanban. Status que aparecerem na planilha e não estiverem aqui
  // entram automaticamente no final.
  status: ["Em aberto", "Em backlog", "Em andamento", "Pendente", "Concluído", "Cancelado"],

  // Mesmo prazo usado pela macro de arquivamento (dias após "Encerrado em")
  diasArquivamento: 3,

  // Padrão do ID gerado para chamados sem ID (mesmo da macro: ADR + 4 dígitos)
  prefixoID: "ADR",
  digitosID: 4,

  // Verificação periódica, além da atualização automática por eventos (segundos)
  atualizarACada: 60
};
