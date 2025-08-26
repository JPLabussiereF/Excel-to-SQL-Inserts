# Excel → SQL Inserts

Aplicação web que converte arquivos Excel (.xlsx, .xls) e CSV em comandos SQL INSERT para diferentes dialetos de banco de dados.

## Como Funciona

A aplicação permite que você:

1. **Configure sua tabela**: Define o nome da tabela e as colunas que deseja importar
2. **Mapeie colunas**: Opcionalmente, mapeie nomes de colunas do Excel para nomes diferentes no banco
3. **Escolha o dialeto SQL**: MySQL, PostgreSQL, Oracle ou SQLite
4. **Faça upload do arquivo**: Arquivos .xlsx, .xls ou .csv
5. **Gere os comandos**: A aplicação processa os dados e gera comandos INSERT otimizados

## Como Usar Localmente

1. Baixe todos os arquivos (`index.html`, `styles.css`, `app.js`, `README.md`)
2. Abra o arquivo `index.html` diretamente no seu navegador
3. Não é necessário servidor web - a aplicação roda completamente no cliente

## Recursos

### Dialetos SQL Suportados
- **MySQL**: Usa `backticks` para identificadores, INSERT em lotes
- **PostgreSQL**: Usa "aspas duplas" para identificadores, INSERT em lotes  
- **Oracle**: Identificadores em UPPERCASE, usa TO_DATE para datas, INSERTs individuais por padrão
- **SQLite**: Usa "aspas duplas" para identificadores, INSERT em lotes

### Processamento de Dados
- **Detecção automática de tipos**: Números, datas e strings
- **Tratamento de nulos**: Células vazias viram `NULL`
- **Escape de caracteres**: Aspas simples são escapadas adequadamente
- **Formatação de datas**: Converte para formato `YYYY-MM-DD` (Oracle usa `TO_DATE`)
- **Performance otimizada**: Processa até 50.000+ linhas com batching

### Funcionalidades da Interface
- **Mapeamento de colunas**: Renomeie colunas do Excel para o banco
- **Pré-visualização**: Veja as primeiras 10 linhas antes de gerar
- **Validação**: Impede erros comuns antes do processamento
- **Status detalhado**: Mostra avisos sobre colunas não encontradas, conversões, etc.
- **Download direto**: Gera arquivo .txt com os comandos prontos

## Limitações Conhecidas

1. **Tipos de dados**: A detecção de tipos é básica - apenas texto, número e data
2. **Datas complexas**: Formatos de data muito específicos podem não ser detectados
3. **Arquivos muito grandes**: Embora suporte 50k+ linhas, arquivos extremamente grandes podem causar lentidão
4. **Navegadores antigos**: Requer navegadores modernos com suporte a FileReader API
5. **Encoding**: Assume UTF-8 para caracteres especiais

## Dialetos Suportados

Atualmente suportamos apenas:
- MySQL 5.7+
- PostgreSQL 9.5+  
- Oracle 11g+
- SQLite 3.x

## Estrutura dos Arquivos

```
├── index.html      # Interface principal
├── styles.css      # Estilos e responsividade  
├── app.js         # Lógica da aplicação
└── README.md      # Este arquivo
```

## Dependências Externas

A aplicação usa CDNs para:
- **SheetJS (xlsx)**: Leitura de arquivos Excel
- **FileSaver.js**: Download de arquivos