# Excel para SQL

Converte planilhas Excel (`.xlsx` / `.xls`) em comandos SQL `INSERT` ou `UPDATE`, direto no navegador. Nada é enviado para servidor: a planilha é lida e convertida localmente na sua máquina.

## Como usar

1. Abra o `index.html` no navegador (ou publique o repositório com GitHub Pages).
2. No cartão **INSERT** ou **UPDATE**, arraste uma ou mais planilhas para a área pontilhada, ou clique nela para escolher os arquivos.
3. Para cada aba de cada planilha, aparece dentro do próprio cartão uma linha com o nome do arquivo `.sql` e o botão **Baixar**.
4. **Limpar dados** remove os resultados da tela.

## Formato da planilha

- A **primeira linha** é o cabeçalho e define os nomes das colunas.
- Cada **aba** vira uma tabela (o nome da aba é o nome da tabela).
- Linhas totalmente vazias são ignoradas; células vazias viram `NULL`.
- No **UPDATE**, a **primeira e a segunda colunas** formam a chave (`WHERE coluna1 = ... AND coluna2 = ...`) e as demais entram no `SET`. Por isso a planilha precisa ter pelo menos 3 colunas.

Nomes de abas e de colunas são ajustados para identificadores seguros: sem acentos, e espaços ou símbolos viram `_` (`Nome Completo` → `Nome_Completo`). Palavras reservadas do banco (como `order` ou `group`) não são tratadas, então renomeie essas colunas na planilha.

### Exemplo

Aba `clientes`:

| empresa | matricula | Nome Completo | cidade |
|---------|-----------|---------------|--------|
| 10      | 001       |               | Recife |
| 10      | 002       | Ana           |        |

INSERT gerado:

```sql
INSERT INTO clientes (empresa, matricula, Nome_Completo, cidade) VALUES ('10', '001', NULL, 'Recife');
INSERT INTO clientes (empresa, matricula, Nome_Completo, cidade) VALUES ('10', '002', 'Ana', NULL);
```

UPDATE gerado:

```sql
UPDATE clientes SET Nome_Completo = NULL, cidade = 'Recife' WHERE empresa = '10' AND matricula = '001';
UPDATE clientes SET Nome_Completo = 'Ana', cidade = NULL WHERE empresa = '10' AND matricula = '002';
```

## Validações e avisos

- Planilha vazia ou só com cabeçalho: mostra erro indicando arquivo e aba.
- Cabeçalhos repetidos (ignorando maiúsculas/minúsculas): mostra erro.
- UPDATE com menos de 3 colunas (sem coluna de valor para atualizar): mostra erro.
- UPDATE com alguma das duas colunas-chave vazia em uma linha: a linha é ignorada, e o aviso informa o número dela na planilha e qual chave estava vazia. As demais linhas continuam sendo geradas.
- Um problema em uma aba não impede o processamento das outras.
- Arquivos que não sejam `.xlsx` ou `.xls` são ignorados com um aviso.

## Configurações (topo do `script.js`)

| Constante | Padrão | O que faz |
|-----------|--------|-----------|
| `QUOTE_ALL_VALUES` | `true` | `true`: todos os valores entre aspas (preserva zeros à esquerda, como CPF e CEP). `false`: números sem zero à esquerda ficam sem aspas. |
| `REMOVE_ACCENTS` | `true` | `true`: remove acentos e cedilha dos valores no SQL (`café` → `cafe`). `false`: mantém o texto como está na planilha. |
| `UPDATE_KEY_COLUMNS` | `2` | Quantas colunas, a partir da primeira, formam a chave do UPDATE (ligadas por `AND`). Use `1` para voltar a usar só a primeira coluna. |

## Limitações conhecidas

- Os valores são lidos como aparecem na planilha (formatados), então datas saem no formato exibido no Excel, que pode não ser aceito pelo seu banco.
- O SQL não é específico de um banco: não há tratamento de escape de barra invertida (`\`) como no MySQL.
- Apenas a conversão para `INSERT` e `UPDATE` está disponível.

## Tecnologias

HTML, CSS e JavaScript puro, com [SheetJS](https://sheetjs.com/) para ler as planilhas.

## Próximos passos

- Escolher a coluna-chave do UPDATE pela interface.
- Opção de dialeto (MySQL, PostgreSQL, SQL Server) para datas e escape.
- Pré-visualização do SQL antes de baixar.
- Suporte a CSV.

---

Desenvolvido por [Jessica Pontes](https://github.com/JessicaLPontes).
