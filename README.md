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
- No **UPDATE**, a **primeira coluna** é a chave do `WHERE` e as demais entram no `SET`.

Nomes de abas e de colunas são ajustados para identificadores seguros: sem acentos, e espaços ou símbolos viram `_` (`Nome Completo` → `Nome_Completo`). Palavras reservadas do banco (como `order` ou `group`) não são tratadas, então renomeie essas colunas na planilha.

### Exemplo

Aba `clientes`:

| id | Nome Completo | cidade |
|----|---------------|--------|
| 1  |               | Recife |
| 2  | Ana           |        |

INSERT gerado:

```sql
INSERT INTO clientes (id, Nome_Completo, cidade) VALUES ('1', NULL, 'Recife');
INSERT INTO clientes (id, Nome_Completo, cidade) VALUES ('2', 'Ana', NULL);
```

UPDATE gerado:

```sql
UPDATE clientes SET Nome_Completo = NULL, cidade = 'Recife' WHERE id = '1';
UPDATE clientes SET Nome_Completo = 'Ana', cidade = NULL WHERE id = '2';
```

## Validações e avisos

- Planilha vazia ou só com cabeçalho: mostra erro indicando arquivo e aba.
- Cabeçalhos repetidos (ignorando maiúsculas/minúsculas): mostra erro.
- UPDATE sem coluna de valor (só a chave): mostra erro.
- UPDATE com chave vazia em alguma linha: a linha é ignorada e o aviso informa o número dela na planilha. As demais linhas continuam sendo geradas.
- Um problema em uma aba não impede o processamento das outras.
- Arquivos que não sejam `.xlsx` ou `.xls` são ignorados com um aviso.

## Configurações (topo do `script.js`)

| Constante | Padrão | O que faz |
|-----------|--------|-----------|
| `QUOTE_ALL_VALUES` | `true` | `true`: todos os valores entre aspas (preserva zeros à esquerda, como CPF e CEP). `false`: números sem zero à esquerda ficam sem aspas. |
| `REMOVE_ACCENTS` | `true` | `true`: remove acentos e cedilha dos valores no SQL (`café` → `cafe`). `false`: mantém o texto como está na planilha. |
| `KEY_COLUMN_INDEX` | `0` | Posição da coluna-chave do UPDATE (0 = primeira coluna). |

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
