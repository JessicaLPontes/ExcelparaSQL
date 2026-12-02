// ---------------------------------------------------------------------------
// Configurações
// ---------------------------------------------------------------------------

// true  -> todos os valores entram entre aspas ('123'), como na versão original
//          (preserva zeros à esquerda, ex.: CPF, CEP, telefone).
// false -> valores que parecem número (sem zero à esquerda) entram sem aspas.
const QUOTE_ALL_VALUES = true;

// true  -> remove acentos e cedilha dos valores no SQL (café -> cafe,
//          ação -> acao). Nomes de tabela e coluna sempre saem sem acento.
// false -> mantém os valores exatamente como estão na planilha.
const REMOVE_ACCENTS = true;

// Quantas colunas, contadas a partir da primeira, formam a chave do UPDATE
// (WHERE col1 = ... AND col2 = ...). As demais colunas entram no SET.
// Com 2: primeira e segunda colunas são a chave. Com 1: só a primeira.
const UPDATE_KEY_COLUMNS = 2;

// ---------------------------------------------------------------------------
// Tema e limpeza (interface)
// ---------------------------------------------------------------------------

const generatedUrls = [];

document.addEventListener("DOMContentLoaded", function () {
    const body = document.body;
    const themeToggle = document.getElementById("theme-toggle").querySelector("i");

    // Aplicar o tema salvo ao carregar a página
    let savedTheme = null;
    try {
        savedTheme = localStorage.getItem("theme");
    } catch (e) { /* localStorage indisponível: segue com o tema claro */ }

    if (savedTheme === "dark") {
        body.classList.add("dark-mode");
        themeToggle.classList.remove("fa-sun");
        themeToggle.classList.add("fa-moon");
    } else {
        body.classList.remove("dark-mode");
        themeToggle.classList.remove("fa-moon");
        themeToggle.classList.add("fa-sun");
    }

    // Alternar entre modo escuro e claro
    window.toggleTheme = function () {
        body.classList.toggle("dark-mode");
        const isDark = body.classList.contains("dark-mode");

        try {
            localStorage.setItem("theme", isDark ? "dark" : "light");
        } catch (e) { /* ignora */ }

        themeToggle.classList.toggle("fa-moon", isDark);
        themeToggle.classList.toggle("fa-sun", !isDark);
    };

    // Limpar arquivos e resultados
    window.clearFiles = function () {
        document.getElementById("insert-input").value = "";
        document.getElementById("update-input").value = "";
        document.getElementById("insert-sql-links").innerHTML = "";
        document.getElementById("update-sql-links").innerHTML = "";
        generatedUrls.splice(0).forEach(url => URL.revokeObjectURL(url));
    };
});

function handleInsertFiles(event) {
    processFiles(event.target.files, 'INSERT');
    // Permite selecionar o mesmo arquivo de novo depois (o "change" só dispara
    // quando o valor do input muda).
    event.target.value = '';
}

function handleUpdateFiles(event) {
    processFiles(event.target.files, 'UPDATE');
    event.target.value = '';
}

// ---------------------------------------------------------------------------
// Arrastar e soltar
// ---------------------------------------------------------------------------

function setupDropzone(zoneId, mode) {
    const zone = document.getElementById(zoneId);
    if (!zone) return;

    ['dragenter', 'dragover'].forEach(type => {
        zone.addEventListener(type, e => {
            e.preventDefault();
            zone.classList.add('is-dragover');
        });
    });

    ['dragleave', 'dragend'].forEach(type => {
        zone.addEventListener(type, () => zone.classList.remove('is-dragover'));
    });

    zone.addEventListener('drop', e => {
        e.preventDefault();
        zone.classList.remove('is-dragover');
        processFiles(e.dataTransfer.files, mode);
    });
}

// Evita que soltar um arquivo fora das áreas faça o navegador abrir o arquivo
['dragover', 'drop'].forEach(type => {
    window.addEventListener(type, e => e.preventDefault());
});

document.addEventListener('DOMContentLoaded', function () {
    setupDropzone('insert-drop', 'INSERT');
    setupDropzone('update-drop', 'UPDATE');

    // Clique para escolher: liga os campos de arquivo aos manipuladores
    const insertInput = document.getElementById('insert-input');
    const updateInput = document.getElementById('update-input');
    if (insertInput) insertInput.addEventListener('change', handleInsertFiles);
    if (updateInput) updateInput.addEventListener('change', handleUpdateFiles);
});

// ---------------------------------------------------------------------------
// Leitura dos arquivos
// ---------------------------------------------------------------------------

function processFiles(fileList, mode) {
    const allFiles = Array.from(fileList || []);

    if (allFiles.length === 0) {
        alert('Por favor, selecione pelo menos um arquivo.');
        return;
    }

    const files = allFiles.filter(f => /\.xlsx?$/i.test(f.name));
    const ignored = allFiles.filter(f => !/\.xlsx?$/i.test(f.name));

    const container = document.getElementById(
        mode === 'INSERT' ? 'insert-sql-links' : 'update-sql-links'
    );
    container.innerHTML = '';

    ignored.forEach(f => {
        appendMessage(container, 'warning',
            `"${f.name}" ignorado: só são aceitos arquivos .xlsx e .xls.`);
    });

    if (files.length === 0) {
        return;
    }

    const processingMsg = document.createElement('p');
    processingMsg.textContent = `Processando arquivos para ${mode}...`;
    processingMsg.classList.add('processing');
    container.appendChild(processingMsg);

    let pending = files.length;
    const finishOne = () => {
        pending -= 1;
        if (pending === 0) {
            processingMsg.remove();
        }
    };

    files.forEach(file => {
        const reader = new FileReader();

        reader.onload = function (e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                processWorkbook(workbook, file, files.length > 1, mode, container);
            } catch (error) {
                console.error(`Erro ao processar ${file.name} para ${mode}:`, error);
                appendMessage(container, 'error',
                    `Erro ao processar "${file.name}": não foi possível ler o arquivo.`);
            } finally {
                finishOne();
            }
        };

        reader.onerror = function () {
            appendMessage(container, 'error', `Erro ao ler o arquivo "${file.name}".`);
            finishOne();
        };

        reader.readAsArrayBuffer(file);
    });
}

function processWorkbook(workbook, file, prefixWithFileName, mode, container) {
    const fileBase = sanitizeIdentifier(file.name.replace(/\.[^.]+$/, ''));

    workbook.SheetNames.forEach(sheetName => {
        const label = `"${file.name}" / aba "${sheetName}"`;

        try {
            const sheet = workbook.Sheets[sheetName];
            // header: 1 devolve matriz de linhas; defval evita "buracos" nas
            // células vazias; blankrows: false descarta linhas totalmente vazias.
            const rows = XLSX.utils.sheet_to_json(sheet, {
                header: 1,
                raw: false,
                defval: '',
                blankrows: false
            });

            const tableName = sanitizeIdentifier(sheetName);
            const result = convertSheet(rows, tableName, mode);

            if (result.sql === '') {
                appendMessage(container, 'error', `${label}: nenhum comando SQL gerado.`);
            } else {
                const blob = new Blob([result.sql], { type: 'text/plain' });
                const url = URL.createObjectURL(blob);
                generatedUrls.push(url);

                const fileName = prefixWithFileName
                    ? `${fileBase}_${tableName}_${mode}.sql`
                    : `${tableName}_${mode}.sql`;

                container.appendChild(createResultRow(url, fileName));
            }

            if (result.skipped.length > 0) {
                const details = result.skipped
                    .slice(0, 10)
                    .map(s => `linha ${s.line}: ${s.reason}`)
                    .join('; ');
                const extra = result.skipped.length > 10
                    ? ` (e mais ${result.skipped.length - 10})`
                    : '';
                appendMessage(container, 'warning',
                    `${label}: ${result.skipped.length} linha(s) ignorada(s) — ${details}${extra}.`);
            }
        } catch (error) {
            console.error(`Erro em ${label}:`, error);
            appendMessage(container, 'error', `${label}: ${error.message}`);
        }
    });
}

// Linha de resultado: ícone + nome do .sql + "Baixar"
function createResultRow(url, fileName) {
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    link.classList.add('result-file');
    link.setAttribute('aria-label', `Baixar ${fileName}`);

    const icon = document.createElement('i');
    icon.className = 'fas fa-file-code';
    icon.setAttribute('aria-hidden', 'true');

    const name = document.createElement('span');
    name.className = 'result-name';
    name.textContent = fileName;

    const action = document.createElement('span');
    action.className = 'result-action';
    action.innerHTML = '<i class="fas fa-download" aria-hidden="true"></i> Baixar';

    link.append(icon, name, action);
    return link;
}

function appendMessage(container, cssClass, text) {
    const p = document.createElement('p');
    p.textContent = text;
    p.classList.add(cssClass);
    container.appendChild(p);
}

// ---------------------------------------------------------------------------
// Conversão (funções puras, fáceis de testar)
// ---------------------------------------------------------------------------

// Transforma um nome qualquer (aba ou cabeçalho) em identificador seguro:
// remove acentos, troca qualquer caractere fora de [A-Za-z0-9_] por "_" e
// garante que não comece com número. Palavras reservadas do seu banco (ex.:
// "order", "group") não são tratadas aqui.
function sanitizeIdentifier(name) {
    let id = String(name)
        .trim()
        .normalize('NFD')
        .replace(/[̀-ͯ]/g, '')
        .replace(/[^A-Za-z0-9_]+/g, '_')
        .replace(/^_+|_+$/g, '');

    if (id === '') {
        id = 'coluna';
    }
    if (/^[0-9]/.test(id)) {
        id = '_' + id;
    }
    return id;
}

// rows: matriz de linhas (primeira linha = cabeçalho).
// Retorna { sql, skipped: [{ line, reason }] }, onde "line" é o número da
// linha na planilha (cabeçalho = 1).
function convertSheet(rows, tableName, mode) {
    if (!rows || rows.length === 0) {
        throw new Error('a planilha está vazia.');
    }
    if (rows.length === 1) {
        throw new Error('a planilha tem apenas o cabeçalho, sem linhas de dados.');
    }

    const headerRow = rows[0];

    // Mantém só as colunas com cabeçalho preenchido
    const columnIndexes = [];
    headerRow.forEach((h, i) => {
        if (String(h).trim() !== '') {
            columnIndexes.push(i);
        }
    });

    if (columnIndexes.length === 0) {
        throw new Error('a primeira linha (cabeçalho) está vazia.');
    }

    const columns = columnIndexes.map(i => sanitizeIdentifier(headerRow[i]));

    // Nomes de coluna não diferenciam maiúsculas/minúsculas na maioria dos bancos
    const lowered = columns.map(c => c.toLowerCase());
    const duplicated = columns.filter((c, i) => lowered.indexOf(lowered[i]) !== i);
    if (duplicated.length > 0) {
        throw new Error(
            `cabeçalhos repetidos (após ajustar os nomes): ${[...new Set(duplicated)].join(', ')}.`
        );
    }

    if (mode === 'UPDATE') {
        if (columns.length <= UPDATE_KEY_COLUMNS) {
            throw new Error(
                `para UPDATE são necessárias pelo menos ${UPDATE_KEY_COLUMNS + 1} colunas ` +
                `(${UPDATE_KEY_COLUMNS} de chave + ao menos 1 valor a atualizar).`
            );
        }
    }

    const commands = [];
    const skipped = [];

    for (let r = 1; r < rows.length; r++) {
        const rawRow = rows[r];
        const values = columnIndexes.map(i => rawRow[i]);
        const line = r + 1;

        if (mode === 'INSERT') {
            commands.push(generateInsertSQL(tableName, columns, values));
        } else {
            const emptyKeys = [];
            for (let k = 0; k < UPDATE_KEY_COLUMNS; k++) {
                const keyValue = values[k];
                if (keyValue === undefined || keyValue === null || String(keyValue).trim() === '') {
                    emptyKeys.push(`"${columns[k]}"`);
                }
            }

            if (emptyKeys.length > 0) {
                skipped.push({
                    line,
                    reason: `coluna(s)-chave vazia(s): ${emptyKeys.join(', ')}`
                });
                continue;
            }
            commands.push(generateUpdateSQL(tableName, columns, values));
        }
    }

    return { sql: commands.join('\n'), skipped };
}

function generateInsertSQL(tableName, columns, values) {
    const formatted = values.map(formatValue).join(', ');
    return `INSERT INTO ${tableName} (${columns.join(', ')}) VALUES (${formatted});`;
}

function generateUpdateSQL(tableName, columns, values) {
    const setClauses = columns
        .slice(UPDATE_KEY_COLUMNS)
        .map((column, i) => `${column} = ${formatValue(values[UPDATE_KEY_COLUMNS + i])}`)
        .join(', ');

    const whereClause = columns
        .slice(0, UPDATE_KEY_COLUMNS)
        .map((column, i) => `${column} = ${formatValue(values[i])}`)
        .join(' AND ');

    return `UPDATE ${tableName} SET ${setClauses} WHERE ${whereClause};`;
}

// Decompõe cada letra acentuada (é -> e + ´) e descarta as marcas de acento.
// Mantém o resto do texto igual (maiúsculas, números, símbolos).
function removeAccents(text) {
    return text.normalize('NFD').replace(/[̀-ͯ]/g, '').normalize('NFC');
}

// Vazio vira NULL; texto tem aspas simples duplicadas. Com QUOTE_ALL_VALUES =
// false, números "puros" (sem zero à esquerda) ficam sem aspas.
function formatValue(value) {
    if (value === undefined || value === null || String(value).trim() === '') {
        return 'NULL';
    }

    let text = String(value).trim();

    if (REMOVE_ACCENTS) {
        text = removeAccents(text);
    }

    if (!QUOTE_ALL_VALUES && /^-?(0|[1-9][0-9]*)(\.[0-9]+)?$/.test(text)) {
        return text;
    }

    return `'${text.replace(/'/g, "''")}'`;
}
