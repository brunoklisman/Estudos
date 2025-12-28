# 🖨️ Impressão Controlada de PDFs

Script Python para controlar a impressão de PDFs página por página com delay configurável, resolvendo problemas de impressoras que engasgam ao imprimir múltiplas páginas.

## ✨ Características

- 📄 **Extração individual de páginas** - Processa e imprime uma página por vez
- 🔢 **Numeração automática** - Adiciona número da página em posição configurável
- ⏱️ **Delay configurável** - Controle o tempo de espera entre impressões
- 🎯 **Múltiplos modos de impressão**:
  - **Ímpares**: 1, 3, 5, 7, 9... (para impressão frente)
  - **Pares**: 2, 4, 6, 8, 10... (para impressão verso)
  - **Todas**: sequencial normal
  - **Custom**: lista personalizada de páginas
- 🪟 **Compatibilidade Windows** - Otimizado para Windows com win32print
- 🧪 **Modo dry-run** - Teste sem imprimir
- 📊 **Feedback visual** - Acompanhe o progresso em tempo real
- 📝 **Log automático** - Registro de todas as impressões realizadas
- ⏸️ **Pausa manual** - Opção de aguardar confirmação entre páginas

## 📋 Requisitos

- Python 3.7+
- Windows (recomendado) ou Linux
- Impressora configurada no sistema

## 🚀 Instalação

### 1. Clone ou baixe os arquivos

```bash
git clone <seu-repositorio>
cd <diretorio-do-projeto>
```

### 2. Instale as dependências

```bash
pip install -r requirements.txt
```

**Dependências instaladas:**
- `PyMuPDF` - Manipulação de PDFs e adição de numeração
- `pywin32` - Impressão no Windows (apenas Windows)

## 📖 Uso

### Sintaxe Básica

```bash
python imprimir_controlado.py <arquivo.pdf> [opções]
```

### Argumentos

| Argumento | Tipo | Padrão | Descrição |
|-----------|------|--------|-----------|
| `arquivo` | obrigatório | - | Caminho para o arquivo PDF |
| `--modo` | opcional | `todas` | Modo de impressão: `impares`, `pares`, `todas`, `custom` |
| `--delay` | opcional | `10` | Delay em segundos entre cada impressão |
| `--paginas` | opcional | - | Lista de páginas para modo custom (ex: "1,3,5,7") |
| `--impressora` | opcional | padrão | Nome da impressora (usa padrão do sistema se omitido) |
| `--numeracao` | opcional | `superior-direito` | Posição da numeração: `superior-direito`, `superior-esquerdo`, `centro-inferior`, `inferior-direito`, `inferior-esquerdo` |
| `--sem-numeracao` | flag | False | Desabilita a numeração das páginas |
| `--dry-run` | flag | False | Simula impressão sem enviar para impressora |
| `--pausar` | flag | False | Aguarda Enter do usuário entre cada página |

## 💡 Exemplos de Uso

### Exemplo 1: Impressão de páginas ímpares com delay de 12 segundos

```bash
python imprimir_controlado.py documento.pdf --modo impares --delay 12
```

**Resultado:** Imprime páginas 1, 3, 5, 7, 9... com 12 segundos de espera entre cada uma.

---

### Exemplo 2: Impressão de páginas pares com numeração central inferior

```bash
python imprimir_controlado.py documento.pdf --modo pares --delay 12 --numeracao centro-inferior
```

**Resultado:** Imprime páginas 2, 4, 6, 8, 10... com numeração no centro inferior de cada página.

---

### Exemplo 3: Impressão de páginas específicas

```bash
python imprimir_controlado.py documento.pdf --modo custom --paginas "1,5,9,13" --delay 15
```

**Resultado:** Imprime apenas as páginas 1, 5, 9 e 13 com 15 segundos de intervalo.

---

### Exemplo 4: Teste sem imprimir (dry-run)

```bash
python imprimir_controlado.py documento.pdf --modo todas --dry-run
```

**Resultado:** Simula todo o processo sem enviar para a impressora. Útil para testar configurações.

---

### Exemplo 5: Impressão com pausa manual

```bash
python imprimir_controlado.py documento.pdf --modo impares --pausar
```

**Resultado:** Aguarda você pressionar Enter antes de cada nova página.

---

### Exemplo 6: Impressão sem numeração em impressora específica

```bash
python imprimir_controlado.py documento.pdf --impressora "HP LaserJet" --sem-numeracao
```

**Resultado:** Imprime sem adicionar números nas páginas usando a impressora especificada.

---

### Exemplo 7: Impressão frente e verso manual

**Passo 1 - Imprimir frentes (ímpares):**
```bash
python imprimir_controlado.py documento.pdf --modo impares --delay 10
```

**Passo 2 - Virar pilha e imprimir versos (pares):**
```bash
python imprimir_controlado.py documento.pdf --modo pares --delay 10
```

**Resultado:** Impressão frente e verso manual perfeita!

## 🎨 Posições de Numeração

A numeração pode ser posicionada em 5 locais diferentes:

```
┌─────────────────────────────┐
│ superior-esquerdo  superior-direito │
│                             │
│                             │
│      centro-inferior        │
│                             │
│ inferior-esquerdo  inferior-direito │
└─────────────────────────────┘
```

## 📊 Saída do Script

### Durante a execução:

```
============================================================
🖨️  IMPRESSÃO CONTROLADA DE PDF
============================================================
📄 Arquivo: documento.pdf
⏱️  Delay: 10 segundos
🎯 Modo: impares
🔢 Numeração: superior-direito
============================================================

📊 Total de páginas no documento: 20

📋 Páginas que serão impressas: 1, 3, 5, 7, 9, 11, 13, 15, 17, 19
📈 Total a imprimir: 10 páginas

⚠️  Pressione Ctrl+C a qualquer momento para cancelar

[1/10] Processando página 1/20...
  ✅ Página 1 enviada para impressão
  ⏳ Aguardando 10 segundos...

[2/10] Processando página 3/20...
  ✅ Página 3 enviada para impressão
  ⏳ Aguardando 10 segundos...

...
```

### Ao finalizar:

```
============================================================
✅ IMPRESSÃO CONCLUÍDA
============================================================
📊 Total de páginas processadas: 10
🧹 Arquivos temporários removidos
📝 Log salvo em: log_impressao_20250128_143022.txt
============================================================
```

## 📝 Log de Impressões

O script gera automaticamente um arquivo de log com todas as impressões:

**Arquivo:** `log_impressao_YYYYMMDD_HHMMSS.txt`

**Conteúdo:**
```
LOG DE IMPRESSÃO
============================================================
Arquivo: C:\Users\Usuario\documento.pdf
Data/Hora: 2025-01-28 14:30:22
Impressora: HP LaserJet Pro
============================================================

Página 1: sucesso - 14:30:25
Página 3: sucesso - 14:30:37
Página 5: sucesso - 14:30:49
...
```

## ⚠️ Solução de Problemas

### Erro: "PyMuPDF não está instalado"

**Solução:**
```bash
pip install pymupdf
```

---

### Erro: "pywin32 não está instalado" (Windows)

**Solução:**
```bash
pip install pywin32
```

---

### Erro: "Impressora não encontrada"

**Solução:** Liste impressoras disponíveis:
```bash
# Windows PowerShell
Get-Printer | Select-Object Name
```

Use o nome exato com `--impressora "Nome Completo da Impressora"`

---

### Problema: Páginas ainda engasgam

**Solução:** Aumente o delay:
```bash
python imprimir_controlado.py documento.pdf --delay 20
```

---

### Problema: Numeração sobrepõe conteúdo

**Solução:** Mude a posição ou desabilite:
```bash
# Tentar outra posição
python imprimir_controlado.py documento.pdf --numeracao centro-inferior

# Ou desabilitar
python imprimir_controlado.py documento.pdf --sem-numeracao
```

## 🔧 Limitações Conhecidas

- Impressão direta funciona melhor no Windows
- Em Linux, pode ser necessário adaptação dos comandos de impressão
- Alguns PDFs protegidos podem não funcionar
- Requer que a impressora esteja corretamente configurada no sistema

## 🛠️ Desenvolvimento Futuro

Possíveis melhorias:

- [ ] Suporte nativo para Linux (CUPS)
- [ ] Interface gráfica (GUI)
- [ ] Visualização prévia das páginas
- [ ] Configuração de qualidade de impressão
- [ ] Suporte para impressão colorida/P&B
- [ ] Múltiplos PDFs em batch

## 📄 Licença

Este projeto é fornecido "como está" para uso livre.

## 🤝 Contribuições

Sugestões e melhorias são bem-vindas! Abra uma issue ou pull request.

## 👤 Autor

Desenvolvido para resolver problemas de impressoras que engasgam com múltiplas páginas.

---

**Dica:** Para impressão frente e verso manual perfeita, use:
1. `--modo impares` para imprimir todas as frentes
2. Vire a pilha de papéis
3. `--modo pares` para imprimir todos os versos

Assim você evita engasgamentos e tem controle total do processo! 🎯
