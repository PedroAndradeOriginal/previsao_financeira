# 📊 Previsão Financeira

Sistema web para processamento e conversão de cronogramas físicos em projeção financeira automática, com base em matriz EAP (Atualizar Base sempre que subir revisão da EAP).

Desenvolvido em HTML + Bootstrap + JavaScript (SheetJS).

---

## 🚀 Funcionalidades

- ✅ Upload de arquivos `.xlsx`, `.xls` e `.xlsm`
- ✅ Preservação de macros
- ✅ Conversão automática de horas (ex: `35,40h`, `12,5h`, `8h`)
- ✅ Geração de duas abas:
  - **Percentual**
  - **Financeiro**
- ✅ Correspondência automática de códigos EAP
- ✅ Aplicação automática de formatação (datas, percentual, moeda)
- ✅ Limpeza automática de períodos quando valor da EAP = 0
- ✅ Barra de progresso
- ✅ Botão de cancelamento

---

## 📂 Estrutura do Projeto

previsao-financeira/
│
├── index.html
├── js/
│ └── app.js
├── base/
│ └── Base_EAP.xlsx
└── README.md

---

## 📘 Requisitos do Arquivo de Cronograma

O arquivo enviado deve:

- Estar no formato `.xlsx`, `.xls` ou `.xlsm`
- Conter os dados na **primeira aba**
- Coluna **J** → Código EPC12-EAP
- Coluna **K** → Remaining Units
- Colunas **O até FL** → Distribuição por período

### Formatos Aceitos

O sistema converte automaticamente:

| Entrada | Interpretado como |
|----------|------------------|
| 35,40h | 35.40 |
| 12,5h | 12.5 |
| 8h | 8 |
| 1.234,56 | 1234.56 |

---

## 📂 Requisitos da Base EAP

Arquivo: `Base_EAP.xlsx`

Deve conter:

- Aba chamada **Matriz**
- Coluna A → Código EAP
- Coluna B → Valor correspondente

O sistema faz a correspondência:

Cronograma coluna J
↓
Matriz coluna A
↓
Retorna valor da coluna B

---

## 📊 Aba Gerada: Percentual

- Converte valores por período em percentual baseado na coluna K
- Datas formatadas automaticamente
- Percentual aplicado nas colunas O–FL
- Filtro automático ativado

---

## 💰 Aba Gerada: Financeiro

- Cria coluna K com valor correspondente da EAP
- Converte percentual em valor monetário
- Se valor da EAP = 0 → limpa colunas P–FL
- Formatação monetária automática
- Filtro automático ativado

---

## 🌍 Execução Local

Recomendado rodar via servidor local.

### Opção 1 – VS Code

Instale extensão **Live Server** e execute:

Open with Live Server

### Opção 2 – Node

npx serve .

---

## 🌐 Deploy

O sistema pode ser hospedado via **GitHub Pages**.

Após subir os arquivos:

1. Vá em Settings
2. Clique em Pages
3. Selecione branch `main`
4. Root folder `/`

---

## 🧠 Tecnologias Utilizadas

- HTML5
- Bootstrap 5
- JavaScript Vanilla
- SheetJS (xlsx.js)

---

## 🔐 Observações Técnicas

- O processamento ocorre totalmente no navegador.
- Nenhum dado é enviado para servidor.
- Compatível com arquivos habilitados para macro (.xlsm).
- As macros são preservadas, mas não executadas pelo sistema.

---

## 📈 Possíveis Evoluções

- Geração automática de S-Curve
- Relatório de divergências EAP
- Upload dinâmico da Base EAP
- Backend Node.js
- Autenticação
- Versão SaaS

---

## 👨‍💻 Autor

Pedro Andrade  
Engenharia & Planejamento
