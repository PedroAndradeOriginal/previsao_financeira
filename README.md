# 📊 Previsão Financeira

<p align="center">
Sistema web para processamento e conversão de <strong>cronogramas físicos em projeção financeira automática</strong>, 
com base em matriz EAP.
</p>

<p align="center">
🔗 <a href="https://pedroandradeoriginal.github.io/previsao_financeira/" target="_blank">
Acessar Sistema Online
</a>
</p>

---

## 📌 Sobre o Projeto

Aplicação desenvolvida para transformar cronogramas físicos em projeção financeira estruturada, utilizando correspondência automática com base EAP.

⚠️ Atualizar a Base sempre que subir revisão da EAP.

Desenvolvido em **HTML + Bootstrap + JavaScript (SheetJS)**.

---

## 🚀 Funcionalidades

- ✅ Upload de arquivos `.xlsx`, `.xls` e `.xlsm`
- ✅ Preservação de macros
- ✅ Conversão automática de horas (ex: `35,40h`, `12,5h`, `8h`)
- ✅ Geração automática de duas abas:
  - **Percentual**
  - **Financeiro**
- ✅ Correspondência automática de códigos EAP
- ✅ Aplicação automática de formatação (datas, percentual, moeda)
- ✅ Limpeza automática de períodos quando valor da EAP = 0
- ✅ Barra de progresso
- ✅ Botão de cancelamento

---

## 📂 Estrutura do Projeto

```bash
previsao_financeira/
│
├── index.html
├── js/
│   └── app.js
├── base/
│   └── Base_EAP.xlsx
└── README.md
