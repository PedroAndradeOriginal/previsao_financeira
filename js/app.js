let processamentoCancelado = false;
let leitorAtual = null;

// ===============================
// NORMALIZAÇÃO NUMÉRICA ROBUSTA
// ===============================

function normalizarNumero(valor) {
  if (valor === null || valor === undefined) return null;

  if (typeof valor === "number") return valor;

  if (typeof valor === "string") {
    let v = valor.trim();

    if (v === "") return null;

    // Remove qualquer letra (h, etc)
    v = v.replace(/[a-zA-Z]/g, "");

    // Remove espaços
    v = v.replace(/\s/g, "");

    // Formato brasileiro 1.234,56
    if (v.includes(",") && v.includes(".")) {
      if (v.lastIndexOf(",") > v.lastIndexOf(".")) {
        v = v.replace(/\./g, "").replace(",", ".");
      } else {
        v = v.replace(/,/g, "");
      }
    }
    // Apenas vírgula
    else if (v.includes(",")) {
      v = v.replace(",", ".");
    }

    let numero = parseFloat(v);

    if (!isNaN(numero)) return numero;
  }

  return null;
}

// ===============================
// FUNÇÕES AUXILIARES
// ===============================

function atualizarBarra(valor, texto) {
  const progressBar = document.getElementById("progressBar");
  let porcentagem = Math.min(Math.round(valor), 100);
  progressBar.style.width = porcentagem + "%";
  progressBar.innerText = texto || porcentagem + "%";
}

function esperarUI() {
  return new Promise((resolve) => setTimeout(resolve, 1));
}

function cancelarProcessamento() {
  processamentoCancelado = true;

  if (leitorAtual) {
    try {
      leitorAtual.abort();
    } catch (e) {}
  }

  atualizarBarra(0, "Cancelado");

  document.getElementById("btnProcessar").disabled = false;
  document.getElementById("btnCancelar").disabled = true;
}

function colLetra(index) {
  let s = "";
  while (index >= 0) {
    s = String.fromCharCode((index % 26) + 65) + s;
    index = Math.floor(index / 26) - 1;
  }
  return s;
}

function aplicarFormato(ws, colInicio, colFim, linhaInicio, linhaFim, formato) {
  for (let r = linhaInicio; r <= linhaFim; r++) {
    for (let c = colInicio; c <= colFim; c++) {
      let cellRef = colLetra(c) + (r + 1);
      if (ws[cellRef]) {
        ws[cellRef].z = formato;
      }
    }
  }
}

// ===============================
// PROCESSAMENTO PRINCIPAL
// ===============================

async function processarArquivo() {
  processamentoCancelado = false;

  const input = document.getElementById("excelFile");
  const btnProcessar = document.getElementById("btnProcessar");
  const btnCancelar = document.getElementById("btnCancelar");

  if (!input.files[0]) {
    alert("Selecione um arquivo!");
    return;
  }

  btnProcessar.disabled = true;
  btnCancelar.disabled = false;

  atualizarBarra(5, "Iniciando...");

  const file = input.files[0];
  const extensao = file.name.split(".").pop().toLowerCase();

  leitorAtual = new FileReader();

  leitorAtual.onload = async function (e) {
    const data = new Uint8Array(e.target.result);

    const workbook = XLSX.read(data, {
      type: "array",
      bookVBA: true,
    });

    atualizarBarra(15, "Lendo planilha...");

    const primeiraAba = workbook.Sheets[workbook.SheetNames[0]];
    const percentualData = XLSX.utils.sheet_to_json(primeiraAba, { header: 1 });

    // ==========================
    // CARREGAR BASE EAP
    // ==========================

    atualizarBarra(25, "Carregando Base EAP...");

    const baseResponse = await fetch("base/Base_EAP.xlsx");
    const baseArray = await baseResponse.arrayBuffer();
    const baseWorkbook = XLSX.read(baseArray, { type: "array" });

    const matrizSheet = baseWorkbook.Sheets["Matriz"];
    const matrizData = XLSX.utils.sheet_to_json(matrizSheet, { header: 1 });

    let mapaEAP = {};

    for (let i = 1; i < matrizData.length; i++) {
      let chave = matrizData[i][0];
      let valor = normalizarNumero(matrizData[i][1]);

      if (chave) {
        mapaEAP[chave.toString().trim()] = valor || 0;
      }
    }

    // ==========================
    // ABA PERCENTUAL
    // ==========================

    atualizarBarra(40, "Processando Percentual...");

    for (let row = 1; row < percentualData.length; row++) {
      if (processamentoCancelado) return;

      let remainingUnits = normalizarNumero(percentualData[row][10]);

      if (!remainingUnits || remainingUnits == 0) continue;

      percentualData[row][10] = remainingUnits; // garante número

      for (let col = 14; col <= 167; col++) {
        let valor = normalizarNumero(percentualData[row][col]);

        if (valor !== null) {
          percentualData[row][col] = valor / remainingUnits;
        }
      }

      if (row % 20 === 0) {
        atualizarBarra(50, `Percentual linha ${row}`);
        await esperarUI();
      }
    }

    // ==========================
    // ABA FINANCEIRA
    // ==========================

    atualizarBarra(60, "Criando Financeira...");

    let financeiraData = JSON.parse(JSON.stringify(percentualData));

    financeiraData.forEach((row, i) => {
      if (i === 0) {
        row.splice(10, 0, "Valor Matriz");
      } else {
        let codigoJ = row[9];
        let valorCorrespondente = 0;

        if (codigoJ) {
          let chaveBusca = codigoJ.toString().trim();
          valorCorrespondente = mapaEAP[chaveBusca] || 0;
        }

        row.splice(10, 0, valorCorrespondente);
      }
    });

    atualizarBarra(75, "Convertendo valores...");

    for (let row = 1; row < financeiraData.length; row++) {
      let valorBase = normalizarNumero(financeiraData[row][10]);

      // REGRA: se K = 0 limpar P até FL
      if (!valorBase || valorBase == 0) {
        for (let col = 15; col <= 167; col++) {
          financeiraData[row][col] = "";
        }

        continue;
      }

      for (let col = 15; col <= 166; col++) {
        let percentual = normalizarNumero(financeiraData[row][col]);

        if (percentual !== null) {
          financeiraData[row][col] = percentual * valorBase;
        }
      }
    }

    // ==========================
    // GERAR SHEETS
    // ==========================

    let wsPercentual = XLSX.utils.aoa_to_sheet(percentualData);
    let wsFinanceiro = XLSX.utils.aoa_to_sheet(financeiraData);

    let totalLinhas = percentualData.length - 1;

    // Percentual
    aplicarFormato(wsPercentual, 11, 12, 1, totalLinhas, "dd/mm/yyyy");
    aplicarFormato(wsPercentual, 14, 167, 0, 0, "dd/mm/yyyy");
    aplicarFormato(wsPercentual, 14, 167, 1, 548, "0.00%");

    wsPercentual["!autofilter"] = {
      ref: `A1:${colLetra(167)}${totalLinhas + 1}`,
    };

    // Financeiro
    aplicarFormato(wsFinanceiro, 12, 13, 1, totalLinhas, "dd/mm/yyyy");
    aplicarFormato(wsFinanceiro, 15, 167, 0, 0, "dd/mm/yyyy");
    aplicarFormato(wsFinanceiro, 10, 10, 1, totalLinhas, "R$ #,##0.00");
    aplicarFormato(wsFinanceiro, 15, 166, 1, 548, "R$ #,##0.00");

    wsFinanceiro["!autofilter"] = {
      ref: `A1:${colLetra(167)}${totalLinhas + 1}`,
    };

    atualizarBarra(100, "Concluído");

    let newWorkbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(newWorkbook, wsPercentual, "Percentual");
    XLSX.utils.book_append_sheet(newWorkbook, wsFinanceiro, "Financeiro");

    XLSX.writeFile(newWorkbook, "Previsao_Financeira_Processado." + extensao, {
      bookType: extensao,
      bookVBA: true,
    });

    btnProcessar.disabled = false;
    btnCancelar.disabled = true;
  };

  leitorAtual.readAsArrayBuffer(file);
}
