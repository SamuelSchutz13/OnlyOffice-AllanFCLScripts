/* =====================================================================
   MONEYBALL FM27 - MACROS PARA ONLYOFFICE (substituem os macros VBA)
   ---------------------------------------------------------------------
   Como instalar:
     1. Abra a planilha no OnlyOffice.
     2. Aba "Exibir" (ou "Plugins", em versões antigas) -> "Macros".
     3. Para cada bloco abaixo: clique em "Novo", renomeie o macro com o
        nome indicado, apague o código padrão e cole o bloco inteiro
        (do "(function" até o "})();").
     4. Feche a janela e salve o arquivo como .xlsx (o OnlyOffice guarda
        os macros JS dentro do arquivo).

   Como ligar aos botões:
     Clique com o botão direito em cada botão -> "Atribuir macro" ->
     escolha o macro correspondente:
       - Botões "Ajuste_Linhas"                      -> Ajuste_Linhas
       - Botões Goleiros / Defensores / Meias /
         Avançados / Overall / Ajustes_TEstatisticas -> Converter_xG_xA
       - Botão "Limpa_TEstatisticas"                 -> Limpa_TEstatisticas

   Configure também: Arquivo -> Configurações avançadas ->
   Configurações regionais = Português (Brasil).
   ===================================================================== */

/* ---------------------------------------------------------------------
   MACRO 1 - nome: Ajuste_Linhas
   Deixa as linhas 2 a 1001 da aba atual com altura 25.
   --------------------------------------------------------------------- */
(function () {
    var sheet = Api.GetActiveSheet();
    sheet.GetRange("A2:A1001").SetRowHeight(25);
    sheet.GetRange("A1").Select();
})();

/* ---------------------------------------------------------------------
   MACRO 2 - nome: Converter_xG_xA
   Na aba atual, acha as colunas pelo CABEÇALHO (linha 1):
     xG, xA, xGD, "Golos Esperados (xG)", "Assistências esperadas"
   e converte os textos importados do FM ("3.43") em números de verdade.
   Células com fórmula e valores como "-" são ignorados.
   Funciona em qualquer aba, mesmo se as colunas mudarem de lugar.
   --------------------------------------------------------------------- */
(function () {
    var sheet = Api.GetActiveSheet();
    var HEADERS = ["xg", "xa", "xgd", "golos esperados (xg)", "assistências esperadas"];
    var MAX_COL = 300;   // procura cabeçalhos até a coluna KN
    var MAX_ROW = 1001;  // converte até a linha 1001
    var NUM = /^\s*-?\d+([.,]\d+)?\s*$/;

    for (var c = 0; c < MAX_COL; c++) {
        var header = String(sheet.GetRangeByNumber(0, c).GetValue() || "").trim().toLowerCase();
        if (HEADERS.indexOf(header) === -1) continue;

        for (var r = 1; r < MAX_ROW; r++) {
            var cell = sheet.GetRangeByNumber(r, c);
            var v = cell.GetValue();
            if (v === null || v === undefined || v === "") continue;
            v = String(v);
            if (!NUM.test(v)) continue;

            var f = cell.GetFormula();
            if (typeof f === "string" && f.charAt(0) === "=") continue; // não mexe em fórmulas

            cell.SetValue(parseFloat(v.trim().replace(",", ".")));
        }
    }
    sheet.GetRange("A1").Select();
})();

/* ---------------------------------------------------------------------
   MACRO 3 - nome: Limpa_TEstatisticas
   Na aba "📊Time Estatísticas": apaga os jogadores colados em BK2:CV12
   e limpa a área BK13:CW44 (mesmo efeito do macro VBA original).
   Mantém a formatação; só apaga o conteúdo.
   --------------------------------------------------------------------- */
(function () {
    var sheet = Api.GetSheet("📊Time Estatísticas") || Api.GetActiveSheet();
    sheet.GetRange("BK2:CV12").ClearContents();
    sheet.GetRange("BK13:CW44").ClearContents();
    sheet.GetRange("A1").Select();
})();
