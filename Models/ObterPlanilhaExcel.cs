using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Office.Y2022.FeaturePropertyBag;
using DocumentFormat.OpenXml.Spreadsheet;

namespace metanoia.Models
{
    public class ObterPlanilhaExcel
    {
        public static DataTable DadosDoExcel(string filePath)
        {
            using (var workbook = new XLWorkbook(filePath))
            {
                var worksheet = workbook.Worksheet(1); // pega a primeira planilha

                // Pega a linha 5 da planilha para os cabeçalhos
                var linhaDoCabecalho = worksheet.Row(5);
                var dataTable = new DataTable();
                var nomesDaColuna = new HashSet<string>();


                // Adiciona colunas ao DataTable com base nos cabeçalhos da linha 5.
                // Itera sobre um número fixo de células para garantir que todos os cabeçalhos sejam lidos.
                // Assumindo que os cabeçalhos vão da coluna 1 até a coluna 118(baseada nas colunas que a Planilha excel tem).
                for (int contador = 1; contador <= 18; contador++) // Colunas de 1 a 18.
                {
                    var celula = linhaDoCabecalho.Cell(contador);
                    string nomeDaColuna = celula.Value.ToString().Trim();

                    //Se o nome da coluna estiver vazio, tenta usar um nome padrão ou pular 
                    if (string.IsNullOrEmpty(nomeDaColuna))
                    {
                        nomeDaColuna = $"Coluna - {contador}"; // padrão para colunas sem cabeçalho.
                    }
                    int count = 1;
                    string colunaNomeOriginal = nomeDaColuna;
                    while (nomesDaColuna.Contains(nomeDaColuna))
                    {
                        nomeDaColuna = $"{colunaNomeOriginal}_{count++}";
                    }
                    dataTable.Columns.Add(nomeDaColuna);
                    nomesDaColuna.Add(nomeDaColuna);
                }

                // Lê os dados a partir da linha 6 (após os cabeçalhos).
                // Usamos worksheet.Rows() para garantir que estamos iterando sobre todas as linhas da planilha

                var linhasDeDados = worksheet.Rows().Skip(5); // pulando as primeiras 5 linhas da Planilha Excel

                foreach (var linha in linhasDeDados)
                {
                    // Verifica se a linha está completamente vazia antes de processar
                    if (linha.IsEmpty())
                    {
                        continue;
                    }

                    var valores = new object[dataTable.Columns.Count];

                    // Itera sobre o número de colunas que o DataTable possui (baseado nos cabeçalhos)
                    for (int i = 0; i < dataTable.Columns.Count; i++)
                    {
                        // Tentar obter o valor da célula na coluna 'i + 1' (ClosedXML é a base para colunas)
                        // Se a célula não existir ou estiver vazia, usa string vazia
                        valores[i] = linha.Cell(i + 1).Value.ToString() ?? "";
                    }


                    // Só adiciona a linha se pelo menos o primeiro campo (ID) não estiver vazio.
                    // E se a linha não for composta apenas de valores vazios(para evitar linhas em branco no meio da planilha)
                    if (valores.Length > 0 && !string.IsNullOrEmpty(valores[0]?.ToString()) && valores.Any(v => !string.IsNullOrEmpty(v?.ToString())))
                    {
                        dataTable.Rows.Add(valores);
                    }
                }

                return dataTable;
            }
        }
    }
}