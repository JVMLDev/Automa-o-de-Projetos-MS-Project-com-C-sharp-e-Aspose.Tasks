using DocumentFormat.OpenXml.Spreadsheet;
using metanoia.Models;
using System.Data;
using System.Diagnostics; // Adicionar para usar Process

string mensagem = "ATENÇÃO USUÁRIO";
string modeloEntradaPlanilha = args.Length > 0 ? args[0] : "Modelo SESI.xlsx";
string modeloSaidaPlanilha = args.Length > 1 ? args[1] : "C:/Users/Vitir/OneDrive/Documentos/metanoia/conversaoPlanilhaXML/ARQUIVO_CONVERTIDO.xml";

Console.WriteLine("Escolha uma opção: \n");
Console.WriteLine("1 - Listar dados da planilha Excel e gerar arquivo para MS Project");
Console.WriteLine("2 - Sair ");
string opcao = Console.ReadLine(); // int opcao = Convert.ToInt16(Console.ReadLine());

switch (opcao)
{
    case "1":
        Console.WriteLine("Aguarde... Estamos inicializando a Conversão do Excel para o MS Project");
        Console.WriteLine($"Arquivo de Entrada Excel: {modeloEntradaPlanilha}");
        Console.WriteLine($"Arquivo de saída: {modeloSaidaPlanilha}");


        if (!File.Exists(modeloEntradaPlanilha))
        {
            Console.WriteLine($"Erro: O arquivo Excel não foi encontrado em {modeloEntradaPlanilha}");
            Console.WriteLine($"{mensagem} certifique-se de que o arquivo existe no local especificado...");
            Console.WriteLine("Pressione qualquer tecla para sair...");
            Console.ReadKey();

            return;

        }
        try
        {
            // Ler a planilha Excel usando ClosedXML(biblioteca que utilizamos)
            Console.WriteLine("Lendo dados do arquivo Excel...");
            DataTable taskDataTable = ObterPlanilhaExcel.DadosDoExcel(modeloEntradaPlanilha);

            if (taskDataTable == null || taskDataTable.Rows.Count == 0)
            {
                Console.WriteLine("Nenhum dado de tarefa encotnrado na planilha Excel");
                Console.WriteLine("Verifique se a planilha contém dados nas linhas após os cabeçalhos.");
                Console.WriteLine("Pressione qualquer tecla para sair...");
                Console.ReadKey();
                return;

            }

            Console.WriteLine($"Encontradas {taskDataTable.Rows.Count} tarefas no Excel.");

            // Exibir informações das colunas encontradas
            Console.WriteLine("Colunas encontradas na planilha: ");
            foreach (DataColumn coluna in taskDataTable.Columns)
            {
                Console.WriteLine($"- {coluna.ColumnName}");
            }


            //Exibir algumas tarefas como exemplo

            Console.WriteLine("Tarefas encontradas: ");
            int displayMaximo = Math.Min(9, taskDataTable.Rows.Count);
            for (int i = 0; i < displayMaximo; i++)
            {

                DataRow linha = taskDataTable.Rows[i];

                string id = linha["ID"]?.ToString() ?? "";
                string tag = linha["TAG"]?.ToString() ?? "";
                string equipamento = linha["Equipamento"]?.ToString() ?? "";
                Console.WriteLine($"{i + 1}. ID: {id} | TAG: {tag} | Equipamento: {equipamento}");
            }

            if (taskDataTable.Rows.Count > displayMaximo)
            {
                Console.WriteLine($"{taskDataTable.Rows.Count - displayMaximo}");
            }
            // Mapear os dados do Excel para a estrutura do MS Project e gerar o XML
            Console.WriteLine("Convertendo dados para formato XML para MSProject");

            // Criar diretório de saída se não existir
            string saidaDiretorio = Path.GetDirectoryName(modeloSaidaPlanilha);
            if (!string.IsNullOrEmpty(saidaDiretorio) && !Directory.Exists(saidaDiretorio))
            {
                Directory.CreateDirectory(saidaDiretorio);
            }

            ConversorXml.ConverterExcelParaXML(taskDataTable, modeloSaidaPlanilha);

            Console.WriteLine($"Conversão concluída com sucesso!");
            Console.WriteLine($"Arquivo XML gerado em: {modeloSaidaPlanilha}");
            Console.WriteLine($"O arquivo pode ser importado no Microsoft Project");
            
            // Tentar abrir o arquivo XML no MS Project
            LaunchMsProject(modeloSaidaPlanilha);

            Console.WriteLine($"Pressione qualquer tecla para sair...");
            Console.ReadKey();


        }
        catch (Exception ex)
        {
            Console.WriteLine("Ocorreu um erro durante a conversão: ");
            Console.WriteLine($"Error: {ex.Message}");
            Console.WriteLine("Detalhes técnicos: ");
            Console.WriteLine(ex.StackTrace);
            Console.WriteLine("Pressione qualquer tecla para sair...");
        }
        break;
    case "2":
        Console.Clear();
        Console.WriteLine("Programa encerrado....");
        break;

    default:
        Console.Clear(); // limpa a tela do console.
        Console.WriteLine("Opção inválida. Tente novamente.");
        break;
}

static void LaunchMsProject(string xmlFilePath)
{
    string msProjectExePath = FindMsProjectExecutable();

    if (string.IsNullOrEmpty(msProjectExePath))
    {
        Console.WriteLine("Não foi possível encontrar o executável do Microsoft Project.");
        Console.WriteLine("Por favor, abra o arquivo XML manualmente no MS Project.");
        return;
    }

    try
    {
        Process.Start(msProjectExePath, $"\"" + xmlFilePath + $"\"");
        Console.WriteLine($"Tentando abrir o MS Project com o arquivo: {xmlFilePath}");
    }
    catch (Exception ex)
    {
        Console.WriteLine($"Erro ao tentar abrir o MS Project: {ex.Message}");
        Console.WriteLine("Por favor, abra o arquivo XML manualmente no MS Project.");
    }
}

// Funcionalidade para abrir diretamente no MS Project FindMsProjectExecutable()
static string FindMsProjectExecutable()
{
    string[] commonPaths = new string[]
    {
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "root", "Office16", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "root", "Office16", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "Office16", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "Office16", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "Office15", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "Office15", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "Office14", "WINPROJ.EXE"),
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "Office14", "WINPROJ.EXE")
    };

    foreach (string path in commonPaths)
    {
        if (File.Exists(path))
        {
            return path;
        }
    }

    return null;
}


