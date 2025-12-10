using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using Aspose.Tasks;
using Aspose.Tasks.Saving;

namespace metanoia.Models
{
    public class ConversorXml
    {
        public static void ConverterExcelParaXML(DataTable tasksData, string caminhoSaida)
        {
            Project project = new Project(); // instância da classe Project

            project.Set(Prj.Name, "Projeto convertido do Excel.xlsx");
            project.Set(Prj.StartDate, DateTime.Now);

            //Cria definições de atributos estendidos uma única vez para o projeto
            var atributosEstendidos = CreateExtendedAttributeDefinitions(project);

            foreach (DataRow linha in tasksData.Rows)
            {
                Aspose.Tasks.Task task = project.RootTask.Children.Add();

                // Mapear dados das colunas usando os nomes dos cabeçalhos
                string idTarefa = GetColumnValue(tasksData, linha, "ID");
                string tagTarefa = GetColumnValue(tasksData, linha, "TAG");
                string equipamento = GetColumnValue(tasksData, linha, "Equipamento");
                string numeroSAP = GetColumnValue(tasksData, linha, "Nº SAP");
                string osOM = GetColumnValue(tasksData, linha, "OS/OM");
                string area = GetColumnValue(tasksData, linha, "Área");
                string documentoGerador = GetColumnValue(tasksData, linha, "Documento Gerador");
                string disciplina = GetColumnValue(tasksData, linha, "Disciplina");
                string responsavel = GetColumnValue(tasksData, linha, "Responsável");
                string descricaoServico = GetColumnValue(tasksData, linha, "Descrição do Serviço");
                string recurso = GetColumnValue(tasksData, linha, "Recurso");
                string etapa = GetColumnValue(tasksData, linha, "Etapa");
                string prioridade = GetColumnValue(tasksData, linha, "Prioridade");
                string risco = GetColumnValue(tasksData, linha, "Risco");
                string especialidade = GetColumnValue(tasksData, linha, "Especialidade");
                string duracaoHora = GetColumnValue(tasksData, linha, "Duração(hr)");
                string predecessoras = GetColumnValue(tasksData, linha, "Predecessoras");
                string zona = GetColumnValue(tasksData, linha, "Zona");


                // Definir o nome da tarefa

                task.Set(Tsk.Name, "METANOIA");

                // Definir duração disponível
                if (!string.IsNullOrEmpty(duracaoHora) && double.TryParse(duracaoHora, System.Globalization.NumberStyles.Any, CultureInfo.InvariantCulture, out double duracao))
                {
                    task.Set(Tsk.Duration, project.GetDuration(duracao, TimeUnitType.Hour));
                }

                // define data de início (pode ser personalizada conforme necessário)
                task.Set(Tsk.Start, DateTime.Now);

                // Atribuir valores aos atributos estendidos
                AssignExtendedAttributeValue(task, atributosEstendidos["ID"], idTarefa);
                AssignExtendedAttributeValue(task, atributosEstendidos["TAG"], tagTarefa);
                AssignExtendedAttributeValue(task, atributosEstendidos["Equipamento"], equipamento);
                AssignExtendedAttributeValue(task, atributosEstendidos["NumeroSAP"], numeroSAP);
                AssignExtendedAttributeValue(task, atributosEstendidos["OSOM"], osOM);
                AssignExtendedAttributeValue(task, atributosEstendidos["Area"], area);
                AssignExtendedAttributeValue(task, atributosEstendidos["DocumentoGerador"], documentoGerador);
                AssignExtendedAttributeValue(task, atributosEstendidos["Disciplina"], disciplina);
                AssignExtendedAttributeValue(task, atributosEstendidos["Responsavel"], responsavel);
                AssignExtendedAttributeValue(task, atributosEstendidos["DescricaoServico"], descricaoServico);
                AssignExtendedAttributeValue(task, atributosEstendidos["Recurso"], recurso);
                AssignExtendedAttributeValue(task, atributosEstendidos["Etapa"], etapa);
                AssignExtendedAttributeValue(task, atributosEstendidos["Prioridade"], prioridade);
                AssignExtendedAttributeValue(task, atributosEstendidos["Risco"], risco);
                AssignExtendedAttributeValue(task, atributosEstendidos["Especialidade"], especialidade);
                AssignExtendedAttributeValue(task, atributosEstendidos["DuracaoHora"], duracaoHora);
                AssignExtendedAttributeValue(task, atributosEstendidos["Predecessoras"], predecessoras);
                AssignExtendedAttributeValue(task, atributosEstendidos["Zona"], zona);
            }

            // Processar predecessoras após criar todas as tarefas
            ProcessPredecessors(project, tasksData);

            project.Save(caminhoSaida, SaveFileFormat.Xml); // Salvar o projeto como formato XML
        }

        private static System.Collections.Generic.Dictionary<string, ExtendedAttributeDefinition> CreateExtendedAttributeDefinitions(Project project)
        {

            var ExtendedAttribute = new System.Collections.Generic.Dictionary<string, ExtendedAttributeDefinition>();

            // Cria definições de atributos estendidos
            ExtendedAttribute["ID"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text1, "ID Tarefa");
            ExtendedAttribute["TAG"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text2, "TAG");
            ExtendedAttribute["Equipamento"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text3, "Equipamento");
            ExtendedAttribute["NumeroSAP"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text4, "Número SAP");
            ExtendedAttribute["OSOM"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text5, "OS/OM");
            ExtendedAttribute["Area"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text6, "Área");
            ExtendedAttribute["DocumentoGerador"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text7, "Documento Gerador");
            ExtendedAttribute["Disciplina"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text8, "Disciplina");
            ExtendedAttribute["Responsavel"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text9, "Responsável");
            ExtendedAttribute["DescricaoServico"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text10, "Descrição do Serviço");
            ExtendedAttribute["Recurso"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text11, "Recurso");
            ExtendedAttribute["Etapa"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text12, "Etapa");
            ExtendedAttribute["Prioridade"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text13, "Prioridade");
            ExtendedAttribute["Risco"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text14, "Risco");
            ExtendedAttribute["Especialidade"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text15, "Especialidade");
            ExtendedAttribute["DuracaoHora"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text16, "Duração (hr)");
            ExtendedAttribute["Predecessoras"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text17, "Predecessoras");
            ExtendedAttribute["Zona"] = ExtendedAttributeDefinition.CreateTaskDefinition(ExtendedAttributeTask.Text18, "Zona");

            //Adicionar todas as definições ao projeto
            foreach (var definicao in ExtendedAttribute.Values)
            {
                project.ExtendedAttributes.Add(definicao);
            }

            return ExtendedAttribute;
        }

        private static void AssignExtendedAttributeValue(Aspose.Tasks.Task task, ExtendedAttributeDefinition definition, string value)
        {
            if (!string.IsNullOrEmpty(value))
            {
                var extendedAttribute = definition.CreateExtendedAttribute();
                extendedAttribute.TextValue = value;
                task.ExtendedAttributes.Add(extendedAttribute);
            }
        }

        private static string GetColumnValue(DataTable dataTable, DataRow row, string columnName)
        {
            if (dataTable.Columns.Contains(columnName))
            {
                return row[columnName]?.ToString() ?? "";
            }
            return "";
        }

        private static void ProcessPredecessors(Project project, DataTable tasksData)
        {
            var tasks = project.RootTask.Children.ToList();

            for (int i = 0; i < tasks.Count && i < tasksData.Rows.Count; i++)
            {
                string predecessoras = GetColumnValue(tasksData, tasksData.Rows[i], "Predecessoras");

                if (!string.IsNullOrEmpty(predecessoras))
                {
                    var predecessorIds = predecessoras.Split(",");
                    foreach (var predecessorIdStr in predecessorIds)
                    {
                        if (int.TryParse(predecessorIdStr.Trim(), out int predecessorId) && predecessorId > 0 && predecessorId <= tasks.Count)
                        {
                            var predecessor = tasks[predecessorId - 1]; // IDs começam em 1, índices em 0
                            var link = project.TaskLinks.Add(predecessor, tasks[i]);
                            link.LinkType = TaskLinkType.FinishToStart;
                        }
                    }
                }
            }
        }
    }
}
