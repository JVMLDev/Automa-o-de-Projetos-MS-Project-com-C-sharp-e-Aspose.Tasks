# Automação de Projetos MS Project com C# e Aspose.Tasks

## 📝 Descrição

Este projeto em C# foi desenvolvido com o objetivo de automatizar a criação e manipulação de arquivos do Microsoft Project (MPP) a partir de dados estruturados em planilhas ou outras fontes. Utilizando a poderosa biblioteca **Aspose.Tasks**, a solução permite a importação automática de tarefas, recursos, datas e dependências, facilitando a gestão de projetos e a integração de dados em ambientes de desenvolvimento.

O projeto foi concebido como parte da participação no **Grand Prix da rede de ensino SENAI**, demonstrando a aplicação prática de programação orientada a objetos e bibliotecas de terceiros para resolver desafios de automação industrial e de gestão.

## 🛠️ Tecnologias Utilizadas

| Tecnologia | Versão Recomendada | Finalidade |
| :--- | :--- | :--- |
| **C#** | .NET 6.0 ou superior | Linguagem de programação principal. |
| **Aspose.Tasks for .NET** | Mais recente | Biblioteca para manipulação de arquivos MS Project (.mpp). |
| **Microsoft Visual Studio** | 2019 ou superior | Ambiente de Desenvolvimento Integrado (IDE). |

## ⚙️ Pré-requisitos

Para executar este projeto, você precisará ter instalado:

1.  **SDK do .NET** (versão 6.0 ou superior).
2.  **Microsoft Visual Studio** (ou outro IDE C# de sua preferência).
3.  Uma **licença válida** ou a **versão de avaliação** da biblioteca Aspose.Tasks, pois ela é uma biblioteca comercial.

## 🚀 Instalação e Configuração

Siga os passos abaixo para configurar o projeto em seu ambiente local:

1.  **Clone o repositório:**
    ```bash
    git clone [URL_DO_SEU_REPOSITORIO]
    cd [NOME_DO_PROJETO]
    ```
2.  **Restaure as dependências do NuGet:**
    O Aspose.Tasks será instalado automaticamente.
    ```bash
    dotnet restore
    ```
3.  **Configuração da Licença (Opcional, mas Recomendado):**
    Se você possui uma licença, certifique-se de aplicá-la no código para evitar as limitações da versão de avaliação (como marcas d'água ou limite de tamanho de arquivo). Consulte a documentação oficial da Aspose para o método de aplicação da licença.

## ▶️ Uso

O fluxo de trabalho principal do projeto envolve:

1.  **Preparação dos Dados:** Certifique-se de que a planilha de entrada (por exemplo, um arquivo CSV ou Excel) esteja formatada corretamente, com colunas mapeadas para os campos do MS Project (Nome da Tarefa, Duração, Data de Início, etc.).
2.  **Execução:**
    ```bash
    dotnet run
    ```
3.  **Resultado:** O projeto irá ler os dados da planilha, criar um novo arquivo `.mpp` (ou atualizar um existente) e salvar o resultado na pasta de saída configurada.

---

Desenvolvido por 🧑‍💻 **JOÃO VITOR MACIEL LIMA**
