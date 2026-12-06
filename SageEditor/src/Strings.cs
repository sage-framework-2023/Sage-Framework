using System;
using System.Globalization;
using Microsoft.Win32;

namespace SageEditor
{
    // Textos da interface no idioma do Office (o mesmo do Excel e do VBE). Para outro
    // idioma: um método com os textos traduzidos e uma linha em Load.
    //
    // Idioma: "locale" no settings.json (como no VS Code), senão o idioma da interface
    // do Office (UILanguageTag), senão o do Windows. Português é o padrão; os demais
    // idiomas usam inglês até ganharem tradução própria.
    static class Strings
    {
        public static string Language; // "pt" ou "en"

        // Menu Sage
        public static string MenuSettings, MenuView, MenuExplorer, MenuPanel, MenuFind;
        public static string MenuTools, MenuShortcuts, ShortcutsNotFound, ShortcutsStartFailed;

        // Barra de pesquisa
        public static string FindBar, FindBarDescription, FindBarKeywords, FindCount, FindNoResults, FindReplaced, FindCue, ReplaceCue;
        public static string FindTipCase, FindTipWord, FindTipRegex, FindTipPrevious, FindTipNext, FindTipSelection, FindTipClose,
            FindTipToggle, FindTipPreserve, FindTipReplace, FindTipReplaceAll;

        // Configurações
        public static string SettingsTitle, SearchCue, UserTab, NoResults;
        public static string NavCommon, NavAppearance, NavEditor, NavFeatures;
        public static string On, Off;
        public static string AppearanceCategory, ColorTheme, ColorThemeDescription, ColorThemeKeywords;
        public static string EditorCategory, LineNumbers, LineNumbersDescription, LineNumbersKeywords;
        public static string ShowTabs, ShowTabsDescription, ShowTabsKeywords;
        public static string AutoReference, AutoReferenceDescription, AutoReferenceKeywords;
        public static string Errors, ErrorsDescription, ErrorsKeywords, ErrorsStop, ErrorsDebug, ErrorAt, ErrorPaused;
        public static string FolderModules, FolderClasses, FolderForms, FolderDocuments;
        public static string Problems, ProblemsCheck, ProblemsNone, ProblemsNotChecked, ProblemsChecking, ProblemsLocation;
        public static string LintWithout, LintBlockIf, LintBlockIfAfter, LintExpected, LintAmbiguous, LintDuplicate, LintAfterProcedures,
            LintOutsideProcedure, LintInsideProcedure, LintNextVariable, LintExitOutside, LintExitNotAllowed, LintLabel,
            LintEndOfStatement, LintIdentifier, LintThenOrGoTo, LintExpression, LintSyntax;
        public static string SageReference, SageReferenceDescription, SageReferenceNone, SageReferenceKeywords;
        public static string SageReferenceNotInstalled, SageReferenceNoProject, SageReferenceLocked, SageReferenceRunning;
        public static string ToolboxControls, ToolboxControlsDescription, ToolboxControlsKeywords;
        public static string MultiCursor, MultiCursorDescription, MultiCursorKeywords;
        public static string LineContinuation, LineContinuationDescription, LineContinuationKeywords;
        public static string ColorDecorators, ColorDecoratorsDescription, ColorDecoratorsKeywords;
        public static string IndentGuides, IndentGuidesDescription, IndentGuidesKeywords;
        public static string Icons, IconsDescription, IconsKeywords;
        public static string Explorer, ExplorerDescription, ExplorerKeywords, ExplorerProperties, ExplorerTitle;
        public static string NewForm, NewModule, NewClass;
        public static string MoveSideBarLeft, MoveSideBarRight, HideSideBar, HidePanel;
        public static string DefaultTheme;

        // Abas
        public static string Close, CloseOthers, CloseToRight, CloseAll;

        // Janela Terminal
        public static string TerminalTitle, TerminalImmediate, TerminalLocals, TerminalWatch, TerminalConsole, TerminalResults;
        public static string KillTerminal, ClearResults, Save, SaveFailed, SaveTooManyRows, SaveNothing;
        public static string ResultsEmpty, ResultsRow, ResultsRows, ResultsColumn, ResultsColumns, NullCell;
        public static string ConsoleWarning, ConsoleNoWorkbook, ConsoleCopy, ConsoleCopyAll, ConsolePaste, ConsoleSelectAll;

        public static void Load()
        {
            Language = Detect();
            if (Language == "pt") Portuguese();
            else English();
        }

        static string Detect()
        {
            string tag = Settings.Get(Settings.LocaleKey, "");
            if (tag.Length == 0) tag = OfficeLanguage();
            if (tag.Length == 0) tag = CultureInfo.CurrentUICulture.Name;
            return tag.StartsWith("pt", StringComparison.OrdinalIgnoreCase) ? "pt" : "en";
        }

        // HKCU\Software\Microsoft\Office\<versão>\Common\LanguageResources: UILanguageTag
        // (ex.: "pt-br"), a menos que o Office siga o idioma do Windows
        static string OfficeLanguage()
        {
            foreach (string version in new string[] { "16.0", "15.0" })
            {
                try
                {
                    using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + version + @"\Common\LanguageResources"))
                    {
                        if (k == null) continue;
                        object follow = k.GetValue("FollowSystemUILanguage");
                        if (follow is int && (int)follow == 1) return "";
                        string tag = k.GetValue("UILanguageTag") as string;
                        if (!string.IsNullOrEmpty(tag)) return tag;
                    }
                }
                catch (Exception ex) { Log.Error(ex); }
            }
            return "";
        }

        static void Portuguese()
        {
            MenuSettings = "&Configurações...";
            MenuView = "&Exibir";
            MenuExplorer = "E&xplorador";
            MenuPanel = "&Painel";
            MenuFind = "&Localizar";
            MenuTools = "&Ferramentas";
            MenuShortcuts = "&Atalhos de teclado";
            ShortcutsNotFound = "O SageShortcuts não foi encontrado:\n{0}\n\nReinstale o Sage Framework.";
            ShortcutsStartFailed = "Não foi possível iniciar os atalhos de teclado:\n{0}";

            SettingsTitle = "Configurações - Sage";
            SearchCue = "Pesquisar configurações";
            UserTab = "Usuário";
            NoResults = "Nenhuma configuração encontrada";
            NavCommon = "Comumente Usado";
            NavAppearance = "Aparência";
            NavEditor = "Editor";
            NavFeatures = "Recursos";
            On = "Ativado";
            Off = "Desativado";

            AppearanceCategory = "Aparência: ";
            ColorTheme = "Tema de Cores";
            ColorThemeDescription = "Especifica o tema de cores de todo o editor do VBA: menus, barras de ferramentas, " +
                "janelas de Projeto, Propriedades e Verificação imediata, a Caixa de ferramentas e o código.";
            ColorThemeKeywords = "tema cores aparência theme color workbench dark light escuro claro";

            EditorCategory = "Editor: ";
            LineNumbers = "Números de Linha";
            LineNumbersDescription = "Mostra o número de cada linha à esquerda do código, com a linha atual em destaque. " +
                "Funciona com os temas do Sage (não com o Light (Padrão do VBA)).";
            LineNumbersKeywords = "linha linhas números numeração line numbers editor margem";
            ShowTabs = "Mostrar Abas";
            ShowTabsDescription = "Mostra as janelas abertas (módulos, classes e formulários) como abas no topo da área de código. " +
                "Clique para ativar, arraste para mudar de lugar, \"×\" ou botão do meio para fechar e botão direito para mais opções.";
            ShowTabsKeywords = "abas aba guias tabs janelas abertas módulos workbench editor show tabs";
            Errors = "Erros no Terminal";
            ErrorsDescription = "Um erro em tempo de execução vai para a aba Terminal, com o módulo, o procedimento e a linha, " +
                "em vez da caixa do VBA. Mostrar e Parar encerra o código; Mostrar e Depurar deixa o código pausado na linha do erro. " +
                "Com o editor do VBA fechado, continua a caixa de sempre.";
            ErrorsKeywords = "erro erros terminal msgbox caixa depurar runtime tempo de execução error errors debug";
            ErrorsStop = "Mostrar e Parar";
            ErrorsDebug = "Mostrar e Depurar";
            ErrorAt = "{0}, linha {1}";
            Problems = "Problemas";
            ProblemsCheck = "Verificar";
            ProblemsNone = "Nenhum problema encontrado no código.";
            ProblemsNotChecked = "Clique em Verificar (ou salve a pasta de trabalho) para procurar problemas no código.";
            ProblemsChecking = "Verificando...";
            ProblemsLocation = "linha {0}, coluna {1}";
            LintWithout = "{0} sem {1}";
            LintBlockIf = "Bloco If";
            LintBlockIfAfter = "bloco If";
            LintExpected = "Esperado: {0}";
            LintAmbiguous = "Nome ambíguo detectado: {0}";
            LintDuplicate = "Declaração duplicada no escopo atual: {0}";
            LintAfterProcedures = "Somente comentários podem aparecer depois de End Sub, End Function ou End Property";
            LintOutsideProcedure = "Inválido fora do procedimento";
            LintInsideProcedure = "Inválido dentro do procedimento";
            LintNextVariable = "Referência de variável de controle Next inválida";
            LintExitOutside = "{0} não está dentro de {1}";
            LintExitNotAllowed = "Exit {0} não permitido em {1}";
            LintLabel = "Rótulo não definido: {0}";
            LintEndOfStatement = "fim da instrução";
            LintIdentifier = "identificador";
            LintThenOrGoTo = "Then ou GoTo";
            LintExpression = "expressão";
            LintSyntax = "Erro de sintaxe";
            FolderModules = "Módulos";
            FolderClasses = "Classes";
            FolderForms = "Formulários";
            FolderDocuments = "Objetos Excel";
            ErrorPaused = "Pausado na linha do erro: F5 continua, F8 avança uma linha e Executar > Redefinir encerra.";
            AutoReference = "Referência Automática";
            AutoReferenceDescription = "Pastas de trabalho novas já vêm com a biblioteca Sage Framework (Sage.String...) " +
                "marcada em Ferramentas > Referências. Arquivos já salvos não são alterados: para não usar o Sage num arquivo, " +
                "desmarque a referência e salve.";
            AutoReferenceKeywords = "referência referências biblioteca sage framework stringS tipos references library";
            SageReference = "Referência no Projeto Ativo";
            SageReferenceDescription = "A biblioteca Sage Framework em Ferramentas > Referências do projeto ativo no editor ({0}). " +
                "Desativado remove a referência: o código que usa os tipos do Sage deixa de compilar.";
            SageReferenceNone = "nenhum projeto ativo";
            SageReferenceKeywords = "referência referências biblioteca projeto ativo adicionar remover sage framework reference library project";
            SageReferenceNotInstalled = "A biblioteca Sage Framework não está instalada.";
            SageReferenceNoProject = "Nenhum projeto ativo no editor do VBA: selecione um na janela Projeto.";
            SageReferenceLocked = "O projeto está protegido por senha: desbloqueie-o para mudar as referências.";
            SageReferenceRunning = "O código está rodando ou em modo de interrupção: pare a execução para mudar as referências.";
            ToolboxControls = "Controles na Caixa de Ferramentas";
            ToolboxControlsDescription = "Os controles do Sage (Sage TextBox, Sage DataGrid, Sage DateBox) na página Controles da Caixa de ferramentas dos UserForms. " +
                "O Excel mantém a Caixa de ferramentas aberta: a mudança vale a partir da próxima vez que ele abrir.";
            ToolboxControlsKeywords = "caixa ferramentas controles textbox userform formulário toolbox controls sage";
            Explorer = "Explorador Unificado";
            ExplorerDescription = "A janela Propriedades fica dentro da janela Projeto, embaixo da árvore, numa seção que " +
                "recolhe e abre com um clique; arraste a faixa da seção para mudar a altura.";
            ExplorerKeywords = "explorador projeto propriedades seção recolher unificado explorer project properties";
            ExplorerProperties = "Propriedades";
            ExplorerTitle = "Explorador";
            NewForm = "Novo Formulário";
            NewModule = "Novo Módulo";
            NewClass = "Nova Classe";
            MoveSideBarLeft = "Mover a Barra Lateral Primária para a Esquerda";
            MoveSideBarRight = "Mover a Barra Lateral Primária para a Direita";
            HideSideBar = "Ocultar Barra Lateral Primária";
            HidePanel = "Ocultar Painel";
            Icons = "Ícones";
            IconsDescription = "Ícones na janela Projeto, nas abas do código e nos botões de novo componente: formulário, " +
                "módulo e classe com os ícones do VBE recoloridos (copiados do Office na instalação), projeto e planilhas " +
                "do Excel e pastas com o ícone do que têm dentro.";
            IconsKeywords = "ícones icones projeto explorador árvore abas vscode-icons vbe office icons explorer tree";
            ColorDecorators = "Decoradores de Cor";
            ColorDecoratorsDescription = "Sublinha cada RGB(255, 128, 0) e &H80FF& do código com a própria cor. " +
                "Clique na cor para escolher outra: o código muda junto, no mesmo formato. Esc desfaz.";
            ColorDecoratorsKeywords = "cor cores rgb hexadecimal seletor decorador color picker decorators";
            IndentGuides = "Guias de Recuo";
            IndentGuidesDescription = "Linhas verticais finas em cada nível de recuo do código, também nas linhas em branco " +
                "dentro de um bloco. A guia do bloco onde está o cursor fica mais forte. O espaço entre as guias é a " +
                "Largura da tabulação das Opções do VBE.";
            IndentGuidesKeywords = "guias recuo indentação linhas verticais bloco indent guides indentation";
            MultiCursor = "Vários Cursores";
            MultiCursorDescription = "Edita várias linhas ao mesmo tempo, como no VS Code: Alt+Clique acrescenta um cursor, " +
                "Ctrl+Alt+Seta para Cima/Baixo acrescenta na linha de cima/de baixo, Shift+Alt+arrastar seleciona em coluna " +
                "e Esc volta a um cursor. O Ctrl+Z do VBE não desfaz essas edições.";
            MultiCursorKeywords = "cursores cursor múltiplos vários coluna seleção multi cursor column selection";
            LineContinuation = "Continuação de Linha Automática";
            LineContinuationDescription = "Ao apertar Enter no meio de uma instrução (no meio do código, depois de uma vírgula, " +
                "de um operador ou com parênteses abertos), põe o \" _\" no fim da linha, sem o erro de compilação. Dentro de " +
                "um texto, fecha a aspa, põe \" & _\" e abre outra aspa na linha de baixo. A continuação já vem recuada: um nível a mais que a instrução e mais um por parêntese aberto. Apagar a " +
                "quebra (Backspace ou Delete) apaga o \" _\" junto e junta os textos partidos.";
            LineContinuationKeywords = "continuação linha sublinhado underline enter quebra line continuation underscore";
            FindBar = "Barra de Pesquisa";
            FindBarDescription = "As teclas de Localizar e Substituir do VBE abrem uma barra no canto da janela de código, " +
                "com maiúsculas (Alt+C), palavra inteira (Alt+W), expressão regular (Alt+R), localizar na seleção (Alt+L), " +
                "substituir e as ocorrências destacadas. F3 e Shift+F3 andam pelas ocorrências; Ctrl+F3 leva a palavra no cursor para a barra. " +
                "Desligada, as teclas abrem as caixas do VBE, que também continuam no menu Editar.";
            FindBarKeywords = "localizar pesquisar procurar busca barra find search regex";
            FindCount = "{0} de {1}";
            FindNoResults = "Sem resultados";
            FindReplaced = "{0} substituídas";
            FindCue = "Localizar";
            ReplaceCue = "Substituir";
            FindTipCase = "Diferenciar Maiúsculas e Minúsculas (Alt+C)";
            FindTipWord = "Coincidir Palavra Inteira (Alt+W)";
            FindTipRegex = "Usar Expressão Regular (Alt+R)";
            FindTipPrevious = "Ocorrência Anterior ({0})";
            FindTipNext = "Próxima Ocorrência ({0})";
            FindTipSelection = "Localizar na Seleção (Alt+L)\nSem seleção: no procedimento do cursor";
            FindTipClose = "Fechar (Esc)";
            FindTipToggle = "Alternar Substituir ({0})";
            FindTipPreserve = "Preservar Maiúsculas e Minúsculas (Alt+P)";
            FindTipReplace = "Substituir (Enter)\nO Ctrl+Z do VBE não desfaz a substituição.";
            FindTipReplaceAll = "Substituir Tudo (Ctrl+Alt+Enter)\nO Ctrl+Z do VBE não desfaz a substituição.";

            DefaultTheme = "Light (Padrão do VBA)";

            Close = "Fechar";
            CloseOthers = "Fechar Outras";
            CloseToRight = "Fechar à Direita";
            CloseAll = "Fechar Todas";
            TerminalTitle = "Terminal";
            TerminalImmediate = "Imediata";
            TerminalLocals = "Variáveis Locais";
            TerminalWatch = "Inspeção de Variáveis";
            TerminalConsole = "Terminal";
            TerminalResults = "Resultado do DataFrame";
            KillTerminal = "Fechar Terminal";
            ClearResults = "Limpar Resultado";
            Save = "Salvar";
            SaveFailed = "Não foi possível salvar o arquivo.";
            SaveNothing = "Não há resultado para salvar. Use df.Show para mostrar um DataFrame aqui.";
            SaveTooManyRows = "O Excel comporta até 1.048.575 linhas, e o resultado tem {0:N0}. Salve em CSV, JSON, Markdown ou XML.";
            ResultsEmpty = "Use df.Show no VBA para ver um DataFrame aqui.";
            ResultsRow = "{0:N0} linha";
            ResultsRows = "{0:N0} linhas";
            ResultsColumn = "{0:N0} coluna";
            ResultsColumns = "{0:N0} colunas";
            NullCell = "Vazio";
            ConsoleWarning = "AVISO: ";
            ConsoleCopy = "Copiar";
            ConsoleCopyAll = "Copiar Tudo";
            ConsolePaste = "Colar";
            ConsoleSelectAll = "Selecionar Tudo";
            ConsoleNoWorkbook = "Nenhuma pasta de trabalho aberta no Excel.";
        }

        static void English()
        {
            MenuSettings = "&Settings...";
            MenuView = "&View";
            MenuExplorer = "E&xplorer";
            MenuPanel = "&Panel";
            MenuFind = "&Find";
            MenuTools = "&Tools";
            MenuShortcuts = "&Keyboard shortcuts";
            ShortcutsNotFound = "SageShortcuts was not found:\n{0}\n\nReinstall Sage Framework.";
            ShortcutsStartFailed = "Could not start the keyboard shortcuts:\n{0}";

            SettingsTitle = "Settings - Sage";
            SearchCue = "Search settings";
            UserTab = "User";
            NoResults = "No settings found";
            NavCommon = "Commonly Used";
            NavAppearance = "Appearance";
            NavEditor = "Editor";
            NavFeatures = "Features";
            On = "On";
            Off = "Off";

            AppearanceCategory = "Appearance: ";
            ColorTheme = "Color Theme";
            ColorThemeDescription = "Specifies the color theme of the whole VBA editor: menus, toolbars, " +
                "Project, Properties and Immediate windows, the Toolbox and the code.";
            ColorThemeKeywords = "theme color appearance workbench dark light";

            EditorCategory = "Editor: ";
            LineNumbers = "Line Numbers";
            LineNumbersDescription = "Shows the number of each line to the left of the code, with the current line highlighted. " +
                "Works with the Sage themes (not with Light (VBA Default)).";
            LineNumbersKeywords = "line numbers editor gutter margin";
            ShowTabs = "Show Tabs";
            ShowTabsDescription = "Shows the open windows (modules, classes and forms) as tabs at the top of the code area. " +
                "Click to activate, drag to reorder, \"×\" or middle button to close and right button for more options.";
            ShowTabsKeywords = "tabs open windows modules workbench editor show tabs";
            Errors = "Errors in the Terminal";
            ErrorsDescription = "A run-time error goes to the Terminal tab, with the module, the procedure and the line, " +
                "instead of the VBA message box. Show and Stop ends the code; Show and Debug leaves the code paused on the error line. " +
                "With the VBA editor closed, the usual message box stays.";
            ErrorsKeywords = "error errors terminal msgbox message box debug runtime run-time";
            ErrorsStop = "Show and Stop";
            ErrorsDebug = "Show and Debug";
            ErrorAt = "{0}, line {1}";
            Problems = "Problems";
            ProblemsCheck = "Check";
            ProblemsNone = "No problems have been detected in the code.";
            ProblemsNotChecked = "Click Check (or save the workbook) to look for problems in the code.";
            ProblemsChecking = "Checking...";
            ProblemsLocation = "line {0}, column {1}";
            LintWithout = "{0} without {1}";
            LintBlockIf = "Block If";
            LintBlockIfAfter = "block If";
            LintExpected = "Expected: {0}";
            LintAmbiguous = "Ambiguous name detected: {0}";
            LintDuplicate = "Duplicate declaration in current scope: {0}";
            LintAfterProcedures = "Only comments may appear after End Sub, End Function, or End Property";
            LintOutsideProcedure = "Invalid outside procedure";
            LintInsideProcedure = "Invalid inside procedure";
            LintNextVariable = "Invalid Next control variable reference";
            LintExitOutside = "{0} not within {1}";
            LintExitNotAllowed = "Exit {0} not allowed in {1}";
            LintLabel = "Label not defined: {0}";
            LintEndOfStatement = "end of statement";
            LintIdentifier = "identifier";
            LintThenOrGoTo = "Then or GoTo";
            LintExpression = "expression";
            LintSyntax = "Syntax error";
            FolderModules = "Modules";
            FolderClasses = "Classes";
            FolderForms = "Forms";
            FolderDocuments = "Excel Objects";
            ErrorPaused = "Paused on the error line: F5 continues, F8 steps one line and Run > Reset ends.";
            AutoReference = "Automatic Reference";
            AutoReferenceDescription = "New workbooks come with the Sage Framework library (Sage.String...) " +
                "checked in Tools > References. Saved files are not changed: to not use Sage in a file, " +
                "uncheck the reference and save.";
            AutoReferenceKeywords = "reference references library sage framework strings types";
            SageReference = "Reference in the Active Project";
            SageReferenceDescription = "The Sage Framework library in Tools > References of the active project in the editor ({0}). " +
                "Off removes the reference: code that uses the Sage types no longer compiles.";
            SageReferenceNone = "no active project";
            SageReferenceKeywords = "reference references library active project add remove sage framework";
            SageReferenceNotInstalled = "The Sage Framework library is not installed.";
            SageReferenceNoProject = "No active project in the VBA editor: select one in the Project window.";
            SageReferenceLocked = "The project is password protected: unlock it to change its references.";
            SageReferenceRunning = "Code is running or in break mode: stop it to change the references.";
            ToolboxControls = "Toolbox Controls";
            ToolboxControlsDescription = "The Sage controls (Sage TextBox, Sage DataGrid, Sage DateBox) in the Controls page of the UserForm Toolbox. " +
                "Excel keeps the Toolbox open: the change takes effect the next time it starts.";
            ToolboxControlsKeywords = "toolbox controls textbox userform form sage";
            Explorer = "Unified Explorer";
            ExplorerDescription = "The Properties window goes inside the Project window, below the tree, in a section " +
                "that collapses and expands with a click; drag the section bar to change its height.";
            ExplorerKeywords = "explorer project properties section collapse unified";
            ExplorerProperties = "Properties";
            ExplorerTitle = "Explorer";
            NewForm = "New Form";
            NewModule = "New Module";
            NewClass = "New Class";
            MoveSideBarLeft = "Move Primary Side Bar Left";
            MoveSideBarRight = "Move Primary Side Bar Right";
            HideSideBar = "Hide Primary Side Bar";
            HidePanel = "Hide Panel";
            Icons = "Icons";
            IconsDescription = "Icons in the Project window, the code tabs and the new component buttons: forms, modules " +
                "and classes with the VBE icons recolored (copied from Office at install time), Excel project and sheets, " +
                "and folders with the icon of what they hold.";
            IconsKeywords = "icons project explorer tree tabs vscode-icons vbe office";
            ColorDecorators = "Color Decorators";
            ColorDecoratorsDescription = "Underlines each RGB(255, 128, 0) and &H80FF& in the code with its own color. " +
                "Click the color to pick another: the code changes too, in the same format. Esc undoes.";
            ColorDecoratorsKeywords = "color colors rgb hexadecimal picker decorators";
            IndentGuides = "Indent Guides";
            IndentGuidesDescription = "Thin vertical lines at each indentation level of the code, also on blank lines " +
                "inside a block. The guide of the block where the cursor is gets stronger. The guides are spaced by the " +
                "Tab Width in the VBE Options.";
            IndentGuidesKeywords = "indent guides indentation vertical lines block";
            MultiCursor = "Multiple Cursors";
            MultiCursorDescription = "Edits several lines at once, like VS Code: Alt+Click adds a cursor, " +
                "Ctrl+Alt+Up/Down adds one on the line above/below, Shift+Alt+drag selects a column " +
                "and Esc goes back to one cursor. The VBE's Ctrl+Z does not undo these edits.";
            MultiCursorKeywords = "multi cursor cursors multiple column selection";
            LineContinuation = "Automatic Line Continuation";
            LineContinuationDescription = "When you press Enter in the middle of a statement (inside the code, after a comma, " +
                "an operator or with open parentheses), adds \" _\" at the end of the line, with no compile error. Inside " +
                "a string, closes the quote, adds \" & _\" and opens another quote on the next line. The continuation comes indented: one level deeper than the statement, plus one per open parenthesis. Deleting " +
                "the line break (Backspace or Delete) removes the \" _\" too and joins split strings.";
            LineContinuationKeywords = "line continuation underscore enter break";
            FindBar = "Find Bar";
            FindBarDescription = "The VBE's Find and Replace keys open a bar in the corner of the code window, " +
                "with match case (Alt+C), whole word (Alt+W), regular expression (Alt+R), find in selection (Alt+L), " +
                "replace and the matches highlighted. F3 and Shift+F3 move through the matches; Ctrl+F3 puts the word at the cursor in the bar. " +
                "Off, the keys open the VBE's boxes, which also stay in the Edit menu.";
            FindBarKeywords = "find search bar regex";
            FindCount = "{0} of {1}";
            FindNoResults = "No results";
            FindReplaced = "{0} replaced";
            FindCue = "Find";
            ReplaceCue = "Replace";
            FindTipCase = "Match Case (Alt+C)";
            FindTipWord = "Match Whole Word (Alt+W)";
            FindTipRegex = "Use Regular Expression (Alt+R)";
            FindTipPrevious = "Previous Match ({0})";
            FindTipNext = "Next Match ({0})";
            FindTipSelection = "Find in Selection (Alt+L)\nNo selection: in the procedure at the cursor";
            FindTipClose = "Close (Esc)";
            FindTipToggle = "Toggle Replace ({0})";
            FindTipPreserve = "Preserve Case (Alt+P)";
            FindTipReplace = "Replace (Enter)\nThe VBE's Ctrl+Z does not undo the replacement.";
            FindTipReplaceAll = "Replace All (Ctrl+Alt+Enter)\nThe VBE's Ctrl+Z does not undo the replacement.";

            DefaultTheme = "Light (VBA Default)";

            Close = "Close";
            CloseOthers = "Close Others";
            CloseToRight = "Close to the Right";
            CloseAll = "Close All";
            TerminalTitle = "Terminal";
            TerminalImmediate = "Immediate";
            TerminalLocals = "Locals";
            TerminalWatch = "Watches";
            TerminalConsole = "Terminal";
            TerminalResults = "DataFrame Results";
            KillTerminal = "Kill Terminal";
            ClearResults = "Clear Results";
            Save = "Save";
            SaveFailed = "The file could not be saved.";
            SaveNothing = "There is no result to save. Use df.Show to display a DataFrame here.";
            SaveTooManyRows = "Excel holds up to 1,048,575 rows, and the result has {0:N0}. Save as CSV, JSON, Markdown or XML.";
            ResultsEmpty = "Use df.Show in VBA to see a DataFrame here.";
            ResultsRow = "{0:N0} row";
            ResultsRows = "{0:N0} rows";
            ResultsColumn = "{0:N0} column";
            ResultsColumns = "{0:N0} columns";
            NullCell = "Empty";
            ConsoleWarning = "WARNING: ";
            ConsoleCopy = "Copy";
            ConsoleCopyAll = "Copy All";
            ConsolePaste = "Paste";
            ConsoleSelectAll = "Select All";
            ConsoleNoWorkbook = "No workbook is open in Excel.";
        }
    }
}
