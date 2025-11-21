using System;
using System.ComponentModel.Design;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using EnvDTE;
using EnvDTE80;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using OpenAI.Chat;
using Task = System.Threading.Tasks.Task;

namespace CheatGPT
{
    /// <summary>
    /// Command handler
    /// </summary>
    internal sealed class AskGPT
    {
        private const string OpenAiApiKey = "";

        /// <summary>
        /// Command ID.
        /// </summary>
        public const int CommandId = 0x0100;

        /// <summary>
        /// Command menu group (command set GUID).
        /// </summary>
        public static readonly Guid CommandSet = new Guid("05e139fe-676a-44d1-b46c-59b89cc18ab5");

        /// <summary>
        /// VS Package that provides this command, not null.
        /// </summary>
        private readonly AsyncPackage package;

        /// <summary>
        /// Initializes a new instance of the <see cref="AskGPT"/> class.
        /// Adds our command handlers for menu (commands must exist in the command table file)
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        /// <param name="commandService">Command service to add command to, not null.</param>
        private AskGPT(AsyncPackage package, OleMenuCommandService commandService)
        {
            this.package = package ?? throw new ArgumentNullException(nameof(package));
            commandService = commandService ?? throw new ArgumentNullException(nameof(commandService));

            var menuCommandID = new CommandID(CommandSet, CommandId);
            var menuItem = new MenuCommand(this.Execute, menuCommandID);
            commandService.AddCommand(menuItem);
        }

        /// <summary>
        /// Gets the instance of the command.
        /// </summary>
        public static AskGPT Instance
        {
            get;
            private set;
        }

        /// <summary>
        /// Gets the service provider from the owner package.
        /// </summary>
        private Microsoft.VisualStudio.Shell.IAsyncServiceProvider ServiceProvider
        {
            get
            {
                return this.package;
            }
        }

        /// <summary>
        /// Initializes the singleton instance of the command.
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        public static async Task InitializeAsync(AsyncPackage package)
        {
            // Switch to the main thread - the call to AddCommand in AskGPT's constructor requires
            // the UI thread.
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(package.DisposalToken);

            OleMenuCommandService commandService = await package.GetServiceAsync(typeof(IMenuCommandService)) as OleMenuCommandService;
            Instance = new AskGPT(package, commandService);
        }

        /// <summary>
        /// This function is the callback used to execute the command when the menu item is clicked.
        /// See the constructor to see how the menu item is associated with this function using
        /// OleMenuCommandService service and MenuCommand class.
        /// </summary>
        /// <param name="sender">Event sender.</param>
        /// <param name="e">Event args.</param>
        private async void Execute(object sender, EventArgs e)
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();

            var dte = (DTE2)await ServiceProvider.GetServiceAsync(typeof(DTE));

            TextSelection sel = (TextSelection)dte.ActiveDocument.Selection;
            string selectedText = sel.Text;

            ChatClient client = new ChatClient(model: "gpt-5.1", apiKey: OpenAiApiKey);


            var command = $@"I have the following table in SQL server: 
                (put a detailed description here including tables, columns, relationships etc, do this
                so the model knows what to expect. You can do without but it'll be much harder to query)

                For example: I have table Books which references bookcase, books has the columns Id (int, PK) name (varchar(50)) etc etc. 
    
                At the end I'll append the selected text
                {selectedText}";

            

            var chatCompletion = await client.CompleteChatAsync(selectedText);
            var text = chatCompletion.Value.Content[0].Text;

            Clipboard.SetText(text);

            IVsOutputWindow outputWindow = (IVsOutputWindow)(await ServiceProvider.GetServiceAsync(typeof(SVsOutputWindow)));
            Guid paneGuid = new Guid("12345678-1234-1234-1234-1234567890ab");
            outputWindow.CreatePane(ref paneGuid, "System logs", 1, 0);
            outputWindow.GetPane(ref paneGuid, out IVsOutputWindowPane pane);
            pane.OutputString($"The clanker has done it's job. {DateTime.Now}\n");
        }
    }
}
