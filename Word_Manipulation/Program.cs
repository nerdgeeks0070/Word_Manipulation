using Microsoft.Office.Interop.Word;

class Program
{
    static void Main()
    {
        Console.WriteLine("Word Automation Console App:");
        Console.WriteLine("1. Insert and Replace Merge Field");
        Console.WriteLine("2. Replace Merge Field in Existing Document");
        Console.WriteLine("3. Read Bookmarks");
        Console.Write("Enter option: ");
        string option = Console.ReadLine();

        switch (option)
        {
            case "1":
                InsertAndReplaceMergeField();
                break;

            case "2":
                ReplaceOnlyMergeField();
                break;

            case "3":
                ReadBookmarks();
                break;

            default:
                Console.WriteLine("Invalid option.");
                break;
        }
    }

    static void InsertAndReplaceMergeField()
    {
        Application wordApp = new Application();
        Document doc = null;

        try
        {
            wordApp.Visible = true;
            doc = wordApp.Documents.Add();

            var creator = new CreateMergeField();
            creator.InsertMergeField(doc, "CustomerName", ", welcome!");

            var replacer = new ReplaceMergeField();
            replacer.Replace(doc, "CustomerName", "Aijaz Afzal");
        }
        finally
        {
            
        }
    }

    static void ReplaceOnlyMergeField()
    {
        Application wordApp = new Application();
        Document doc = null;

        try
        {
            wordApp.Visible = true;
            Console.Write("Enter path to Word document: ");
            string path = Console.ReadLine();

            doc = wordApp.Documents.Open(path, ReadOnly: false);

            var replacer = new ReplaceMergeField();
            replacer.Replace(doc, "CustomerName", "Aijaz Afzal");
        }
        finally
        {
            
        }
    }

    static void ReadBookmarks()
    {
        Console.Write("Enter path to Word document: ");
        string path = Console.ReadLine();

        var reader = new ReadBookMarks();
        reader.RetrieveBookmarks(path);
    }
}
