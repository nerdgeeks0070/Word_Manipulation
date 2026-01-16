using Microsoft.Office.Interop.Word;

public class ReadBookMarks
{
    public void RetrieveBookmarks(string filePath)
    {
        Application wordApp = new Application();
        Document wordDoc = null;

        try
        {
            wordApp.Visible = false;
            wordDoc = wordApp.Documents.Open(filePath, ReadOnly: true);

            if (wordDoc.Bookmarks.Count > 0)
            {
                Console.WriteLine($"Found {wordDoc.Bookmarks.Count} bookmark(s):");

                foreach (Bookmark bookmark in wordDoc.Bookmarks)
                {
                    Console.WriteLine($"- Name: {bookmark.Name}, Value: {bookmark.Range.Text}");
                }
            }
            else
            {
                Console.WriteLine("No bookmarks found.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
        finally
        {
            if (wordDoc != null)
            {
                wordDoc.Close(false);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
            }

            wordApp.Quit();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}
