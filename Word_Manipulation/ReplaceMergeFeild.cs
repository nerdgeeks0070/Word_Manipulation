using Microsoft.Office.Interop.Word;

public class ReplaceMergeField
{
    public void Replace(Document doc, string fieldName, string value)
    {
        foreach (Field field in doc.Fields)
        {
            string fieldCode = field.Code.Text;

            if (fieldCode.Contains($"MERGEFIELD {fieldName}"))
            {
                field.Select();
                field.Result.Text = value;
            }
        }
    }
}
