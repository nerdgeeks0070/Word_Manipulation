using Microsoft.Office.Interop.Word;

public class CreateMergeField
{
    public void InsertMergeField(Document doc, string fieldName, string staticTextAfter = "")
    {
        Paragraph para = doc.Content.Paragraphs.Add();

        object mergeField = $"MERGEFIELD {fieldName}";
        doc.Fields.Add(para.Range, WdFieldType.wdFieldMergeField, mergeField, false);

        if (!string.IsNullOrEmpty(staticTextAfter))
            para.Range.InsertAfter(staticTextAfter);
    }
}
