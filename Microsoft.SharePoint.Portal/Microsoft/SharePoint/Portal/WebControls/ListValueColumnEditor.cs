namespace Microsoft.SharePoint.Portal.WebControls;

internal sealed class ListValueColumnEditor : FilterPropertyEditorControl<SpListFilterWebPart>
{
	public ListValueColumnEditor(ListViewEditor viewEditor)
		: base(WCUtil.Text(htmlEncode: false, LocStringId.Filters_ValueField), (ComposedPropertyEditor<SpListFilterWebPart>)new ListFieldSelectEditor("ValueFieldGuid", "SP_value", viewEditor, required: true))
	{
		base.DisableWhenConnected = true;
	}
}
