namespace Microsoft.SharePoint.Portal.WebControls;

internal class SlicerDefaultItemPicker : FilterPropertyEditorControl<BusinessDataFilterWebPart>
{
	private sealed class InternalEditor : BdcItemPickerBase<BusinessDataFilterWebPart>
	{
		public InternalEditor(BdcEntityEditorBase<BusinessDataFilterWebPart> editor)
			: base(editor)
		{
		}

		protected override void ApplyChanges(BusinessDataFilterWebPart webPart)
		{
			webPart.DefaultValue = base.SelectedKey;
		}

		protected override void SyncChanges(BusinessDataFilterWebPart webPart)
		{
			SyncChanges(webPart.DefaultValue);
		}
	}

	public SlicerDefaultItemPicker(SlicerEntityEditor entityEditor)
		: base(WCUtil.Text(htmlEncode: false, LocStringId.Filters_DefaultValueLabel), (ComposedPropertyEditor<BusinessDataFilterWebPart>)new InternalEditor(entityEditor.Editor))
	{
	}
}
