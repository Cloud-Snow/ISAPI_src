using System;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.SharePoint.Portal.WebControls;

internal sealed class BdcFieldSelectEditor : BdcSelectPropertyEditor
{
	private bool excludeComplexFields;

	public BdcFieldSelectEditor(string propertyName, string controlId, SlicerEntityEditor entityEditor, bool required, bool excludeComplexFields)
		: base(controlId, entityEditor, required)
	{
		base.WebPartProperty = propertyName;
		this.excludeComplexFields = excludeComplexFields;
	}

	protected override void AddListItems()
	{
		IEntity selectedEntity = base.EntityEditor.SelectedEntity;
		if (selectedEntity == null)
		{
			return;
		}
		ListItemCollection items = base.List.Items;
		items.Add(new ListItem(string.Empty));
		foreach (IField field in selectedEntity.GetDefaultSpecificFinderView().Fields)
		{
			if (excludeComplexFields)
			{
				if (field.TypeDescriptor.GetProperties().ContainsKey("ComplexFormatting"))
				{
					continue;
				}
				Type dotNetType = field.TypeDescriptor.GetParameter().TypeReflector.GetDotNetType(field.TypeDescriptor);
				TypeCode typeCode = Type.GetTypeCode(dotNetType);
				if ((typeCode == TypeCode.Object && dotNetType != typeof(Guid)) || dotNetType.IsEnum || typeCode == TypeCode.DBNull || typeCode == TypeCode.Empty)
				{
					continue;
				}
			}
			string name = field.TypeDescriptor.Name;
			string text = (field.ContainsLocalizedDisplayName ? field.LocalizedDisplayName : field.DefaultDisplayName);
			items.Add(new ListItem(text, name));
		}
	}
}
