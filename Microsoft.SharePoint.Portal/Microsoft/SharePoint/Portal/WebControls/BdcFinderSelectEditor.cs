using System;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.SharePoint.Portal.WebControls;

internal sealed class BdcFinderSelectEditor : BdcSelectPropertyEditor
{
	private bool excludeComplexFields;

	public BdcFinderSelectEditor(string propertyName, string controlId, SlicerEntityEditor entityEditor, bool required, bool excludeComplexFields)
		: base(controlId, entityEditor, required)
	{
		base.WebPartProperty = propertyName;
		this.excludeComplexFields = excludeComplexFields;
	}

	protected override void AddListItems()
	{
		ListItemCollection items = base.List.Items;
		IEntity selectedEntity = base.EntityEditor.SelectedEntity;
		if (selectedEntity == null)
		{
			return;
		}
		string name = BdcUtility.GetDefaultMethod(selectedEntity, MethodInstanceType.SpecificFinder).Name;
		string localizedName = BdcUtility.GetLocalizedName(selectedEntity.GetMethodInstance(name, MethodInstanceType.SpecificFinder));
		items.Add(new ListItem(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.BusinessDataListToolPart_DefaultView_Text), new object[1] { localizedName }), name));
		foreach (IMethodInstance value in selectedEntity.GetMethodInstances(MethodInstanceType.SpecificFinder).Values)
		{
			if (!string.Equals(value.Name, name, StringComparison.Ordinal))
			{
				string localizedName2 = BdcUtility.GetLocalizedName(value);
				items.Add(new ListItem(localizedName2, value.Name));
			}
		}
	}
}
