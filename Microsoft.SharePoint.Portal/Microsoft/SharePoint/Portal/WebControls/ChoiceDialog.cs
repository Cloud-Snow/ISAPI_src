using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is deprecated for Taxonomy Control")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ChoiceDialog : PickerDialog
{
	public ChoiceDialog()
		: base(new ChoiceQueryControl(), new TableResultControl(), new ChoiceEditor())
	{
		ArrayList columnDisplayNames = ((TableResultControl)base.ResultControl).ColumnDisplayNames;
		columnDisplayNames.Clear();
		columnDisplayNames.Add(StringResourceManager.GetString(LocStringId.ChoiceListValueColumnDisplayName));
		ArrayList columnNames = ((TableResultControl)base.ResultControl).ColumnNames;
		columnNames.Clear();
		columnNames.Add("Value");
		ArrayList columnWidths = ((TableResultControl)base.ResultControl).ColumnWidths;
		columnWidths.Clear();
		columnWidths.Add("100%");
	}

	protected override void OnLoad(EventArgs e)
	{
		if (base.CustomProperty != null)
		{
			UserProfileManager userProfileManager = new UserProfileManager();
			((ChoiceEditor)base.EditorControl).Property = new Property(userProfileManager.DefaultProfileSubtypeProperties.GetPropertyByName(base.CustomProperty));
			base.EditorControl.MultiSelect = base.MultiSelect;
		}
		base.DialogTitle = StringResourceManager.GetString(LocStringId.ChoiceListDialogTitle);
		base.Description = StringResourceManager.GetString(LocStringId.ChoiceListDialogDescription);
	}
}
