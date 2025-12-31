using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class EntityPickerDialog : PickerDialog
{
	internal const string ColNameLobSystemInstanceName = "ColLobSystemInstanceName";

	internal const string ColNameEntityName = "ColEntityName";

	internal EntityPickerExtendedData EntityPickerExtendedData => ((EntityPicker)base.EditorControl).EntityPickerExtendedData;

	public EntityPickerDialog()
		: base(new EntityQueryControl(), new TableResultControl(), new EntityPicker())
	{
	}

	protected override void OnLoad(EventArgs e)
	{
		base.DialogTitle = StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_PickerDialogTitle);
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		ArrayList columnDisplayNames = ((TableResultControl)base.ResultControl).ColumnDisplayNames;
		columnDisplayNames.Add(StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_PickerDialogColumnDisplayName_Application));
		columnDisplayNames.Add(StringResourceManager.GetString(LocStringId.BusinessDataEntityPicker_PickerDialogColumnDisplayName_BusinessDataType));
		ArrayList columnNames = ((TableResultControl)base.ResultControl).ColumnNames;
		columnNames.Add("ColLobSystemInstanceName");
		columnNames.Add("ColEntityName");
		ArrayList columnWidths = ((TableResultControl)base.ResultControl).ColumnWidths;
		columnWidths.Add("40%");
		columnWidths.Add("60%");
		base.OnPreRender(e);
	}
}
