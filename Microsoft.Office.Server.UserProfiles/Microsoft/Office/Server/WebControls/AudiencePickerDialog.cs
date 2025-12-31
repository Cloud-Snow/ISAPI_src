using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Creates a dialog box that enables audiences to be selected.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudiencePickerDialog : PickerDialog
{
	private AudienceEditor.AudienceType types = AudienceEditor.AudienceType.DL;

	/// <summary>Gets or sets the type of the audience that can be selected.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.WebControls.AudienceEditor.AudienceType" /> enumeration that represents the types of the audience that can be selected.</returns>
	public AudienceEditor.AudienceType Types
	{
		get
		{
			return types;
		}
		set
		{
			types = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.AudiencePickerDialog" /> class.</summary>
	public AudiencePickerDialog()
		: base(new AudienceQueryControl(), new TableResultControl(), new AudienceEditor())
	{
		ArrayList columnDisplayNames = ((TableResultControl)base.ResultControl).ColumnDisplayNames;
		columnDisplayNames.Clear();
		columnDisplayNames.Add(StringResourceManager.GetString("AudiencePickerColumnName"));
		columnDisplayNames.Add(StringResourceManager.GetString("AudiencePickerColumnMailNickname"));
		columnDisplayNames.Add(StringResourceManager.GetString("AudiencePickerColumnDescription"));
		columnDisplayNames.Add(StringResourceManager.GetString("AudiencePickerColumnCount"));
		ArrayList columnNames = ((TableResultControl)base.ResultControl).ColumnNames;
		columnNames.Clear();
		columnNames.Add("DisplayName");
		columnNames.Add("MailNickname");
		columnNames.Add("Description");
		columnNames.Add("TotalMembers");
		ArrayList columnWidths = ((TableResultControl)base.ResultControl).ColumnWidths;
		columnWidths.Clear();
		columnWidths.Add("40%");
		columnWidths.Add("10%");
		columnWidths.Add("40%");
		columnWidths.Add("10%");
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (base.CustomProperty != null)
		{
			string[] array = base.CustomProperty.Split(';');
			types = (AudienceEditor.AudienceType)Enum.Parse(typeof(AudienceEditor.AudienceType), array[0]);
			((AudienceEditor)base.EditorControl).Types = types;
			if (array.Length > 1)
			{
				((AudienceEditor)base.EditorControl).ApplicationID = array[1];
			}
		}
		if (types == AudienceEditor.AudienceType.DL)
		{
			base.DialogTitle = StringResourceManager.GetString("AudiencePickerTitleDL");
			base.Description = StringResourceManager.GetString("AudiencePickerDescriptionDL");
		}
		else
		{
			base.DialogTitle = StringResourceManager.GetString("AudiencePickerTitle");
			base.Description = StringResourceManager.GetString("AudiencePickerDescription");
		}
	}
}
