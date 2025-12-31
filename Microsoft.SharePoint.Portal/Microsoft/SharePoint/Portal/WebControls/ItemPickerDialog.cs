using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ItemPickerDialog : PickerDialog
{
	public const string ShowInPickerProperty = "ShowInPicker";

	internal uint EntityId => ((ItemPicker)base.EditorControl).EntityId;

	internal uint SystemInstanceId => ((ItemPicker)base.EditorControl).SystemInstanceId;

	internal uint PrimaryColumnId => ((ItemPicker)base.EditorControl).PrimaryColumnId;

	internal uint[] GetSecondaryColumnsIds()
	{
		return ((ItemPicker)base.EditorControl).GetSecondaryColumnsIds();
	}

	public ItemPickerDialog()
		: base(new ItemQueryControl(), new TableResultControl(), new ItemPicker())
	{
	}

	private void FillColumnNames(ArrayList al, bool localized)
	{
		al.Clear();
		string text = null;
		Entity byId = Entity.GetById(EntityId);
		NamedPropertyDictionary properties = byId.GetProperties();
		if (properties.ContainsKey("Title"))
		{
			text = (string)properties["Title"];
		}
		bool flag = false;
		Microsoft.Office.Server.ApplicationRegistry.MetadataModel.View finderView = byId.GetFinderView();
		foreach (Field field in finderView.Fields)
		{
			TypeDescriptor typeDescriptor = field.TypeDescriptor;
			if (text == field.Name || BdcClientUtil.CheckPropertyValue(typeDescriptor, "ShowInPicker", typeof(bool), true))
			{
				string columnName = GetColumnName(typeDescriptor, localized);
				al.Add(columnName);
				flag = true;
			}
		}
		if (flag)
		{
			return;
		}
		foreach (Field field2 in finderView.Fields)
		{
			TypeDescriptor typeDescriptor2 = field2.TypeDescriptor;
			if (typeDescriptor2.ContainsIdentifier)
			{
				string columnName2 = GetColumnName(typeDescriptor2, localized);
				al.Add(columnName2);
			}
		}
	}

	private string GetColumnName(TypeDescriptor type, bool localized)
	{
		if (localized)
		{
			if (type.ContainsLocalizedDisplayName())
			{
				return type.GetLocalizedDisplayName();
			}
			return type.GetDefaultDisplayName();
		}
		return type.Name;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.EditorControl.CustomProperty = base.CustomProperty;
		base.ErrorMessage = string.Empty;
		base.HtmlMessage = string.Empty;
		try
		{
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(925989429u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception thrown while loading the Entity Picker Dialog" + ex.ToString());
			base.HtmlMessage = ConstructPickerError(ex, null, null, execution: false, javaScriptSsoUrl: false);
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		try
		{
			ArrayList columnDisplayNames = ((TableResultControl)base.ResultControl).ColumnDisplayNames;
			FillColumnNames(columnDisplayNames, localized: true);
			ArrayList columnNames = ((TableResultControl)base.ResultControl).ColumnNames;
			FillColumnNames(columnNames, localized: false);
			int count = columnNames.Count;
			if (count == 0)
			{
				base.ErrorMessage = StringResourceManager.GetString(LocStringId.BusinessDataItemPicker_NoColumns_Error);
				ULS.SendTraceTag(925989430u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "No Title or DisplayByDefault columns specified for item picker");
			}
			else
			{
				string value = (100 / count).ToString(CultureInfo.InvariantCulture) + "%";
				ArrayList columnWidths = ((TableResultControl)base.ResultControl).ColumnWidths;
				columnWidths.Clear();
				for (int i = 0; i < count; i = checked(i + 1))
				{
					columnWidths.Add(value);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(925989431u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception thrown while initializing the Entity Picker Dialog" + ex.ToString());
			base.HtmlMessage = ConstructPickerError(ex, null, null, execution: false, javaScriptSsoUrl: false);
		}
		base.OnPreRender(e);
	}

	internal static string ConstructPickerError(Exception ex, LobSystemInstance sysInst, Entity entity, bool execution, bool javaScriptSsoUrl)
	{
		string text = BdcClientUtil.ConstructErrorMessage(ex, sysInst, entity, execution, javaScriptSsoUrl);
		return text = "<span class=\"ms-error\">" + text + "</span>";
	}
}
