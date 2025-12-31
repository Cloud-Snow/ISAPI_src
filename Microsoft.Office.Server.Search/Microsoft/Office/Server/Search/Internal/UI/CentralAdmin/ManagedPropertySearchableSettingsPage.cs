using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManagedPropertySearchableSettingsPage : SchemaToolbarAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage
{
	protected Button okButton;

	protected Button cancelButton;

	protected DropDownList fullTextIndexDropDownList;

	protected DropDownList weightGroupDropDownList;

	protected InputFormControl helpLabel;

	private ManagedPropertyInfo property;

	private ManagedDataType type;

	private string managedPropertyName;

	private readonly Microsoft.Office.Server.Search.Internal.UI.ManagedPropertySearchableSettingsPageHelper helper;

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.OkButton
	{
		get
		{
			return okButton;
		}
		set
		{
			okButton = value;
		}
	}

	Button Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.CancelButton
	{
		get
		{
			return cancelButton;
		}
		set
		{
			cancelButton = value;
		}
	}

	DropDownList Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.FullTextIndexDropDownList => fullTextIndexDropDownList;

	DropDownList Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.WeightGroupDropDownList => weightGroupDropDownList;

	ManagedPropertyInfo Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.Property
	{
		get
		{
			return property;
		}
		set
		{
			property = value;
		}
	}

	ManagedDataType Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.Type
	{
		get
		{
			return type;
		}
		set
		{
			type = value;
		}
	}

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.SchemaMgr => SchemaManager;

	string Microsoft.Office.Server.Search.Internal.UI.IManagedPropertySearchableSettingsPage.ManagedPropertyName => managedPropertyName;

	public ManagedPropertySearchableSettingsPage()
	{
		property = null;
		type = ManagedDataType.Text;
		helper = new Microsoft.Office.Server.Search.Internal.UI.ManagedPropertySearchableSettingsPageHelper(this, this);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		managedPropertyName = HttpContext.Current.Request.QueryString["property"];
		string s = HttpContext.Current.Request.QueryString["type"];
		type = (ManagedDataType)int.Parse(s, CultureInfo.InvariantCulture);
		if (!base.IsPostBack)
		{
			string name;
			if (managedPropertyName == null)
			{
				name = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperty_NewPropertyName_Text);
			}
			else
			{
				name = managedPropertyName;
				property = SchemaManager.GetManagedProperty(name);
			}
			helpLabel.LabelText = Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(Microsoft.Office.Server.Search.LocStringId.ManagedPropertySearchableSettings_Help_FormatText, Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(name, type));
			helper.CreateClientScript();
			helper.FillFullTextIndexDropDown();
			helper.FillWeightGroupDropDown();
		}
		fullTextIndexDropDownList.Focus();
		okButton.Click += helper.OkButtonClicked;
		cancelButton.Click += helper.OnClickCancel;
	}
}
