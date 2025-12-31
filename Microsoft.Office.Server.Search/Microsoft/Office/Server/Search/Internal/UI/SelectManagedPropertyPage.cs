using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SelectManagedPropertyPage : SchemaAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage
{
	protected TextBox findStringHiddenTextBox;

	protected TextBox managedPropertyNameTextBox;

	protected InputFormControl helpLabel;

	protected ListBox propertiesListBox;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator selectedPropertyValidator;

	protected Button okButton;

	protected Button cancelButton;

	protected Button findButton;

	private string crawledPropertyName;

	private Microsoft.Office.Server.Search.Internal.UI.SelectManagedPropertyPageHelper helper;

	private string findString;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.SchemaMgr => SchemaManager;

	InputFormControl Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.HelpLabel => helpLabel;

	ListBox Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.PropertiesListBox => propertiesListBox;

	Microsoft.SharePoint.WebControls.InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.SelectedPropertyValidator => selectedPropertyValidator;

	Button Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.OkButton => okButton;

	Button Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.CancelButton => cancelButton;

	string Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.CrawledPropertyName => crawledPropertyName;

	string Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.FindString => findString;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.FindStringHiddenTextBox => findStringHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.ManagedPropertyNameTextBox => managedPropertyNameTextBox;

	Button Microsoft.Office.Server.Search.Internal.UI.ISelectManagedPropertyPage.FindButton => findButton;

	public SelectManagedPropertyPage()
	{
		crawledPropertyName = null;
		findString = null;
		helper = new Microsoft.Office.Server.Search.Internal.UI.SelectManagedPropertyPageHelper(this, this, base.FormatPageUrl);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		crawledPropertyName = HttpContext.Current.Request.QueryString["property"];
		_ = HttpContext.Current.Request.QueryString["type"];
		if (!base.IsPostBack)
		{
			helpLabel.LabelText = Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(LocStringId.SelectManagedProperty_Help_FormatText, crawledPropertyName);
			helper.RepopulateProperties();
			SetFocus(propertiesListBox);
		}
		findString = managedPropertyNameTextBox.Text;
		helper.CreateClientScript();
		findButton.Click += helper.FindButtonClicked;
		okButton.Click += helper.OkButtonClicked;
		cancelButton.Click += helper.OnClickCancel;
		selectedPropertyValidator.ServerValidate += helper.ValidateSelectedProperty;
	}
}
