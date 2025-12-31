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
public class SelectCrawledPropertyPage : SchemaAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage
{
	protected TextBox findStringHiddenTextBox;

	protected TextBox firstPropertyHiddenTextBox;

	protected TextBox lastPropertyHiddenTextBox;

	protected InputFormControl helpLabel;

	protected DropDownList categoriesDropDownList;

	protected TextBox crawledPropertyNameTextBox;

	protected Button findButton;

	protected ListBox propertiesListBox;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator selectedPropertyValidator;

	protected ImageButton previousButton;

	protected ImageButton nextButton;

	protected Button cancelButton;

	protected Button okButton;

	private string managedPropertyName;

	private ManagedDataType type;

	private CategoryInfo category;

	private string findString;

	private Microsoft.Office.Server.Search.Internal.UI.SelectCrawledPropertyPageHelper helper;

	Microsoft.Office.Server.Search.Administration.SchemaManager Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.SchemaMgr => SchemaManager;

	CategoryInfo Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.Category => category;

	ListBox Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.PropertiesListBox => propertiesListBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.FirstPropertyHiddenTextBox => firstPropertyHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.LastPropertyHiddenTextBox => lastPropertyHiddenTextBox;

	string Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.FindString => findString;

	ManagedDataType Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.Type => type;

	ImageButton Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.PreviousButton => previousButton;

	ImageButton Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.NextButton => nextButton;

	Button Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.FindButton => findButton;

	DropDownList Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.CategoriesDropDownList => categoriesDropDownList;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.FindStringHiddenTextBox => findStringHiddenTextBox;

	TextBox Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.CrawledPropertyNameTextBox => crawledPropertyNameTextBox;

	Button Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.CancelButton => cancelButton;

	Microsoft.SharePoint.WebControls.InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.SelectedPropertyValidator => selectedPropertyValidator;

	string Microsoft.Office.Server.Search.Internal.UI.ISelectCrawledPropertyPage.ManagedPropertyName => managedPropertyName;

	public SelectCrawledPropertyPage()
	{
		managedPropertyName = null;
		type = ManagedDataType.Text;
		category = null;
		findString = null;
		helper = new Microsoft.Office.Server.Search.Internal.UI.SelectCrawledPropertyPageHelper(this, this);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CategoryInfoCollection allCategories = SchemaManager.GetAllCategories();
		managedPropertyName = HttpContext.Current.Request.QueryString["property"];
		string s = HttpContext.Current.Request.QueryString["type"];
		type = (ManagedDataType)int.Parse(s, CultureInfo.InvariantCulture);
		if (!base.IsPostBack)
		{
			string name = ((managedPropertyName != null) ? managedPropertyName : Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManagedProperty_NewPropertyName_Text));
			helpLabel.LabelText = Microsoft.Office.Server.Search.Administration.SchemaUtilities.FormatString(Microsoft.Office.Server.Search.LocStringId.SelectCrawledProperty_Help_FormatText, Microsoft.Office.Server.Search.Administration.SchemaUtilities.GetAsFriendlyName(name, type));
			categoriesDropDownList.Items.Add(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SelectCrawledProperty_AllCategories_Text));
			foreach (CategoryInfo item in allCategories)
			{
				categoriesDropDownList.Items.Add(item.Name);
			}
			helper.RepopulateProperties(Microsoft.Office.Server.Search.Internal.UI.RepopulateMode.FromBeginning, Microsoft.Office.Server.Search.Internal.UI.FocusControl.CategoryDropDown);
		}
		int selectedIndex = categoriesDropDownList.SelectedIndex;
		if (selectedIndex > 0)
		{
			category = allCategories[categoriesDropDownList.Items[selectedIndex].Text];
		}
		else
		{
			category = null;
		}
		findString = findStringHiddenTextBox.Text;
		crawledPropertyNameTextBox.Text = findString;
		categoriesDropDownList.SelectedIndexChanged += helper.CategoriesDropDownListSelectedIndexChanged;
		findButton.Click += helper.FindButtonClicked;
		previousButton.Click += helper.PreviousButtonClicked;
		nextButton.Click += helper.NextButtonClicked;
		okButton.Click += helper.OkButtonClicked;
		cancelButton.Click += helper.OnClickCancel;
	}
}
