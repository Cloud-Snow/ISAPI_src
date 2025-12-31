using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.SiteAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CreateSitePanel1 : UserControl, IFormDelegateControlSource
{
	private const string siteDirectoryUrlKey = "sitedirectory";

	private const string multiChoice = "MultiChoice";

	private const string choice = "Choice";

	private const string lookup = "Lookup";

	private const string strTextBox = "TextBox";

	private const string cvc_DropdownId = "CaptureViewControls_DropDown_";

	private const string cvc_ReqFieldId = "CaptureViewControlReqField_";

	private const string cvc_CheckBoxId = "CaptureViewControls_CheckBox_";

	private const string cvc_CheckBoxReqFieldId = "CaptureViewControlCheckBoxReqField";

	private const string cvc_DropdownLookupId = "CaptureViewControls_DropDown_Lookup";

	private const string cvc_CheckBoxBoolId = "CaptureViewControls_CheckBox_Boolean";

	private const string cvc_TextBoxId = "CaptureViewControls_TextBox_";

	private const string attr_Title = "Title";

	private const string attr_Description = "Description";

	private const string attr_Url = "URL";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormSection SiteCategoryInputFormSection;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormCheckBox SiteDirEnforceNewListing;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator CaptureViewControlReqField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormCheckBoxListValidator CaptureViewControlCheckBoxReqField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator cv;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PlaceHolder CaptureViewControls;

	private bool bShouldRender;

	private string m_strSiteDirPath = "";

	private SPWeb currentWeb;

	private SPWeb rootWeb;

	private SPList list;

	private SPView view;

	private SPViewFieldCollection viewFields;

	private StringCollection fieldNames;

	private SPFieldCollection fields;

	private bool bEnforceListing;

	private StringCollection controlsID = new StringCollection();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		currentWeb = SPControl.GetContextWeb(Context);
		if (currentWeb == null)
		{
			return;
		}
		if (!currentWeb.IsRootWeb)
		{
			rootWeb = currentWeb.Site.RootWeb;
		}
		else
		{
			rootWeb = currentWeb;
		}
		if (rootWeb != null)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "sitedirectory");
			if (!string.IsNullOrEmpty(value))
			{
				m_strSiteDirPath = SPHttpUtility.UrlKeyValueDecode(value);
			}
			else
			{
				m_strSiteDirPath = SiteDirectoryUtil.GetLocalSiteDirectoryLocation(rootWeb);
			}
			if (!string.IsNullOrEmpty(m_strSiteDirPath))
			{
				bShouldRender = true;
				SiteCategoryInputFormSection.Visible = true;
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		try
		{
			if (!bShouldRender || string.IsNullOrEmpty(m_strSiteDirPath))
			{
				return;
			}
			if (rootWeb.AllProperties.ContainsKey(LocalSiteDirectoryConstants.EnforceNewListingForSites.ToString()))
			{
				bEnforceListing = Convert.ToBoolean(rootWeb.AllProperties[LocalSiteDirectoryConstants.EnforceNewListingForSites.ToString()], CultureInfo.InvariantCulture);
				if (!bEnforceListing)
				{
					SiteDirEnforceNewListing.Visible = true;
				}
				else
				{
					SiteDirEnforceNewListing.Visible = false;
				}
			}
			string text = "";
			bool flag = false;
			if (rootWeb.AllProperties.ContainsKey(LocalSiteDirectoryConstants.SiteDirectoryEntryRequirements.ToString()))
			{
				text = rootWeb.AllProperties[LocalSiteDirectoryConstants.SiteDirectoryEntryRequirements.ToString()] as string;
			}
			SPSite contextSite = SPControl.GetContextSite(Context);
			SPWeb sPWeb = contextSite.OpenWeb(m_strSiteDirPath);
			if (sPWeb == null)
			{
				return;
			}
			list = SiteDirectoryUtil.GetSiteDirectoryList(sPWeb);
			if (list == null)
			{
				ULS.SendTraceTag(959934833u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "CreateSitePanel: Site directory list was not found in the web: " + sPWeb.Url);
				return;
			}
			view = list.Views[SiteDirectoryUtil.GetCaptureViewDisplayName(sPWeb.Language)];
			viewFields = view.ViewFields;
			fieldNames = viewFields.ToStringCollection();
			fields = list.Fields;
			Table table = new Table();
			table.Attributes.Add("width", "100%");
			CaptureViewControls.Controls.Add(table);
			Label label = new Label();
			label.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.CreateSiteCollectionPanel_SelectOneCategory));
			bool flag2 = false;
			if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
			{
				TableRow tableRow = new TableRow();
				tableRow.Attributes.Add("Colspan", "2");
				TableCell tableCell = new TableCell();
				tableCell.Attributes.Add("class", "ms-authoringcontrols");
				tableCell.Attributes.Add("width", "100%");
				tableCell.Controls.Add(label);
				tableRow.Controls.Add(tableCell);
				table.Controls.Add(tableRow);
			}
			if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
			{
				flag2 = true;
			}
			StringEnumerator enumerator = fieldNames.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					SPField fieldByInternalName = fields.GetFieldByInternalName(current);
					Label label2;
					TableRow tableRow;
					TableCell tableCell;
					switch (fieldByInternalName.Type)
					{
					case SPFieldType.Choice:
					{
						DropDownList dropDownList = new DropDownList();
						dropDownList.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_DropDown_" + current);
						label2 = new Label();
						SPFieldChoice sPFieldChoice = (SPFieldChoice)fieldByInternalName;
						StringCollection choices = sPFieldChoice.Choices;
						label2.Text = SPHttpUtility.HtmlEncode(sPFieldChoice.Title) + ":";
						StringEnumerator enumerator2 = choices.GetEnumerator();
						try
						{
							while (enumerator2.MoveNext())
							{
								string current2 = enumerator2.Current;
								ListItem item = new ListItem(current2, current2);
								dropDownList.Items.Add(item);
							}
						}
						finally
						{
							if (enumerator2 is IDisposable disposable)
							{
								disposable.Dispose();
							}
						}
						if (!string.IsNullOrEmpty(text))
						{
							if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
							{
								CaptureViewControlReqField = null;
								controlsID.Add(dropDownList.ID + "|Choice");
							}
							else if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
							{
								dropDownList.Items[0].Selected = true;
								CaptureViewControlReqField = new Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator();
								CaptureViewControlReqField.ID = "CaptureViewControlReqField_" + dropDownList.ID;
								CaptureViewControlReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
								CaptureViewControlReqField.ControlToValidate = dropDownList.ID;
							}
						}
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						if (flag2)
						{
							Label label3 = new Label();
							label3.Text = SPHttpUtility.HtmlEncode("* ");
							label3.Attributes.Add("style", "color:red;");
							tableCell.Controls.Add(label3);
						}
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(label2);
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						tableCell.Controls.Add(dropDownList);
						if (CaptureViewControlReqField != null)
						{
							tableCell.Controls.Add(CaptureViewControlReqField);
						}
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						label2.AssociatedControlID = dropDownList.ID;
						continue;
					}
					case SPFieldType.MultiChoice:
					{
						Microsoft.SharePoint.WebControls.InputFormCheckBoxList inputFormCheckBoxList = new Microsoft.SharePoint.WebControls.InputFormCheckBoxList();
						inputFormCheckBoxList.Attributes.Add("class", "ms-authoringcontrols");
						inputFormCheckBoxList.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_CheckBox_" + current);
						label2 = new Label();
						SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)fieldByInternalName;
						StringCollection choices2 = sPFieldMultiChoice.Choices;
						ViewState["CaptureViewControls_CheckBox_" + current] = choices2;
						label2.Text = SPHttpUtility.HtmlEncode(sPFieldMultiChoice.Title) + ":";
						StringEnumerator enumerator3 = choices2.GetEnumerator();
						try
						{
							while (enumerator3.MoveNext())
							{
								string current3 = enumerator3.Current;
								ListItem item2 = new ListItem(SPHttpUtility.HtmlEncode(current3), current3);
								inputFormCheckBoxList.Items.Add(item2);
							}
						}
						finally
						{
							if (enumerator3 is IDisposable disposable2)
							{
								disposable2.Dispose();
							}
						}
						if (!string.IsNullOrEmpty(text))
						{
							if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
							{
								CaptureViewControlCheckBoxReqField = null;
								controlsID.Add(inputFormCheckBoxList.ID + "|MultiChoice");
							}
							else if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
							{
								inputFormCheckBoxList.Items[0].Selected = true;
								CaptureViewControlCheckBoxReqField = new InputFormCheckBoxListValidator();
								CaptureViewControlCheckBoxReqField.ID = "CaptureViewControlCheckBoxReqField" + inputFormCheckBoxList.ID;
								CaptureViewControlCheckBoxReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
								CaptureViewControlCheckBoxReqField.ControlToValidate = inputFormCheckBoxList.ID;
								CaptureViewControlCheckBoxReqField.EnableClientScript = true;
							}
						}
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						if (flag2)
						{
							Label label4 = new Label();
							label4.Text = SPHttpUtility.HtmlEncode("* ");
							label4.Attributes.Add("style", "color:red;");
							tableCell.Controls.Add(label4);
						}
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(label2);
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(inputFormCheckBoxList);
						if (CaptureViewControlCheckBoxReqField != null)
						{
							tableCell.Controls.Add(CaptureViewControlCheckBoxReqField);
						}
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						continue;
					}
					case SPFieldType.Lookup:
					{
						DropDownList dropDownList2 = new DropDownList();
						dropDownList2.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_DropDown_Lookup" + current);
						label2 = new Label();
						label2.Text = SPHttpUtility.HtmlEncode(fieldByInternalName.Title) + ":";
						SPFieldLookup spFieldLookup = (SPFieldLookup)fieldByInternalName;
						string[] szChoices = null;
						string[] szItemIds = null;
						GetLookupFields(out szChoices, out szItemIds, spFieldLookup);
						if (!fieldByInternalName.Required)
						{
							dropDownList2.Items.Add(new ListItem(string.Empty, string.Empty));
						}
						for (int i = 0; i < szChoices.Length; i = checked(i + 1))
						{
							string text2 = szChoices[i];
							string value = szItemIds[i];
							ListItem item3 = new ListItem(text2, value);
							dropDownList2.Items.Add(item3);
						}
						if (!string.IsNullOrEmpty(text))
						{
							if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
							{
								if (!flag && !fieldByInternalName.Required)
								{
									dropDownList2.Items.RemoveAt(0);
								}
								CaptureViewControlReqField = null;
								controlsID.Add(dropDownList2.ID + "|Lookup");
							}
							else if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
							{
								if (!fieldByInternalName.Required)
								{
									dropDownList2.Items.RemoveAt(0);
								}
								dropDownList2.Items[0].Selected = true;
								CaptureViewControlReqField = new Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator();
								CaptureViewControlReqField.ID = "CaptureViewControlReqField_" + dropDownList2.ID;
								CaptureViewControlReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
								CaptureViewControlReqField.ControlToValidate = dropDownList2.ID;
							}
						}
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						if (flag2)
						{
							Label label5 = new Label();
							label5.Text = SPHttpUtility.HtmlEncode("* ");
							label5.Attributes.Add("style", "color:red;");
							tableCell.Controls.Add(label5);
						}
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(label2);
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(dropDownList2);
						if (CaptureViewControlReqField != null)
						{
							tableCell.Controls.Add(CaptureViewControlReqField);
						}
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						label2.AssociatedControlID = dropDownList2.ID;
						continue;
					}
					case SPFieldType.Boolean:
					{
						Microsoft.SharePoint.WebControls.InputFormCheckBox inputFormCheckBox = new Microsoft.SharePoint.WebControls.InputFormCheckBox();
						inputFormCheckBox.Attributes.Add("class", "ms-authoringcontrols");
						inputFormCheckBox.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_CheckBox_Boolean" + current);
						label2 = new Label();
						label2.Text = SPHttpUtility.HtmlEncode(fieldByInternalName.Title) + ":";
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						if (flag2)
						{
							Label label6 = new Label();
							label6.Text = SPHttpUtility.HtmlEncode("* ");
							label6.Attributes.Add("style", "color:red;");
							tableCell.Controls.Add(label6);
						}
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(label2);
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						tableRow = new TableRow();
						tableRow.Attributes.Add("Colspan", "2");
						tableCell = new TableCell();
						tableCell.Attributes.Add("class", "ms-authoringcontrols");
						tableCell.Attributes.Add("width", "100%");
						tableCell.Controls.Add(inputFormCheckBox);
						tableRow.Controls.Add(tableCell);
						table.Controls.Add(tableRow);
						label2.AssociatedControlID = inputFormCheckBox.ID;
						continue;
					}
					}
					label2 = new Label();
					label2.Text = SPHttpUtility.HtmlEncode(fieldByInternalName.Title) + ":";
					TextBox textBox = new TextBox();
					textBox.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_TextBox_" + current);
					if (!string.IsNullOrEmpty(text))
					{
						if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
						{
							if (!flag)
							{
								flag = true;
							}
							CaptureViewControlReqField = null;
							controlsID.Add(textBox.ID + "|TextBox");
						}
						else if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
						{
							CaptureViewControlReqField = new Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator();
							CaptureViewControlReqField.ID = "CaptureViewControlReqField_" + textBox.ID;
							CaptureViewControlReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
							CaptureViewControlReqField.ControlToValidate = textBox.ID;
						}
					}
					tableRow = new TableRow();
					tableRow.Attributes.Add("Colspan", "2");
					tableCell = new TableCell();
					if (flag2)
					{
						Label label7 = new Label();
						label7.Text = SPHttpUtility.HtmlEncode("* ");
						label7.Attributes.Add("style", "color:red;");
						tableCell.Controls.Add(label7);
					}
					tableCell.Attributes.Add("class", "ms-authoringcontrols");
					tableCell.Attributes.Add("width", "100%");
					tableCell.Controls.Add(label2);
					tableRow.Controls.Add(tableCell);
					table.Controls.Add(tableRow);
					tableRow = new TableRow();
					tableRow.Attributes.Add("Colspan", "2");
					tableCell = new TableCell();
					tableCell.Attributes.Add("class", "ms-authoringcontrols");
					tableCell.Attributes.Add("width", "100%");
					tableCell.Controls.Add(textBox);
					if (CaptureViewControlReqField != null)
					{
						tableCell.Controls.Add(CaptureViewControlReqField);
					}
					tableRow.Controls.Add(tableCell);
					table.Controls.Add(tableRow);
					label2.AssociatedControlID = textBox.ID;
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable3)
				{
					disposable3.Dispose();
				}
			}
			if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
			{
				cv = new Microsoft.SharePoint.WebControls.InputFormCustomValidator();
				cv.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_CustomValidator_ErrorMessage);
				cv.ValidationGroup = "CaptureViewControlsValidator";
				cv.ID = "CaptureViewControls_CustomValidator";
				cv.ServerValidate += cv_ServerValidate;
				TableRow tableRow = new TableRow();
				tableRow.Attributes.Add("Colspan", "2");
				TableCell tableCell = new TableCell();
				tableCell.Attributes.Add("class", "ms-authoringcontrols");
				tableCell.Attributes.Add("width", "100%");
				tableCell.Controls.Add(cv);
				tableRow.Controls.Add(tableCell);
				table.Controls.Add(tableRow);
			}
			if (Page.IsPostBack)
			{
				Page.Validate("CaptureViewControlsValidator");
			}
		}
		catch (SPException ex)
		{
			SiteCategoryInputFormSection.Visible = false;
			ULS.SendTraceTag(926508597u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSitePanel1: An exception occured creating child controls. Setting CreateSitePanel1 to not render. Exception: " + ex.StackTrace);
		}
		catch (ArgumentException ex2)
		{
			SiteCategoryInputFormSection.Visible = false;
			ULS.SendTraceTag(926508598u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSitePanel1: An exception occured creating child controls. Setting CreateSitePanel1 to not render. Exception: " + ex2.StackTrace);
		}
		catch (Exception ex3)
		{
			SiteCategoryInputFormSection.Visible = false;
			ULS.SendTraceTag(926508599u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSitePanel1: An exception occured creating child controls. Setting CreateSitePanel1 to not render. Exception: " + ex3.StackTrace);
		}
	}

	private void cv_ServerValidate(object source, ServerValidateEventArgs args)
	{
		bool isValid = false;
		for (int i = 0; i < controlsID.Count; i = checked(i + 1))
		{
			string value = controlsID[i].Split('|')[0];
			switch (controlsID[i].Split('|')[1])
			{
			case "Choice":
			case "Lookup":
			case "TextBox":
				foreach (string key in Page.Request.Form.Keys)
				{
					if (key.Contains(value) && !string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form)))
					{
						isValid = true;
						break;
					}
				}
				break;
			case "MultiChoice":
				foreach (string key2 in Page.Request.Form.Keys)
				{
					if (key2.Contains(value) && SPRequestParameterUtility.GetValue<string>(Page.Request, key2, SPRequestParameterSource.Form).Equals("on", StringComparison.OrdinalIgnoreCase))
					{
						isValid = true;
						break;
					}
				}
				break;
			}
		}
		args.IsValid = isValid;
	}

	private void AddItemToList(SPWeb web)
	{
		if (web == null || list == null || view == null || viewFields == null || fieldNames == null || fields == null || (!bEnforceListing && !SiteDirEnforceNewListing.Checked))
		{
			return;
		}
		SPListItem sPListItem = list.AddItem();
		sPListItem["Title"] = web.Title;
		sPListItem["Description"] = web.Description;
		string url = web.Url;
		sPListItem["URL"] = url;
		StringEnumerator enumerator = fieldNames.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				SPField fieldByInternalName = fields.GetFieldByInternalName(current);
				string text = "";
				switch (fieldByInternalName.Type)
				{
				case SPFieldType.Choice:
					text = "CaptureViewControls_DropDown_" + current;
					if (FindControlOnPage(text) is DropDownList dropDownList2)
					{
						sPListItem[current] = dropDownList2.SelectedValue;
					}
					break;
				case SPFieldType.MultiChoice:
				{
					text = "CaptureViewControls_CheckBox_" + current;
					string empty = string.Empty;
					SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue();
					if (!(FindControlOnPage(text) is Microsoft.SharePoint.WebControls.InputFormCheckBoxList inputFormCheckBoxList))
					{
						break;
					}
					int count = inputFormCheckBoxList.Items.Count;
					for (int i = 0; i < count; i = checked(i + 1))
					{
						if (inputFormCheckBoxList.Items[i].Selected)
						{
							empty = inputFormCheckBoxList.Items[i].Value;
							if (!string.IsNullOrEmpty(empty))
							{
								sPFieldMultiChoiceValue.Add(empty);
							}
						}
					}
					if (sPFieldMultiChoiceValue.Count > 0)
					{
						sPListItem[current] = sPFieldMultiChoiceValue;
					}
					break;
				}
				case SPFieldType.Lookup:
					text = "CaptureViewControls_DropDown_Lookup" + current;
					if (FindControlOnPage(text) is DropDownList dropDownList)
					{
						sPListItem[current] = dropDownList.SelectedValue;
					}
					break;
				case SPFieldType.Boolean:
					text = "CaptureViewControls_CheckBox_Boolean" + current;
					if (FindControlOnPage(text) is Microsoft.SharePoint.WebControls.InputFormCheckBox inputFormCheckBox)
					{
						if (inputFormCheckBox.Checked)
						{
							sPListItem[current] = "true";
						}
						else
						{
							sPListItem[current] = "false";
						}
					}
					break;
				default:
					text = "CaptureViewControls_TextBox_" + current;
					if (FindControlOnPage(text) is TextBox textBox)
					{
						sPListItem[current] = textBox.Text;
					}
					break;
				}
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		sPListItem.Update();
	}

	private void GetLookupFields(out string[] szChoices, out string[] szItemIds, SPFieldLookup spFieldLookup)
	{
		string lookupList = spFieldLookup.LookupList;
		string lookupField = spFieldLookup.LookupField;
		Guid uniqueID = Guid.Empty;
		try
		{
			uniqueID = new Guid(lookupList);
		}
		catch
		{
			szChoices = new string[0];
		}
		SPWeb sPWeb = SPContext.Current.Web;
		if (spFieldLookup.LookupWebId != sPWeb.ID)
		{
			try
			{
				sPWeb = SPContext.Current.Web.Site.OpenWeb(spFieldLookup.LookupWebId);
			}
			catch (Exception)
			{
				sPWeb = SPContext.Current.Web;
			}
		}
		SPList sPList = sPWeb.Lists[uniqueID];
		SPListItemCollection items = sPList.Items;
		int count = items.Count;
		szChoices = new string[count];
		szItemIds = new string[count];
		for (int i = 0; i < count; i = checked(i + 1))
		{
			SPListItem sPListItem = items[i];
			object obj2 = sPListItem[lookupField];
			szChoices[i] = ((obj2 != null) ? obj2.ToString() : "");
			szItemIds[i] = sPListItem.ID.ToString(CultureInfo.InvariantCulture);
		}
	}

	private Control FindControlOnPage(string controlId)
	{
		return FindControl("SiteCategoryInputFormSection")?.FindControl("CaptureViewControls")?.FindControl(controlId);
	}

	public void OnFormInit(object objOfInterest)
	{
	}

	public void OnFormSave(object objOfInterest)
	{
		try
		{
			SPWeb web = objOfInterest as SPWeb;
			AddItemToList(web);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(959852666u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "CreateSitePanel1: An exception occured in OnFormSave(). Exception: " + ex.ToString());
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public CreateSitePanel1()
	{
	}
}
