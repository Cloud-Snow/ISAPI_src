using System;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Portal.SiteAdmin;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.SoapServer;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.ServerAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CreateSiteCollectionPanel1 : UserControl, IFormDelegateControlSource
{
	private const string SiteDirEnforceNewListingName = "SiteDirEnforceNewListing";

	private const string siteDirectoryUrlKey = "sitedirectory";

	private const string enforceListingUrlKey = "EnforceListing";

	private const string entryRequirementsUrlKey = "EntryReq";

	private const string multiChoice = "MultiChoice";

	private const string choice = "Choice";

	private const string lookup = "Lookup";

	private const string strTextBox = "TextBox";

	private const string boolean = "Boolean";

	private const string viewsWSUrl = "_vti_bin/views.asmx";

	private const string attr_DisplayName = "DisplayName";

	private const string attr_Name = "Name";

	private const string attr_ViewFields = "ViewFields";

	private const string listsWSUrl = "_vti_bin/lists.asmx";

	private const string attr_Fields = "Fields";

	private const string attr_Type = "Type";

	private const string cvc_DropDownId = "CaptureViewControls_DropDown_";

	private const string attr_Choices = "CHOICES";

	private const string cvc_ReqFieldId = "CaptureViewControlReqField_";

	private const string cvc_CheckBoxListId = "CaptureViewControls_CheckBox_";

	private const string cvc_CheckBoxReqFieldId = "CaptureViewControlCheckBoxReqField_";

	private const string cvc_DropDownLookIpId = "CaptureViewControls_DropDown_Lookup";

	private const string attr_List = "List";

	private const string attr_ShowField = "ShowField";

	private const string attr_Required = "Required";

	private const string cvc_CheckBoxBoolId = "CaptureViewControls_CheckBox_Boolean";

	private const string cvc_TextBoxId = "CaptureViewControls_TextBox_";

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

	private PortalService m_portalService;

	private SPFarm farm = SPFarm.Local;

	private string m_strMasterSiteDir = "";

	private bool bShouldRender;

	private bool bCreateItem;

	private bool bEnforceListing;

	private string listName;

	private string EntryRequirements = string.Empty;

	private StringCollection controlsID = new StringCollection();

	private string updateItemXml = string.Empty;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		m_portalService = farm.Services.GetValue<PortalService>(string.Empty);
		if (m_portalService == null)
		{
			m_portalService = new PortalService(string.Empty, farm);
		}
		SetDefaultValues();
		ReadSiteDirectorySettingsFromUrl();
		if (string.IsNullOrEmpty(m_strMasterSiteDir))
		{
			m_strMasterSiteDir = SiteDirectoryUtil.GetMasterSiteDirectoryLocation(m_portalService);
			bEnforceListing = m_portalService.EnforceNewListingForSites;
			EntryRequirements = m_portalService.SiteDirectoryEntryRequirements;
		}
		if (string.IsNullOrEmpty(EntryRequirements))
		{
			EntryRequirements = string.Empty;
		}
		if (!string.IsNullOrEmpty(m_strMasterSiteDir))
		{
			if (m_strMasterSiteDir.EndsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				m_strMasterSiteDir = m_strMasterSiteDir.TrimEnd('/');
			}
			bShouldRender = true;
			SiteCategoryInputFormSection.Visible = true;
		}
	}

	private void SetDefaultValues()
	{
		m_strMasterSiteDir = string.Empty;
		bEnforceListing = false;
		EntryRequirements = string.Empty;
	}

	private void ReadSiteDirectorySettingsFromUrl()
	{
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "sitedirectory");
		if (value == null)
		{
			return;
		}
		if (!string.IsNullOrEmpty(value))
		{
			m_strMasterSiteDir = SPHttpUtility.UrlKeyValueDecode(value);
		}
		if (string.IsNullOrEmpty(m_strMasterSiteDir))
		{
			return;
		}
		if (SPRequestParameterUtility.GetValue<string>(Page.Request, "EnforceListing") != null)
		{
			try
			{
				bEnforceListing = SPRequestParameterUtility.GetValue<bool?>(Page.Request, "EnforceListing").Value;
			}
			catch (InvalidCastException)
			{
			}
		}
		if (SPRequestParameterUtility.GetValue<string>(Page.Request, "EntryReq") == null)
		{
			return;
		}
		try
		{
			int value2 = SPRequestParameterUtility.GetValue<int?>(Page.Request, "EntryReq").Value;
			if (value2 >= 0 && value2 <= 2)
			{
				EntryRequirements = ((Microsoft.SharePoint.Portal.SiteAdmin.SiteDirectoryEntryRequirements)value2).ToString();
			}
		}
		catch (InvalidCastException)
		{
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		try
		{
			RenderChildControls();
			if (Page.IsPostBack)
			{
				ULS.SendTraceTag(926508409u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSiteCollectionPanel1: Item added to list.");
			}
		}
		catch (SoapServerException ex)
		{
			SiteCategoryInputFormSection.Visible = false;
			ULS.SendTraceTag(926508410u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSiteCollectionPanel1: A SOAPServer exception occured in Site Categories panel. Setting CreateSiteCollectionPanel1 to not render. Exception: " + ex.Message + "...Stack Trace: " + ex.StackTrace);
		}
		catch (XmlException ex2)
		{
			SiteCategoryInputFormSection.Visible = false;
			ULS.SendTraceTag(926508592u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSiteCollectionPanel1: An XML exception occured in Site Categories panel. Setting CreateSiteCollectionPanel1 to not render. Exception: " + ex2.Message + "...Stack Trace: " + ex2.StackTrace);
		}
		catch (Exception ex3)
		{
			SiteCategoryInputFormSection.Visible = false;
			ULS.SendTraceTag(926508593u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "CreateSiteCollectionPanel1: An exception occured in Site Categories panel. Setting CreateSiteCollectionPanel1 to not render. Exception: " + ex3.Message + "...Stack Trace: " + ex3.StackTrace);
		}
	}

	private void RenderChildControls()
	{
		if (!bShouldRender || string.IsNullOrEmpty(m_strMasterSiteDir))
		{
			return;
		}
		SiteDirEnforceNewListing.Visible = !bEnforceListing;
		string text = "";
		bool flag = false;
		if (!string.IsNullOrEmpty(EntryRequirements))
		{
			text = EntryRequirements;
		}
		string captureViewName = null;
		SiteDirectoryUtil.GetSiteDirectoryListInfo(m_strMasterSiteDir, out listName, out captureViewName);
		if (string.IsNullOrEmpty(listName) || string.IsNullOrEmpty(captureViewName))
		{
			return;
		}
		Lists lists = new Lists();
		XmlNode xmlNode = null;
		Views views = new Views();
		XmlNode xmlNode2 = null;
		XmlNode xmlNode3 = null;
		StringCollection stringCollection = new StringCollection();
		string text2 = "";
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			views.Credentials = CredentialCache.DefaultCredentials;
			views.Url = StringUtils.ConcatUrls(m_strMasterSiteDir, "_vti_bin/views.asmx");
			xmlNode2 = views.GetViewCollection(listName);
		}
		checked
		{
			if (xmlNode2 != null)
			{
				XmlNodeList childNodes = xmlNode2.ChildNodes;
				for (int i = 0; i < childNodes.Count; i++)
				{
					if (childNodes[i].Attributes["DisplayName"] != null && childNodes[i].Attributes["DisplayName"].Value.Equals(captureViewName) && childNodes[i].Attributes["Name"] != null)
					{
						text2 = childNodes[i].Attributes["Name"].Value;
					}
				}
			}
			if (string.IsNullOrEmpty(text2))
			{
				return;
			}
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				views.Credentials = CredentialCache.DefaultCredentials;
				views.Url = StringUtils.ConcatUrls(m_strMasterSiteDir, "_vti_bin/views.asmx");
				xmlNode3 = views.GetView(listName, text2);
			}
			if (xmlNode3 != null)
			{
				XmlNodeList childNodes2 = xmlNode3["ViewFields"].ChildNodes;
				foreach (XmlNode item4 in childNodes2)
				{
					if (item4.Attributes["Name"] != null)
					{
						stringCollection.Add(item4.Attributes["Name"].Value);
					}
				}
			}
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				lists.Credentials = CredentialCache.DefaultCredentials;
				lists.Url = StringUtils.ConcatUrls(m_strMasterSiteDir, "_vti_bin/lists.asmx");
				xmlNode = lists.GetList(listName);
			}
			if (xmlNode == null)
			{
				return;
			}
			XmlNodeList childNodes3 = xmlNode["Fields"].ChildNodes;
			string text3 = "";
			Table table = new Table();
			table.Attributes.Add("width", "100%");
			CaptureViewControls.Controls.Add(table);
			Label label = new Label();
			label.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.CreateSiteCollectionPanel_SelectOneCategory));
			bool flag2 = false;
			if (text.Equals(Microsoft.SharePoint.Portal.SiteAdmin.SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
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
			if (text.Equals(Microsoft.SharePoint.Portal.SiteAdmin.SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
			{
				flag2 = true;
			}
			string text4 = "";
			if (Page.IsPostBack)
			{
				updateItemXml += "<Batch OnError='Continue'>";
				updateItemXml += "<Method ID='1' Cmd='New'>";
				foreach (string key in Page.Request.Form.Keys)
				{
					if (key.Contains("SiteDirEnforceNewListing") && SPRequestParameterUtility.GetValue<string>(Page.Request, key, SPRequestParameterSource.Form) != null)
					{
						bCreateItem = true;
					}
				}
			}
			StringEnumerator enumerator2 = stringCollection.GetEnumerator();
			try
			{
				while (enumerator2.MoveNext())
				{
					string current = enumerator2.Current;
					foreach (XmlNode item5 in childNodes3)
					{
						if (!item5.Attributes["Name"].Value.Equals(current))
						{
							continue;
						}
						text3 = item5.Attributes["Type"].Value;
						ULS.SendTraceTag(1698247525u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "CreateSiteCollectionPanel1.RenderChildControls: Rendering control for field '{0}' of type '{1}'.", item5.Name, text3);
						switch (text3)
						{
						case "Choice":
						{
							DropDownList dropDownList2 = new DropDownList();
							dropDownList2.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_DropDown_" + current);
							Label label2 = new Label();
							label2.Text = SPHttpUtility.HtmlEncode(item5.Attributes["DisplayName"].Value) + ":";
							XmlNodeList childNodes5 = item5["CHOICES"].ChildNodes;
							foreach (XmlNode item6 in childNodes5)
							{
								string innerText2 = item6.InnerText;
								ListItem item3 = new ListItem(innerText2, innerText2);
								dropDownList2.Items.Add(item3);
							}
							if (!string.IsNullOrEmpty(text))
							{
								if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
								{
									if (!flag)
									{
										if (!Page.IsPostBack && dropDownList2.Items.Count > 0)
										{
											dropDownList2.Items[0].Selected = true;
										}
										flag = true;
									}
									CaptureViewControlReqField = null;
									controlsID.Add(dropDownList2.ID + "|Choice");
								}
								else if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
								{
									if (dropDownList2.Items.Count > 0)
									{
										dropDownList2.Items[0].Selected = true;
									}
									CaptureViewControlReqField = new Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator();
									CaptureViewControlReqField.ID = "CaptureViewControlReqField_" + dropDownList2.ID;
									CaptureViewControlReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
									CaptureViewControlReqField.ControlToValidate = dropDownList2.ID;
								}
							}
							TableRow tableRow = new TableRow();
							TableCell tableCell = new TableCell();
							tableRow.Attributes.Add("Colspan", "2");
							tableCell.Attributes.Add("width", "100%");
							if (flag2)
							{
								Label label7 = new Label();
								label7.Text = SPHttpUtility.HtmlEncode("* ");
								label7.Attributes.Add("style", "color:red;");
								tableCell.Controls.Add(label7);
							}
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(label2);
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							tableRow = new TableRow();
							tableCell = new TableCell();
							tableRow.Attributes.Add("Colspan", "2");
							tableCell.Attributes.Add("width", "100%");
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(dropDownList2);
							if (CaptureViewControlReqField != null)
							{
								tableCell.Controls.Add(CaptureViewControlReqField);
							}
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							label2.AssociatedControlID = dropDownList2.ID;
							if (!Page.IsPostBack || (!bCreateItem && !bEnforceListing))
							{
								break;
							}
							text4 = "CaptureViewControls_DropDown_" + current;
							foreach (string key2 in Page.Request.Form.Keys)
							{
								if (key2.Contains(text4))
								{
									updateItemXml = updateItemXml + "<Field Name='" + HttpEncodingUtility.HtmlAttributeEncode(current) + "'>";
									updateItemXml += SPHttpUtility.HtmlEncode(SPRequestParameterUtility.GetValue<string>(Page.Request, key2, SPRequestParameterSource.Form));
									updateItemXml += "</Field>";
									break;
								}
							}
							break;
						}
						case "MultiChoice":
						{
							Microsoft.SharePoint.WebControls.InputFormCheckBoxList inputFormCheckBoxList = new Microsoft.SharePoint.WebControls.InputFormCheckBoxList();
							inputFormCheckBoxList.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_CheckBox_" + current);
							inputFormCheckBoxList.Attributes.Add("class", "ms-authoringcontrols");
							Label label2 = new Label();
							label2.Text = SPHttpUtility.HtmlEncode(item5.Attributes["DisplayName"].Value) + ":";
							XmlNodeList childNodes4 = item5["CHOICES"].ChildNodes;
							StringCollection stringCollection2 = new StringCollection();
							foreach (XmlNode item7 in childNodes4)
							{
								string innerText = item7.InnerText;
								stringCollection2.Add(innerText);
								ListItem item2 = new ListItem(SPHttpUtility.HtmlEncode(innerText), innerText);
								inputFormCheckBoxList.Items.Add(item2);
							}
							ViewState["CaptureViewControls_CheckBox_" + current] = stringCollection2;
							if (!string.IsNullOrEmpty(text))
							{
								if (text.Equals(SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
								{
									if (!flag)
									{
										if (!Page.IsPostBack && inputFormCheckBoxList.Items.Count > 0)
										{
											inputFormCheckBoxList.Items[0].Selected = true;
										}
										flag = true;
									}
									CaptureViewControlCheckBoxReqField = null;
									controlsID.Add(inputFormCheckBoxList.ID + "|MultiChoice");
								}
								else if (text.Equals(SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
								{
									if (inputFormCheckBoxList.Items.Count > 0)
									{
										inputFormCheckBoxList.Items[0].Selected = true;
									}
									CaptureViewControlCheckBoxReqField = new InputFormCheckBoxListValidator();
									CaptureViewControlCheckBoxReqField.ID = "CaptureViewControlCheckBoxReqField_" + inputFormCheckBoxList.ID;
									CaptureViewControlCheckBoxReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
									CaptureViewControlCheckBoxReqField.ControlToValidate = inputFormCheckBoxList.ID;
									CaptureViewControlCheckBoxReqField.EnableClientScript = true;
								}
							}
							TableRow tableRow = new TableRow();
							TableCell tableCell = new TableCell();
							tableRow.Attributes.Add("Colspan", "2");
							tableCell.Attributes.Add("width", "100%");
							if (flag2)
							{
								Label label5 = new Label();
								label5.Text = SPHttpUtility.HtmlEncode("* ");
								label5.Attributes.Add("style", "color:red;");
								tableCell.Controls.Add(label5);
							}
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(label2);
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							tableRow = new TableRow();
							tableCell = new TableCell();
							tableRow.Attributes.Add("Colspan", "2");
							tableCell.Attributes.Add("width", "100%");
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(inputFormCheckBoxList);
							if (CaptureViewControlCheckBoxReqField != null)
							{
								tableCell.Controls.Add(CaptureViewControlCheckBoxReqField);
							}
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							if (!Page.IsPostBack || (!bCreateItem && !bEnforceListing))
							{
								break;
							}
							text4 = "CaptureViewControls_CheckBox_" + current;
							string empty = string.Empty;
							SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue();
							foreach (string key3 in Page.Request.Form.Keys)
							{
								if (key3.Contains(text4) && SPRequestParameterUtility.GetValue<string>(Page.Request, key3, SPRequestParameterSource.Form).Equals("on", StringComparison.OrdinalIgnoreCase))
								{
									StringCollection stringCollection3 = ViewState[text4] as StringCollection;
									int index = Convert.ToInt16(key3.Substring(key3.Length - 1), NumberFormatInfo.CurrentInfo);
									empty = stringCollection3[index];
									if (!string.IsNullOrEmpty(empty))
									{
										sPFieldMultiChoiceValue.Add(empty);
									}
								}
							}
							if (sPFieldMultiChoiceValue.Count > 0)
							{
								updateItemXml = updateItemXml + "<Field Name='" + HttpEncodingUtility.HtmlAttributeEncode(current) + "'>";
								updateItemXml += SPHttpUtility.HtmlEncode(sPFieldMultiChoiceValue.ToString());
								updateItemXml += "</Field>";
							}
							break;
						}
						case "Lookup":
						{
							DropDownList dropDownList = new DropDownList();
							dropDownList.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_DropDown_Lookup" + current);
							Label label2 = new Label();
							label2.Text = SPHttpUtility.HtmlEncode(item5.Attributes["DisplayName"].Value) + ":";
							string[] szChoices = null;
							string[] szItemIds = null;
							GetLookupFields(out szChoices, out szItemIds, item5.Attributes["List"].Value, item5.Attributes["ShowField"].Value);
							bool flag3 = "TRUE" == item5.Attributes["Required"].Value;
							if (!flag3)
							{
								dropDownList.Items.Add(new ListItem(string.Empty, string.Empty));
							}
							for (int j = 0; j < szChoices.Length; j++)
							{
								string text7 = szChoices[j];
								string value = szItemIds[j];
								ListItem item = new ListItem(text7, value);
								dropDownList.Items.Add(item);
							}
							if (!string.IsNullOrEmpty(text))
							{
								if (text.Equals(Microsoft.SharePoint.Portal.SiteAdmin.SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
								{
									if (!flag)
									{
										if (!flag3)
										{
											dropDownList.Items.RemoveAt(0);
										}
										if (!Page.IsPostBack)
										{
											dropDownList.Items[0].Selected = true;
										}
										flag = true;
									}
									CaptureViewControlReqField = null;
									controlsID.Add(dropDownList.ID + "|Lookup");
								}
								else if (text.Equals(Microsoft.SharePoint.Portal.SiteAdmin.SiteDirectoryEntryRequirements.AllSiteDirectoryCatMandatory.ToString()))
								{
									if (!flag3)
									{
										dropDownList.Items.RemoveAt(0);
									}
									dropDownList.Items[0].Selected = true;
									CaptureViewControlReqField = new Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator();
									CaptureViewControlReqField.ID = "CaptureViewControlReqField_" + dropDownList.ID;
									CaptureViewControlReqField.ErrorMessage = StringResourceManager.GetString(LocStringId.CaptureViewControl_RequiredField_NotEntered);
									CaptureViewControlReqField.ControlToValidate = dropDownList.ID;
								}
							}
							TableRow tableRow = new TableRow();
							TableCell tableCell = new TableCell();
							tableRow.Attributes.Add("Colspan", "2");
							tableCell.Attributes.Add("width", "100%");
							if (flag2)
							{
								Label label4 = new Label();
								label4.Text = SPHttpUtility.HtmlEncode("* ");
								label4.Attributes.Add("style", "color:red;");
								tableCell.Controls.Add(label4);
							}
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(label2);
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							tableRow = new TableRow();
							tableCell = new TableCell();
							tableRow.Attributes.Add("Colspan", "2");
							tableCell.Attributes.Add("width", "100%");
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(dropDownList);
							if (CaptureViewControlReqField != null)
							{
								tableCell.Controls.Add(CaptureViewControlReqField);
							}
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							label2.AssociatedControlID = dropDownList.ID;
							if (!Page.IsPostBack || (!bCreateItem && !bEnforceListing))
							{
								break;
							}
							text4 = "CaptureViewControls_DropDown_Lookup" + current;
							foreach (string key4 in Page.Request.Form.Keys)
							{
								if (key4.Contains(text4))
								{
									updateItemXml = updateItemXml + "<Field Name='" + HttpEncodingUtility.HtmlAttributeEncode(current) + "'>";
									updateItemXml += SPHttpUtility.HtmlEncode(SPRequestParameterUtility.GetValue<string>(Page.Request, key4, SPRequestParameterSource.Form));
									updateItemXml += "</Field>";
									break;
								}
							}
							break;
						}
						case "Boolean":
							if (!Page.IsPostBack)
							{
								Microsoft.SharePoint.WebControls.InputFormCheckBox inputFormCheckBox = new Microsoft.SharePoint.WebControls.InputFormCheckBox();
								inputFormCheckBox.Attributes.Add("class", "ms-authoringcontrols");
								inputFormCheckBox.ID = HttpEncodingUtility.HtmlAttributeEncode("CaptureViewControls_CheckBox_Boolean" + current);
								Label label2 = new Label();
								label2.Text = SPHttpUtility.HtmlEncode(item5.Attributes["DisplayName"].Value) + ":";
								TableRow tableRow = new TableRow();
								tableRow.Attributes.Add("Colspan", "2");
								TableCell tableCell = new TableCell();
								if (flag2)
								{
									Label label6 = new Label();
									label6.Text = SPHttpUtility.HtmlEncode("* ");
									label6.Attributes.Add("style", "color:red;");
									tableCell.Controls.Add(label6);
								}
								tableCell.Attributes.Add("width", "100%");
								tableCell.Attributes.Add("class", "ms-authoringcontrols");
								tableCell.Controls.Add(label2);
								tableRow.Controls.Add(tableCell);
								table.Controls.Add(tableRow);
								tableRow = new TableRow();
								tableCell = new TableCell();
								tableRow.Attributes.Add("Colspan", "2");
								tableCell.Attributes.Add("width", "100%");
								tableCell.Attributes.Add("class", "ms-authoringcontrols");
								tableCell.Controls.Add(inputFormCheckBox);
								tableRow.Controls.Add(tableCell);
								table.Controls.Add(tableRow);
								label2.AssociatedControlID = inputFormCheckBox.ID;
							}
							else
							{
								if (!bCreateItem && !bEnforceListing)
								{
									break;
								}
								text4 = "CaptureViewControls_CheckBox_Boolean" + current;
								foreach (string key5 in Page.Request.Form.Keys)
								{
									if (key5.Contains(text4))
									{
										updateItemXml = updateItemXml + "<Field Name='" + HttpEncodingUtility.HtmlAttributeEncode(current) + "'>";
										if (SPRequestParameterUtility.GetValue<string>(Page.Request, key5, SPRequestParameterSource.Form).Equals("on", StringComparison.OrdinalIgnoreCase))
										{
											updateItemXml += "true</Field>";
										}
										else
										{
											updateItemXml += "false</Field>";
										}
									}
								}
							}
							break;
						default:
						{
							Label label2 = new Label();
							label2.Text = SPHttpUtility.HtmlEncode(item5.Attributes["DisplayName"].Value);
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
							TableRow tableRow = new TableRow();
							tableRow.Attributes.Add("Colspan", "2");
							TableCell tableCell = new TableCell();
							if (flag2)
							{
								Label label3 = new Label();
								label3.Text = SPHttpUtility.HtmlEncode("* ");
								label3.Attributes.Add("style", "color:red;");
								tableCell.Controls.Add(label3);
							}
							tableCell.Attributes.Add("width", "100%");
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(label2);
							tableRow.Controls.Add(tableCell);
							tableCell = new TableCell();
							tableCell.Attributes.Add("width", "100%");
							tableCell.Attributes.Add("class", "ms-authoringcontrols");
							tableCell.Controls.Add(textBox);
							if (CaptureViewControlReqField != null)
							{
								tableCell.Controls.Add(CaptureViewControlReqField);
							}
							tableRow.Controls.Add(tableCell);
							table.Controls.Add(tableRow);
							label2.AssociatedControlID = textBox.ID;
							if (!Page.IsPostBack || (!bCreateItem && !bEnforceListing))
							{
								break;
							}
							text4 = "CaptureViewControls_TextBox_" + current;
							foreach (string key6 in Page.Request.Form.Keys)
							{
								if (key6.Contains(text4) && !current.Equals("OwnerNew"))
								{
									updateItemXml = updateItemXml + "<Field Name='" + HttpEncodingUtility.HtmlAttributeEncode(current) + "'>";
									updateItemXml += SPHttpUtility.HtmlEncode(SPRequestParameterUtility.GetValue<string>(Page.Request, key6, SPRequestParameterSource.Form));
									updateItemXml += "</Field>";
									break;
								}
							}
							break;
						}
						}
						break;
					}
				}
			}
			finally
			{
				if (enumerator2 is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
			if (text.Equals(Microsoft.SharePoint.Portal.SiteAdmin.SiteDirectoryEntryRequirements.OneSiteDirectoryCatMandatory.ToString()))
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
	}

	private void GetLookupFields(out string[] szChoices, out string[] szItemIds, string listID, string showField)
	{
		szChoices = new string[0];
		szItemIds = new string[0];
		Lists lists = new Lists();
		XmlNode xmlNode = null;
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			lists.Credentials = CredentialCache.DefaultCredentials;
			lists.Url = StringUtils.ConcatUrls(m_strMasterSiteDir, "_vti_bin/lists.asmx");
			xmlNode = lists.GetListItems(listID, "", null, null, "", null);
		}
		if (xmlNode != null)
		{
			string innerXml = xmlNode.InnerXml;
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(innerXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlElement documentElement = xmlDocument.DocumentElement;
			int count = documentElement.ChildNodes.Count;
			szChoices = new string[count];
			szItemIds = new string[count];
			for (int i = 0; i < count; i = checked(i + 1))
			{
				object value = documentElement.ChildNodes[i].Attributes["ows_" + showField].Value;
				szChoices[i] = ((value != null) ? value.ToString() : "");
				value = documentElement.ChildNodes[i].Attributes["ows_ID"].Value;
				szItemIds[i] = ((value != null) ? value.ToString() : "");
			}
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

	private void AddItemToList(SPSite site)
	{
		EnsureChildControls();
		if (!bCreateItem && !bEnforceListing)
		{
			return;
		}
		if (string.IsNullOrEmpty(updateItemXml))
		{
			ULS.SendTraceTag(959852660u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Unexpected, "Update xml is unexpectedly empty.  No update performed.");
			return;
		}
		string text = string.Empty;
		string text2 = string.Empty;
		SPUser sPUser = null;
		if (site.RootWeb != null)
		{
			text = site.RootWeb.Title;
			text2 = site.RootWeb.Description;
			SPWeb web = SPContext.Current.Web;
			if (web != null)
			{
				sPUser = web.CurrentUser;
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			updateItemXml += "<Field Name='Title'>";
			updateItemXml += SPHttpUtility.HtmlEncode(text);
			updateItemXml += "</Field>";
		}
		if (!string.IsNullOrEmpty(text2))
		{
			updateItemXml += "<Field Name='Description'>";
			updateItemXml += SPHttpUtility.HtmlEncode(text2);
			updateItemXml += "</Field>";
		}
		string url = site.Url;
		if (!string.IsNullOrEmpty(url))
		{
			updateItemXml += "<Field Name='URL'>";
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue();
			sPFieldUrlValue.Url = url;
			sPFieldUrlValue.Description = url;
			updateItemXml += SPHttpUtility.HtmlEncode(sPFieldUrlValue.ToString());
			updateItemXml += "</Field>";
		}
		if (sPUser != null)
		{
			updateItemXml += "<Field Name='OwnerNew'>";
			updateItemXml = updateItemXml + "-1;#" + SPHttpUtility.HtmlEncode(sPUser.LoginName);
			updateItemXml += "</Field>";
		}
		updateItemXml += "</Method></Batch>";
		Lists lists = new Lists();
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml(updateItemXml);
		XmlNode documentElement = xmlDocument.DocumentElement;
		using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
		{
			lists.Credentials = CredentialCache.DefaultCredentials;
			lists.Url = StringUtils.ConcatUrls(m_strMasterSiteDir, "_vti_bin/lists.asmx");
			XmlNode xmlNode = lists.UpdateListItems(listName, documentElement);
			if (xmlNode != null)
			{
				ULS.SendTraceTag(959852661u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "Adding site directory item with title of \"{0}\" completed: {1}", text, xmlNode.OuterXml);
			}
			else
			{
				ULS.SendTraceTag(959852662u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Medium, "Adding site directory item with title of \"{0}\" completed.", text);
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="objOfInterest"></param>
	public void OnFormInit(object objOfInterest)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="objOfInterest"></param>
	public void OnFormSave(object objOfInterest)
	{
		try
		{
			if (objOfInterest == null)
			{
				ULS.SendTraceTag(959852663u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Unexpected, "objOfInterest parameter for OnFormSave method is null.  No update performed.");
			}
			else if (objOfInterest is SPSite site)
			{
				AddItemToList(site);
			}
			else
			{
				ULS.SendTraceTag(959852664u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Unexpected, "objOfInterest parameter for OnFormSave method is not of type SPSite.  No update performed.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(959852665u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "CreateSiteCollectionPanel1: An exception occured in OnFormSave(). Exception: " + ex.ToString());
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public CreateSiteCollectionPanel1()
	{
	}
}
