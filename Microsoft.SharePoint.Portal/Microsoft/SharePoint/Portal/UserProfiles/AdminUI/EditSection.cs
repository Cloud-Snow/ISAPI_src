using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditSection : ProfileAdminPage
{
	internal const string QueryString_PropName = "Name";

	private const string c_PropertyDisplayNamesHiddenFieldId = "PropDisplayNamesXml";

	private const string csReferrer = "Referrer";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputForm InputForm1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxDisplayName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRequiredFieldValidator Name_RequiredFieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRequiredFieldValidator DisplayName_RequiredFieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormRadioButtonList rbtnDefault;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOK;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButton btnDisplayNames;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	protected InputFormSectionHelpText SelectSubtypeSectionHelpText;

	protected CheckBoxList subTypesList;

	private UserProfileConfigManager m_upcm;

	private ProfilePropertyManager m_propManager;

	private CoreProperty m_Section;

	private bool m_fIsConfigObjectsLoaded;

	private ProfileType m_propProfileType;

	private bool m_fIsNew
	{
		get
		{
			return (bool)ViewState["IsNew"];
		}
		set
		{
			ViewState["IsNew"] = value;
		}
	}

	private string m_strReferrer
	{
		get
		{
			return (string)ViewState["Referrer"];
		}
		set
		{
			ViewState["Referrer"] = value;
		}
	}

	private ICollection SubtypeCollection
	{
		get
		{
			if (m_propProfileType == ProfileType.Organization)
			{
				return m_orgSubtypeCollection;
			}
			return m_userSubtypeCollection;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public EditSection()
	{
		m_fIsConfigObjectsLoaded = false;
		m_Section = null;
		m_upcm = null;
		m_propManager = null;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		InitializeComponent();
		base.OnInit(e);
	}

	private void InitializeComponent()
	{
		txtboxName.MaxLength = 50;
		txtboxDisplayName.MaxLength = 75;
		btnOK.Click += ButtonOK_Click;
		btnCancel.Click += ButtonCancel_Click;
		Name_RequiredFieldValidator.ErrorMessageLocId = LocStringId.ProfileAdmin_EditProperty_Name_Required_Text;
		DisplayName_RequiredFieldValidator.ErrorMessageLocId = LocStringId.ProfileAdmin_EditSection_DisplayName_Required_Text;
		string script = "\r\nfunction EditLanguageTextHandleReturnVal(dialogResult, retval) {\r\n\tvar formField = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode("PropDisplayNamesXml") + "');\r\n    if (retval && retval != '')\r\n    {\r\n\t    formField.value = retval;\r\n    }\r\n}\r\nfunction EditLanguageText(mode) {\r\n    var formField = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode("PropDisplayNamesXml") + "');\r\n    var txbDisplayName = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtboxDisplayName.ClientID) + "');\r\n\r\n    var args = new Array();\r\n    args[0] = formField.value;\r\n    args[1] = txbDisplayName.value;\r\n\r\n    var qry = window.location.search;\r\n    if (qry == null || qry == '' || qry.substring(0,1) != '?')\r\n        qry = '?';\r\n    qry += '&Mode=' + mode;\r\n\r\n    currentMode = mode;\r\n    EnsureScriptFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog', function () {\r\n                    var features = {width:680, height:600};\r\n                    SP.UI.ModalDialog.commonModalDialogOpen('EditPropertyNames.aspx' + qry, features, EditLanguageTextHandleReturnVal, args);\r\n     });\r\n}";
		btnDisplayNames.UseSubmitBehavior = false;
		btnDisplayNames.OnClientClick = "EditLanguageText(0);return false;";
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__PropDisplayNamesScript__", script);
		SPPageContentManager.RegisterHiddenField(Page, "PropDisplayNamesXml", SPRequestParameterUtility.GetValue<string>(Page.Request, "PropDisplayNamesXml", SPRequestParameterSource.Form));
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			m_propProfileType = ProfileType.User;
			string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileType");
			if (value == "Organization")
			{
				m_propProfileType = ProfileType.Organization;
			}
			if (!Page.IsPostBack)
			{
				if (string.IsNullOrEmpty(m_strReferrer))
				{
					string urlReferer = PageInfo.GetUrlReferer();
					if (urlReferer != null && urlReferer.Length > 0)
					{
						m_strReferrer = urlReferer;
					}
					else
					{
						m_strReferrer = null;
					}
				}
				string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "Name");
				if (value2 != null && value2.Trim().Length > 0)
				{
					_LoadSection(value2.Trim());
				}
				else
				{
					_InitNewSection();
				}
				if (m_fIsNew)
				{
					if (m_propProfileType == ProfileType.Organization)
					{
						PageTitle1.LocId = LocStringId.ProfileAdmin_EditOrgSection_PageTitle_New_Text;
						PageHeader1.LocId = LocStringId.ProfileAdmin_EditOrgSection_PageTitle_New_Text;
						InputForm1.DescriptionLocId = LocStringId.ProfileAdmin_EditOrgSection_PageDescription_New_Text;
					}
					else
					{
						PageTitle1.LocId = LocStringId.ProfileAdmin_EditUserSection_PageTitle_New_Text;
						PageHeader1.LocId = LocStringId.ProfileAdmin_EditUserSection_PageTitle_New_Text;
						InputForm1.DescriptionLocId = LocStringId.ProfileAdmin_EditUserSection_PageDescription_New_Text;
					}
				}
				else
				{
					txtboxName.Enabled = false;
					InputForm1.DescriptionLocId = LocStringId.ProfileAdmin_EditSection_PageDescription_Edit_Text;
					if (m_propProfileType == ProfileType.Organization)
					{
						PageTitle1.LocId = LocStringId.ProfileAdmin_EditOrgSection_PageTitle_Edit_Text;
						PageHeader1.LocId = LocStringId.ProfileAdmin_EditOrgSection_PageTitle_Edit_Text;
					}
					else
					{
						PageTitle1.LocId = LocStringId.ProfileAdmin_EditUserSection_PageTitle_Edit_Text;
						PageHeader1.LocId = LocStringId.ProfileAdmin_EditUserSection_PageTitle_Edit_Text;
					}
				}
				if (m_propProfileType == ProfileType.Organization)
				{
					SelectSubtypeSectionHelpText.TextLocId = LocStringId.ProfileAdmin_EditOrgSection_SubtypeSelectionSection_Help1_Text;
				}
				else
				{
					SelectSubtypeSectionHelpText.TextLocId = LocStringId.ProfileAdmin_EditUserSection_SubtypeSelectionSection_Help1_Text;
				}
				rbtnDefault.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_EditSection_Expanded_Label_Text), true.ToString()));
				rbtnDefault.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_EditSection_Collapsed_Label_Text), false.ToString()));
				rbtnDefault.Visible = false;
				_FillSubtypesCheckBoxList();
				_FillForm();
			}
		}
		catch (Exception ex)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralError_Text;
			ULS.SendTraceTag(929593651u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditSection.OnLoad(): {0}.", ex);
		}
		base.OnLoad(e);
	}

	private void _FillSubtypesCheckBoxList()
	{
		subTypesList.Items.Clear();
		if (m_userSubtypeCollection == null || m_orgSubtypeCollection == null)
		{
			_FillSubtypeCollections();
		}
		ICollection subtypeCollection = SubtypeCollection;
		foreach (ProfileSubtype item in subtypeCollection)
		{
			ListItem listItem = new ListItem(item.DisplayName, item.Name.ToString(CultureInfo.InvariantCulture));
			listItem.Selected = false;
			if (!m_fIsNew)
			{
				if (item.Properties.GetSectionById(m_Section.PropertyID) != null)
				{
					listItem.Selected = true;
				}
			}
			else if (subTypesList.Items.Count == 0)
			{
				listItem.Selected = true;
			}
			subTypesList.Items.Add(listItem);
		}
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		try
		{
			if (base.IsValid)
			{
				bool flag = true;
				if (subTypesList.Items.Count > 0)
				{
					foreach (ListItem item in subTypesList.Items)
					{
						if (item.Selected)
						{
							flag = false;
							break;
						}
					}
				}
				if (flag)
				{
					PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_NoSubtypesSelectedError_Text;
					return;
				}
				if (m_fIsNew)
				{
					_CommitNewSection();
				}
				else
				{
					_CommitUpdatedSection();
				}
				_Redirect();
			}
			else
			{
				PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralInputError_Text;
			}
		}
		catch (DuplicateEntryException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_EditSection_Duplicate_Error_Text;
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ActionAccessDenied_Text;
		}
		catch (InvalidValueException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_EditProperty_IllFormatName_Error_Text;
		}
		catch (Exception ex4)
		{
			PageLevelError1.ErrorTextLocId = (m_fIsNew ? LocStringId.ProfileAdmin_EditSection_Create_ERROR_Text : LocStringId.ProfileAdmin_EditSection_UPDATE_ERROR_Text);
			ULS.SendTraceTag(929593652u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditSection.ButtonOK_Click(): {0}.", ex4);
		}
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		_Redirect();
	}

	private void _LoadConfigObjects()
	{
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			m_upcm = new UserProfileConfigManager(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
			m_propManager = m_upcm.ProfilePropertyManager;
			m_fIsConfigObjectsLoaded = true;
		}
	}

	private void _LoadSection(string strName)
	{
		m_fIsNew = false;
		if (!m_fIsConfigObjectsLoaded)
		{
			_LoadConfigObjects();
		}
		m_Section = m_propManager.GetCoreProperties().GetSectionByName(strName);
		if (m_Section == null)
		{
			_InitNewSection();
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_EditProperty_SectionNotFound_Error_Text;
		}
	}

	private void _InitNewSection()
	{
		m_fIsNew = true;
		if (!m_fIsConfigObjectsLoaded)
		{
			_LoadConfigObjects();
		}
		CorePropertyManager coreProperties = m_propManager.GetCoreProperties();
		m_Section = coreProperties.Create(isSection: true);
	}

	private void _FillForm()
	{
		if (m_Section != null)
		{
			txtboxName.Text = Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.GetString(m_Section.Name, fHttpEncode: false);
			txtboxDisplayName.Text = m_Section.DisplayName;
			rbtnDefault.SelectedIndex = ((!m_Section.IsExpanded) ? 1 : 0);
		}
	}

	private void _CommitNewSection()
	{
		if (!m_fIsConfigObjectsLoaded)
		{
			_LoadConfigObjects();
		}
		CorePropertyManager coreProperties = m_propManager.GetCoreProperties();
		CoreProperty section = coreProperties.Create(isSection: true);
		ProfileTypeProperty profileTypeProperty = m_propManager.GetProfileTypeProperties(m_propProfileType).Create(section);
		_LoadValueFromForm(ref section);
		coreProperties.Add(section);
		m_propManager.GetProfileTypeProperties(m_propProfileType).Add(profileTypeProperty);
		_MakeTypeChangesToSection(section, profileTypeProperty);
	}

	private void _CommitUpdatedSection()
	{
		if (!m_fIsConfigObjectsLoaded)
		{
			_LoadConfigObjects();
		}
		CoreProperty section = m_propManager.GetCoreProperties().GetSectionByName(SPRequestParameterUtility.GetValue<string>(base.Request, "Name"));
		ProfileTypeProperty sectionById = m_propManager.GetProfileTypeProperties(m_propProfileType).GetSectionById(section.PropertyID);
		_LoadValueFromForm(ref section);
		_MakeTypeChangesToSection(section, sectionById);
		section.Commit();
	}

	private void _LoadValueFromForm(ref CoreProperty section)
	{
		if (m_fIsNew)
		{
			section.Name = txtboxName.Text;
		}
		section.DisplayName = txtboxDisplayName.Text;
		string text = SPRequestParameterUtility.GetValue<string>(Page.Request, "PropDisplayNamesXml", SPRequestParameterSource.Form);
		if (text != null && text.Equals("undefined", StringComparison.OrdinalIgnoreCase))
		{
			text = null;
		}
		if (!string.IsNullOrEmpty(text))
		{
			Dictionary<int, string> dictionary = LocalizedStringManager.DeserializeLocalizedStrings(text);
			section.DisplayNameLocalized.ClearAllButDefaultLanguage();
			foreach (int key in dictionary.Keys)
			{
				section.DisplayNameLocalized[key] = dictionary[key];
			}
		}
		section.DisplayName = txtboxDisplayName.Text;
	}

	private void _MakeTypeChangesToSection(CoreProperty section, ProfileTypeProperty sectionTypeProperty)
	{
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		ProfileSubtypeManager profileSubtypeManager = ProfileSubtypeManager.Get(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
		if (profileSubtypeManager == null)
		{
			return;
		}
		IList<ProfileSubtype> list = new List<ProfileSubtype>();
		for (int i = 0; i < subTypesList.Items.Count; i = checked(i + 1))
		{
			ProfileSubtype profileSubtype = profileSubtypeManager.GetProfileSubtype(subTypesList.Items[i].Value);
			if (profileSubtype == null)
			{
				continue;
			}
			bool flag = profileSubtype.Properties.GetSectionByName(section.Name) != null;
			if (subTypesList.Items[i].Selected)
			{
				if (flag)
				{
					continue;
				}
				ProfileSubtypePropertyManager profileSubtypeProperties = m_propManager.GetProfileSubtypeProperties(profileSubtype.Name);
				if (profileSubtypeProperties != null)
				{
					ProfileSubtypeProperty profileSubtypeProperty = profileSubtypeProperties.Create(sectionTypeProperty);
					if (profileSubtypeProperty != null)
					{
						profileSubtype.Properties.Add(profileSubtypeProperty);
					}
				}
			}
			else if (flag)
			{
				list.Add(profileSubtype);
			}
		}
		foreach (ProfileSubtype item in list)
		{
			item.Properties.RemoveSectionByName(section.Name);
		}
	}

	private void _Redirect()
	{
		string text = "";
		if (m_strReferrer == null || m_strReferrer.Length == 0)
		{
			string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
			text = Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPageUrl("MgrProperty.aspx") + "?FocusOn=" + SPHttpUtility.UrlKeyValueEncode(ManageProfileProperty.GeneratePropCtlID(txtboxName.Text, fIsSection: true)) + "&" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value);
		}
		else
		{
			text = m_strReferrer;
		}
		SPUtility.Redirect(text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}
}
