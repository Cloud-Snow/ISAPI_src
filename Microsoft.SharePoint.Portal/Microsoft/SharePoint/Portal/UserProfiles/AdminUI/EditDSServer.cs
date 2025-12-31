using System;
using System.Collections;
using System.Collections.Generic;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.Net;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditDSServer : ProfileAdminPage
{
	private enum EditDSError
	{
		DCNotFound,
		InvalidDomainName,
		DomainNotFound,
		DomainControllerNotFound,
		ConnectionNotCurrent,
		BDCMetadataDeleted,
		FailtoFindDC,
		FailtoGetSearchBase,
		DSServerUnavailable,
		DSServerEmpty,
		InvalidDNSyntax,
		InvalidUserFilter,
		SearchBaseNotWithinServer,
		FailToValidateSearch,
		NoReturnOnSampleSearch,
		InvalidTrustedProvider,
		NOPAGELEVEERROR
	}

	private const string bdc1to1ImageName = "bdc1to1.gif";

	private const string bdc1tomImageName = "bdc1tom.gif";

	private const string strBogusPassword = "_---------_";

	private const string strWarningMsg = "WrnMsg";

	private const string strBypassValidationAndDiscover = "Bypass";

	private const string strBypassValidationAndDiscover_No = "No";

	private const string strBypassValidationAndDiscover_Yes = "Yes";

	private const string strVSPickedEntity = "ViewStateForPickedEntity";

	private const string filterLDAPOrganizationalUnitChildren = "(objectClass=organizationalUnit)";

	private const string filterLDAPOrganizationalUnitAndPersonChildren = "(|(objectClass=OrganizationalUnit)(objectClass=OrganizationalPerson)(objectClass=container))";

	private const string filterLDAPAllChildren = "(objectClass=*)";

	private const string filterLDAPCrossRefContainer = "(objectClass=crossRefContainer)";

	private const string filterLDAPRootDSE = "(cn=RootDSE)";

	private const string strCredentialChanged = "CredentialChanged";

	private const int kDefaultMaxContainers = 1000;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormDropDownList drpType;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxConnName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.EntityPicker entityPicker;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Label labelEntity;

	protected Button populateButton;

	protected Button populateButtonPostback;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormDropDownList drpAppFilter;

	protected InputFormDropDownList drpClaimProviderId;

	protected InputFormDropDownList drpClaimProviderType;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormDropDownList drpUPPropName1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormDropDownList drpUPPropName2;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnOneToOne;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnOneToMany;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxServerForestName;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnAutodetectDC;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtnSpecifyDC;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxDomainControllerName;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator DC_FieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxProviderName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxUsernameMap;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxPort;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxLDAPFilter;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOK;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	protected PageLevelError ContainerTreeError;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRequiredFieldValidator Conn_RequiredFieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator DS_FieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator Server_FieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRequiredFieldValidator ProviderName_RequiredFieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRequiredFieldValidator UsernameMap_RequiredFieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormRangeValidator Port_RangeValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator AppFilter_FieldValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkboxUseSSL;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox chkboxUseDisabledFilter;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormSectionHelpText Help1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormSectionHelpText Help2;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormSectionHelpText Help3;

	protected InputFormSectionHelpText Help_ExistingContainers;

	protected DomainListTreeView treeViewDomainList;

	private IView entityViewSpecificFinder;

	private IView entityViewFinder;

	private IIdentifierCollection entityIdentifiers;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxUsername;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxPassword;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtboxConfirmPassword;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection DomainSettingsSection;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection ContainersSection;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormSection BDCSettingsSection;

	private string strPageLevelErrorText = string.Empty;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Image bdc1to1image;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Image bdc1tomimage;

	private static readonly Regex regEx = new Regex("[Dd][Cc]=(([^\\x2C]|(\\\\\\x2C))+)", RegexOptions.Compiled | RegexOptions.RightToLeft | RegexOptions.CultureInvariant);

	private List<DirectoryServiceNamingContext> m_namingContexts;

	private IMetadataCatalog metadataCatalog;

	private bool IsUserCredentialChanged
	{
		get
		{
			if (ViewState["CredentialChanged"] == null)
			{
				IsUserCredentialChanged = false;
			}
			return (bool)ViewState["CredentialChanged"];
		}
		set
		{
			ViewState["CredentialChanged"] = value;
		}
	}

	private bool m_fIsNewDomain
	{
		get
		{
			if (ViewState["IsNew"] == null)
			{
				m_fIsNewDomain = false;
			}
			return (bool)ViewState["IsNew"];
		}
		set
		{
			ViewState["IsNew"] = value;
		}
	}

	private IMetadataCatalog MetadataCatalog
	{
		get
		{
			if (metadataCatalog == null)
			{
				metadataCatalog = BdcUtility.GetMetadataCatalog();
			}
			return metadataCatalog;
		}
	}

	private ConnectionType ConnectionType => (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);

	private bool IsAD
	{
		get
		{
			ConnectionType connectionType = ConnectionType;
			if (connectionType != ConnectionType.ActiveDirectory && connectionType != ConnectionType.ActiveDirectoryLogon && connectionType != ConnectionType.ActiveDirectoryResource)
			{
				return connectionType == ConnectionType.ActiveDirectoryImport;
			}
			return true;
		}
	}

	private bool IsADResource => ConnectionType == ConnectionType.ActiveDirectoryResource;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public EditDSServer()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		InitializeComponent();
		base.OnInit(e);
		ScriptManager current = ScriptManager.GetCurrent(Page);
		if (current != null)
		{
			UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
			current.AsyncPostBackTimeout = currentApplicationProxy.ImportConnAsyncTimeout;
		}
	}

	protected override bool CheckForProfileSynchronizationRunning()
	{
		return !ProfileAdminPage.CurrentApplicationProxy.NoILMUsed;
	}

	protected override bool CheckForExternalProfileSynchronization()
	{
		return true;
	}

	protected override bool CheckForSyncServiceRunning()
	{
		return !ProfileAdminPage.CurrentApplicationProxy.NoILMUsed;
	}

	private void InitializeComponent()
	{
		if (!base.IsPostBack)
		{
			if (!ProfileAdminPage.CurrentApplicationProxy.NoILMUsed)
			{
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.ActiveDirectory), 1.ToString(CultureInfo.InvariantCulture.NumberFormat)));
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.ActiveDirectoryLogon), 2.ToString(CultureInfo.InvariantCulture.NumberFormat)));
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.ActiveDirectoryResource), 3.ToString(CultureInfo.InvariantCulture.NumberFormat)));
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.BusinessDataCatalog), 4.ToString(CultureInfo.InvariantCulture.NumberFormat)));
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.LdapIBMDirectoryServer), 6.ToString(CultureInfo.InvariantCulture.NumberFormat)));
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.LdapEdirectory), 5.ToString(CultureInfo.InvariantCulture.NumberFormat)));
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.LdapIPlanet), 7.ToString(CultureInfo.InvariantCulture.NumberFormat)));
			}
			else
			{
				drpType.Items.Add(new ListItem(AdminUIGlobal.GetLocalizedDSTypeString(ConnectionType.ActiveDirectoryImport), 8.ToString(CultureInfo.InvariantCulture.NumberFormat)));
			}
		}
		txtboxConnName.MaxLength = 155;
		txtboxServerForestName.MaxLength = 1024;
		txtboxDomainControllerName.MaxLength = 1024;
		txtboxProviderName.MaxLength = 255;
		drpType.SelectedIndexChanged += TypeSelection_Changed;
		drpClaimProviderType.SelectedIndexChanged += ClaimProviderTypeSelection_Changed;
		entityViewSpecificFinder = null;
		entityViewFinder = null;
		entityIdentifiers = null;
		if (!base.IsPostBack)
		{
			TypeSelection_Changed(null, null);
			ClaimProviderTypeSelection_Changed(null, null);
		}
		Help_ExistingContainers.Visible = false;
	}

	private void UserCredentialChanged(object sender, EventArgs e)
	{
		IsUserCredentialChanged = true;
	}

	internal static string GetFirstAttributeValue(SearchResultAttributeCollection attributes, string strAttributeName)
	{
		if (attributes.Values == null)
		{
			return string.Empty;
		}
		foreach (DirectoryAttribute value in attributes.Values)
		{
			if (value.Name.Equals(strAttributeName))
			{
				return GetFirstAttributeValue(value);
			}
		}
		return string.Empty;
	}

	internal static string GetFirstAttributeValue(DirectoryAttribute attribute)
	{
		if (attribute != null && attribute.Count > 0)
		{
			for (int i = 0; i < attribute.Count; i = checked(i + 1))
			{
				if (attribute[i] is string)
				{
					return (string)attribute[i];
				}
			}
		}
		return string.Empty;
	}

	internal static bool DoesAttributeHaveValue(DirectoryAttribute attribute, string strAttributeValue)
	{
		if (attribute != null && attribute.Count > 0)
		{
			for (int i = 0; i < attribute.Count; i = checked(i + 1))
			{
				if (attribute[i] is string && ((string)attribute[i]).Equals(strAttributeValue))
				{
					return true;
				}
			}
		}
		return false;
	}

	internal static IList<string> GetAttributeValues(SearchResultAttributeCollection attributes, string strAttributeName, string strPrefix)
	{
		IList<string> list = new List<string>();
		foreach (DirectoryAttribute value in attributes.Values)
		{
			if (!value.Name.Equals(strAttributeName))
			{
				continue;
			}
			for (int i = 0; i < value.Count; i = checked(i + 1))
			{
				if (value[i] is string)
				{
					string text = string.Empty;
					if (!string.IsNullOrEmpty(strPrefix))
					{
						text = strPrefix;
					}
					text += (string)value[i];
					list.Add(text);
				}
			}
		}
		return list;
	}

	internal static Guid GetObjectGuid(SearchResultAttributeCollection attributes)
	{
		if (attributes.Values == null)
		{
			return Guid.Empty;
		}
		foreach (DirectoryAttribute value in attributes.Values)
		{
			if (value.Name.Equals("objectGUID") && value.Count > 0)
			{
				byte[] b = (byte[])value[0];
				return new Guid(b);
			}
		}
		return Guid.Empty;
	}

	private void RegisterJavascript()
	{
		string script = "\r\n\t<Script language=\"javascript\">\r\n\t\tfunction OnSSLChange()\r\n\t\t{\r\n\t\t\tSSLPort = 636;\r\n\t\t\tLDAPPort = 389;\r\n\t\t\ttxtboxPort = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtboxPort.ClientID) + "');\r\n\t\t\tchkboxUseSSL = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(chkboxUseSSL.ClientID) + "');\r\n\t\t\ttxtboxPort.value = (chkboxUseSSL.checked)?SSLPort:LDAPPort;\r\n\t\t}\r\n\t\t\r\n\t\tfunction PopulateBtnClicked()\r\n\t\t{\r\n\t\t\tbtnPopulate = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(populateButton.ClientID) + "');\r\n\t\t\tbtnPostback = document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(populateButtonPostback.ClientID) + "');\r\n\t\t\tbtnPopulate.style.visibility = 'hidden';\r\n\t\t\tbtnPostback.style.display = '';\r\n\t\t\tbtnPostback.disabled = true;\r\n\t\t}\r\n\r\n\t</Script>\r\n";
		Page.ClientScript.RegisterStartupScript(GetType(), "__PageScript__", script);
	}

	protected override void OnPreRender(EventArgs e)
	{
		RegisterJavascript();
		base.OnPreRender(e);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		Page.MaintainScrollPositionOnPostBack = true;
		try
		{
			bdc1to1image.ImageUrl = ResourceFilePath.SharedLocImageUrl("bdc1to1.gif");
			bdc1tomimage.ImageUrl = ResourceFilePath.SharedLocImageUrl("bdc1tom.gif");
			if (!Page.IsPostBack)
			{
				_ResetTreeView();
				string value = SPRequestParameterUtility.GetValue<string>(base.Request, "dn");
				if (value != null && value.Trim().Length > 0)
				{
					_LoadConnectionInfoInForm(value.Trim());
				}
				else
				{
					_InitNewConnectionInForm();
				}
				IsUserCredentialChanged = false;
			}
			else
			{
				string value2 = SPRequestParameterUtility.GetValue<string>(base.Request, "dn");
				if (value2 != null && value2.Trim().Length > 0)
				{
					_LoadConnectionInfoInForm(value2.Trim());
				}
			}
		}
		catch (UIException uie)
		{
			_ProcessUIException(uie, PageLevelError1);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929593457u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.OnLoad(): {0}.", ex);
			PageLevelError1.ErrorText = ex.Message;
		}
		if (!m_fIsNewDomain)
		{
			PageTitle1.LocId = LocStringId.ProfileAdmin_EditDSServer_PageTitle_Edit_Text;
			PageHeader1.LocId = LocStringId.ProfileAdmin_EditDSServer_PageTitle_Edit_Text;
			txtboxConnName.Enabled = false;
			drpType.Enabled = false;
		}
		btnOK.Click += ButtonOK_Click;
		btnCancel.Click += ButtonCancel_Click;
		labelEntity.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_AppEntity_Label_Text));
		string text = null;
		if (entityPicker != null && !entityPicker.PickedValue.IsEmpty)
		{
			text = entityPicker.PickedValue.First.Id + ":" + entityPicker.PickedValue.Second.Id;
		}
		bool fReload = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false) != ConnectionType.BusinessDataCatalog || text != (string)ViewState["ViewStateForPickedEntity"];
		if (!m_fIsNewDomain)
		{
			fReload = false;
		}
		LoadAppEntity(fReload);
		txtboxDomainControllerName.Enabled = rbtnSpecifyDC.Checked;
		base.OnLoad(e);
	}

	protected void CustomValidatorDomainController(object source, ServerValidateEventArgs args)
	{
		Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator inputFormCustomValidator = (Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator)source;
		if (rbtnSpecifyDC.Visible && rbtnSpecifyDC.Checked && string.IsNullOrEmpty(txtboxDomainControllerName.Text.Trim()))
		{
			string errorMessage = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_CustomDC_AD_Label_Text);
			inputFormCustomValidator.ErrorMessage = errorMessage;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="source"></param>
	/// <param name="args"></param>
	protected void CustomValidatorPropertyField(object source, ServerValidateEventArgs args)
	{
		Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator inputFormCustomValidator = (Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator)source;
		UserProfileManager currentUserProfileManager = ProfileAdminPage.CurrentUserProfileManager;
		ProfileSubtypeProperty propertyByName = currentUserProfileManager.DefaultProfileSubtypeProperties.GetPropertyByName(drpUPPropName1.SelectedValue);
		string type = propertyByName.CoreProperty.Type;
		if (!entityPicker.PickedValue.IsEmpty)
		{
			string name = entityPicker.PickedValue.Second.Name;
			string entityNamespace = entityPicker.PickedValue.Second.Namespace;
			IEntity entity = BdcUtility.GetEntity(MetadataCatalog, entityNamespace, name);
			IIdentifierCollection identifiers = entity.GetIdentifiers();
			string fullName = identifiers[0].IdentifierType.FullName;
			args.IsValid = EditProperty.isAllowedMapping(type, fullName);
			if (!args.IsValid)
			{
				string format = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_Property_Invalid_Text);
				inputFormCustomValidator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, format, new object[2] { fullName, type });
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="source"></param>
	/// <param name="args"></param>
	protected void CustomValidatorPropertyField1(object source, ServerValidateEventArgs args)
	{
		Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator inputFormCustomValidator = (Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator)source;
		UserProfileManager currentUserProfileManager = ProfileAdminPage.CurrentUserProfileManager;
		ProfileSubtypeProperty propertyByName = currentUserProfileManager.DefaultProfileSubtypeProperties.GetPropertyByName(drpUPPropName2.SelectedValue);
		string type = propertyByName.CoreProperty.Type;
		if (entityPicker.PickedValue.IsEmpty)
		{
			return;
		}
		string name = entityPicker.PickedValue.Second.Name;
		string entityNamespace = entityPicker.PickedValue.Second.Namespace;
		IEntity entity = BdcUtility.GetEntity(MetadataCatalog, entityNamespace, name);
		IFilterCollection defaultFinderFilters = entity.GetDefaultFinderFilters();
		string text = string.Empty;
		foreach (UserInputFilter item in defaultFinderFilters)
		{
			if (item.Name == drpAppFilter.SelectedValue)
			{
				text = item.GetFilterValueTypeDescriptorsType().FullName;
				break;
			}
		}
		args.IsValid = EditProperty.isAllowedMapping(type, text);
		if (!args.IsValid)
		{
			string format = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_Property_Invalid_Text);
			inputFormCustomValidator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, format, new object[2] { text, type });
		}
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		populateButton.Enabled = false;
		try
		{
			strPageLevelErrorText = string.Empty;
			if (base.IsValid)
			{
				bool flag = false;
				_CheckAuthenticationType();
				if (!((!m_fIsNewDomain) ? _CommitUpdatedDC() : _CommitNewDC()))
				{
					return;
				}
			}
			else
			{
				strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_GeneralInputError_Text);
			}
		}
		catch (ThreadAbortException)
		{
		}
		catch (UnauthorizedAccessException)
		{
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_ActionAccessDenied_Text);
		}
		catch (NoJobServerException)
		{
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_NoJobServerEntry_Text);
		}
		catch (ImportInProgressException)
		{
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_ImportInProgress_NoUpdateAllowedError_Text);
		}
		catch (DuplicateEntryException)
		{
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_DUPLICATEDOMAIN_ERROR_Text);
		}
		catch (UIException uie)
		{
			_ProcessUIException(uie, PageLevelError1);
		}
		catch (InvalidAccountException ex6)
		{
			strPageLevelErrorText = ex6.Message;
		}
		catch (Exception ex7)
		{
			ULS.SendTraceTag(929593459u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.ButtonOK_Click(): {0}.", ex7);
			strPageLevelErrorText = (m_fIsNewDomain ? StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_CreateDC_ERROR_Text) : StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_UPDATEDC_ERROR_Text));
		}
		if (!string.IsNullOrEmpty(strPageLevelErrorText))
		{
			PageLevelError1.ErrorText = strPageLevelErrorText;
		}
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		string strFileName = "MgrDSServer.aspx?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", ProfileAdminPage.CurrentApplication.Id.ToString());
		SPUtility.Redirect(ResourceFilePath.LayoutsPageUrlWithSubWebAndTenantCheck(strFileName), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private void RedirectWithSmartNavigationOff(string url)
	{
		Page.MaintainScrollPositionOnPostBack = false;
		AdminUIGlobal.Redirect(this, url);
	}

	private void ClaimProviderTypeSelection_Changed(object sender, EventArgs e)
	{
		ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
		if (connectionType == ConnectionType.BusinessDataCatalog || drpClaimProviderId == null || drpClaimProviderType == null)
		{
			return;
		}
		bool flag = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false) == ConnectionType.BusinessDataCatalog;
		bool flag2 = !IsAD && !flag;
		drpClaimProviderId.Items.Clear();
		if (drpClaimProviderType.SelectedValue == ClaimsProviderConstants.Trusted)
		{
			IEnumerator<string> enumerator = SPSecurityTokenServiceManager.Local.TrustedLoginProviderNames.GetEnumerator();
			bool flag3 = false;
			if (enumerator != null)
			{
				while (enumerator.MoveNext())
				{
					drpClaimProviderId.Items.Add(new ListItem(enumerator.Current, enumerator.Current));
					flag3 = true;
				}
			}
			if (!flag3)
			{
				drpClaimProviderId.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderId_Trusted_NotFound), StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderId_Trusted_NotFound)));
			}
			drpClaimProviderId.Enabled = flag3;
			txtboxProviderName.Visible = false;
			ProviderName_RequiredFieldValidator.Enabled = false;
		}
		else if (drpClaimProviderType.SelectedValue == ClaimsProviderConstants.Forms)
		{
			IEnumerable<string> membershipResolversNamesForContext = SPFormsClaimProvider.GetMembershipResolversNamesForContext(SPAlternateUrl.ContextUri);
			bool flag4 = false;
			if (membershipResolversNamesForContext != null)
			{
				foreach (string item in membershipResolversNamesForContext)
				{
					drpClaimProviderId.Items.Add(new ListItem(item, item));
					flag4 = true;
				}
			}
			if (!flag4)
			{
				drpClaimProviderId.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderId_Trusted_NotFound), StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderId_Trusted_NotFound)));
			}
			drpClaimProviderId.Enabled = flag4;
			txtboxProviderName.Visible = false;
			ProviderName_RequiredFieldValidator.Enabled = false;
		}
		else
		{
			drpClaimProviderId.Enabled = false;
			txtboxProviderName.Visible = flag2;
			ProviderName_RequiredFieldValidator.Enabled = flag2;
		}
	}

	private void TypeSelection_Changed(object sender, EventArgs e)
	{
		bool flag = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false) == ConnectionType.BusinessDataCatalog;
		bool flag2 = !IsAD && !flag;
		AppFilter_FieldValidator.Enabled = flag;
		entityPicker.Visible = flag;
		labelEntity.Visible = flag;
		drpAppFilter.Visible = flag;
		drpUPPropName1.Visible = flag;
		drpUPPropName2.Visible = flag;
		rbtnOneToOne.Visible = flag;
		rbtnOneToMany.Visible = flag;
		if (IsAD)
		{
			if (IsADResource)
			{
				Help1.TextLocId = LocStringId.ProfileAdmin_EditDSServer_ConnSettingSection_Help1_ADResource_Text;
			}
			else
			{
				Help1.TextLocId = LocStringId.ProfileAdmin_EditDSServer_ConnSettingSection_Help1_Text;
			}
		}
		txtboxPort.Visible = !flag;
		Port_RangeValidator.Enabled = !flag;
		rbtnAutodetectDC.Visible = IsAD;
		rbtnSpecifyDC.Visible = IsAD;
		DC_FieldValidator.Visible = IsAD;
		txtboxDomainControllerName.Visible = IsAD;
		DC_FieldValidator.Enabled = rbtnSpecifyDC.Checked;
		txtboxDomainControllerName.Enabled = rbtnSpecifyDC.Checked;
		ClaimProviderTypeSelection_Changed(null, null);
		txtboxUsernameMap.Visible = flag2;
		txtboxUsernameMap.Enabled = flag2;
		UsernameMap_RequiredFieldValidator.Enabled = flag2;
		DomainSettingsSection.Visible = !flag;
		ContainersSection.Visible = !flag;
		BDCSettingsSection.Visible = flag;
		Server_FieldValidator.Enabled = !flag;
		ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
		switch (connectionType)
		{
		case ConnectionType.ActiveDirectory:
		case ConnectionType.ActiveDirectoryLogon:
		case ConnectionType.ActiveDirectoryResource:
		case ConnectionType.LdapEdirectory:
		case ConnectionType.LdapIBMDirectoryServer:
		case ConnectionType.LdapIPlanet:
		case ConnectionType.ActiveDirectoryImport:
			txtboxProviderName.Visible = flag2;
			ProviderName_RequiredFieldValidator.Enabled = flag2;
			txtboxDomainControllerName.Visible = !flag2 && connectionType != ConnectionType.ActiveDirectoryImport;
			rbtnAutodetectDC.Visible = !flag2 && connectionType != ConnectionType.ActiveDirectoryImport;
			rbtnSpecifyDC.Visible = !flag2 && connectionType != ConnectionType.ActiveDirectoryImport;
			Help1.Visible = !flag2;
			if (Help2 != null)
			{
				Help2.Visible = !flag2;
			}
			if (Help3 != null)
			{
				Help3.Visible = flag2;
			}
			if (flag2)
			{
				if (sender != null)
				{
					txtboxUsernameMap.Text = "uid";
				}
				txtboxServerForestName.LabelTextLocId = LocStringId.ProfileAdmin_EditDSServer_DomainControllerName_LDAP_Label_Text;
			}
			else if (connectionType == ConnectionType.ActiveDirectoryImport)
			{
				txtboxServerForestName.LabelTextLocId = LocStringId.ProfileAdmin_EditDSServer_ADImport_DomainControllerName_Text;
				Help1.TextLocId = LocStringId.ProfileAdmin_EditDSServer_ADImport_DomainControllerName_Text;
				chkboxUseDisabledFilter.Visible = true;
			}
			else
			{
				txtboxServerForestName.LabelTextLocId = LocStringId.ProfileAdmin_EditDSServer_DomainControllerName_AD_Label_Text;
				chkboxUseDisabledFilter.Visible = false;
			}
			txtboxUsername.Text = "";
			txtboxServerForestName.Text = "";
			txtboxPort.Text = 389.ToString();
			drpClaimProviderType.Items.Clear();
			if (!flag2)
			{
				drpClaimProviderType.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderType_Windows), ClaimsProviderConstants.Windows));
			}
			drpClaimProviderType.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderType_Forms), ClaimsProviderConstants.Forms));
			drpClaimProviderType.Items.Add(new ListItem(StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderType_Trusted), ClaimsProviderConstants.Trusted));
			txtboxLDAPFilter.Visible = connectionType == ConnectionType.ActiveDirectoryImport;
			txtboxLDAPFilter.Enabled = connectionType == ConnectionType.ActiveDirectoryImport;
			break;
		case ConnectionType.BusinessDataCatalog:
			txtboxLDAPFilter.Visible = false;
			txtboxLDAPFilter.Enabled = false;
			entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateEntitySecurity);
			entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateFindSpecificOrFindFilteredExistence);
			entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateSingleIdentifierExistence);
			if (Page.IsPostBack)
			{
				LoadAppEntity(fReload: true);
			}
			break;
		}
		if (sender != null && e != null)
		{
			_ResetTreeView();
		}
	}

	private void LoadAppEntity(bool fReload)
	{
		entityViewSpecificFinder = null;
		entityViewFinder = null;
		entityIdentifiers = null;
		if (entityPicker.PickedValue.IsNullOrEmpty)
		{
			rbtnOneToMany.Enabled = false;
			rbtnOneToOne.Enabled = false;
			return;
		}
		string name = entityPicker.PickedValue.Second.Name;
		string entityNamespace = entityPicker.PickedValue.Second.Namespace;
		IEntity entity = null;
		try
		{
			entity = BdcUtility.GetEntity(MetadataCatalog, entityNamespace, name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731229042u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.LoadAppEntity(): failed to get Entity View {0}.", ex);
			return;
		}
		if (fReload)
		{
			drpAppFilter.Items.Clear();
			try
			{
				IFilterCollection defaultFinderFilters = entity.GetDefaultFinderFilters();
				foreach (FilterBase item in defaultFinderFilters)
				{
					ComparisonFilter comparisonFilter = item as ComparisonFilter;
					if (item is WildcardFilter || (comparisonFilter != null && comparisonFilter.Operator == ComparisonFilter.Comparator.Equals))
					{
						drpAppFilter.Items.Add(new ListItem(item.FilterDescriptor.ContainsLocalizedDisplayName() ? item.FilterDescriptor.GetLocalizedDisplayName() : item.FilterDescriptor.GetDefaultDisplayName(), item.Name));
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1731229043u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.LoadAppEntity(): failed to get Filters {0}.", ex2);
			}
		}
		try
		{
			entityViewSpecificFinder = entity.GetDefaultSpecificFinderView();
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1731229044u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.LoadAppEntity(): failed to get SpecificFinder View {0}.", ex3);
		}
		try
		{
			entityViewFinder = BdcUtility.GetDefaultView(entity, MethodInstanceType.Finder);
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(1731229045u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.LoadAppEntity(): failed to get Finder View {0}.", ex4);
		}
		try
		{
			entityIdentifiers = entity.GetIdentifiers();
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(1731229046u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.LoadAppEntity(): failed to get Entity Identifiers {0}.", ex5);
			entityViewSpecificFinder = null;
		}
		string interpretedTypeName = string.Empty;
		if (entityIdentifiers != null)
		{
			interpretedTypeName = entityIdentifiers[0].IdentifierType.FullName;
		}
		if (fReload)
		{
			if (drpAppFilter.Items.Count == 0 && entityViewSpecificFinder == null)
			{
				rbtnOneToMany.Enabled = false;
				rbtnOneToOne.Enabled = false;
			}
			else if (drpAppFilter.Items.Count == 0)
			{
				rbtnOneToOne.Checked = true;
				rbtnOneToMany.Checked = false;
				rbtnOneToMany.Enabled = false;
				rbtnOneToOne.Enabled = true;
			}
			else
			{
				rbtnOneToMany.Enabled = true;
				rbtnOneToOne.Enabled = true;
			}
			drpUPPropName1.Items.Clear();
			drpUPPropName2.Items.Clear();
			UserProfileManager currentUserProfileManager = ProfileAdminPage.CurrentUserProfileManager;
			ProfileSubtypePropertyManager defaultProfileSubtypeProperties = currentUserProfileManager.DefaultProfileSubtypeProperties;
			SortedList sortedList = new SortedList();
			foreach (ProfileSubtypeProperty item2 in defaultProfileSubtypeProperties)
			{
				if (!item2.CoreProperty.IsMultivalued && item2.CoreProperty.TermSet == null && DoesPropertyTypeMatchBDCType(item2, interpretedTypeName))
				{
					sortedList.Add(item2.Name, item2.Name);
				}
			}
			foreach (string key in sortedList.Keys)
			{
				drpUPPropName1.Items.Add(new ListItem(key, key));
				if (drpAppFilter.Items.Count != 0)
				{
					drpUPPropName2.Items.Add(new ListItem(key, key));
				}
			}
		}
		string value = null;
		if (entityPicker != null)
		{
			if (!entityPicker.PickedValue.IsEmpty)
			{
				value = entityPicker.PickedValue.First.Id + ":" + entityPicker.PickedValue.Second.Id;
			}
			ViewState["ViewStateForPickedEntity"] = value;
		}
	}

	private static bool DoesPropertyTypeMatchBDCType(ProfileSubtypeProperty property, string interpretedTypeName)
	{
		bool flag = false;
		PropertyDataType propertyDataType = property.CoreProperty.DataTypes[property.CoreProperty.Type];
		if (propertyDataType.IsPerson)
		{
			if (interpretedTypeName.Equals("System.String", StringComparison.CurrentCultureIgnoreCase))
			{
				return true;
			}
			return false;
		}
		if (property.Name.Equals("PictureURL") || property.Name.Equals("SPS-LogoURL"))
		{
			return false;
		}
		string type = property.CoreProperty.Type;
		return EditProperty.isAllowedMapping(type, interpretedTypeName);
	}

	private static DSMLSyntax GetDSMLPropertyType(string interpretedTypeName)
	{
		if (interpretedTypeName.Contains("System.String"))
		{
			return DSMLSyntax.String;
		}
		if (interpretedTypeName.Contains("System.DateTime"))
		{
			return DSMLSyntax.Date;
		}
		if (interpretedTypeName.Contains("System.Boolean"))
		{
			return DSMLSyntax.Boolean;
		}
		if (interpretedTypeName.Contains("System.Int32") || interpretedTypeName.Contains("System.Int64") || interpretedTypeName.Contains("System.Int16") || interpretedTypeName.Contains("System.UInt32") || interpretedTypeName.Contains("System.UInt64") || interpretedTypeName.Contains("System.UInt16"))
		{
			return DSMLSyntax.Integer;
		}
		if (interpretedTypeName.Contains("System.Byte"))
		{
			return DSMLSyntax.Binary;
		}
		return DSMLSyntax.String;
	}

	private void _LoadConnectionInfoInForm(string strDN)
	{
		m_fIsNewDomain = false;
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		using (DS.getRevertedSecurityContextIfUnderWebContext())
		{
			UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
			ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
			Connection connection = connectionManager[strDN];
			if (connection == null)
			{
				_InitNewConnectionInForm();
				throw new UIException("no domain controller is defined for domain [" + strDN + "]", 0);
			}
			_LoadConnectionInfo(connection);
		}
	}

	private void _InitNewConnectionInForm()
	{
		m_fIsNewDomain = true;
		rbtnAutodetectDC.Checked = true;
		txtboxDomainControllerName.Enabled = false;
	}

	private void _LoadConnectionInfo(Connection connectionDataSource)
	{
		if (connectionDataSource == null)
		{
			return;
		}
		drpType.SelectedValue = ((int)connectionDataSource.Type).ToString(CultureInfo.InvariantCulture.NumberFormat);
		txtboxConnName.Text = ((connectionDataSource.DisplayName == null) ? "" : connectionDataSource.DisplayName);
		if (!Page.IsPostBack)
		{
			TypeSelection_Changed(null, null);
		}
		if (connectionDataSource.PropertyMapping != null)
		{
			PropertyMap propertyMap = connectionDataSource.PropertyMapping["SPS-ClaimProviderType"];
			if (propertyMap != null && !string.IsNullOrEmpty(propertyMap.DataSourcePropertyName))
			{
				drpClaimProviderType.SelectedValue = propertyMap.DataSourcePropertyName;
			}
			ClaimProviderTypeSelection_Changed(null, null);
			PropertyMap propertyMap2 = connectionDataSource.PropertyMapping["SPS-ClaimProviderID"];
			if (propertyMap2 != null && !string.IsNullOrEmpty(propertyMap2.DataSourcePropertyName))
			{
				drpClaimProviderId.SelectedValue = propertyMap2.DataSourcePropertyName;
			}
		}
		else if (connectionDataSource.Type == ConnectionType.ActiveDirectoryImport)
		{
			ActiveDirectoryImportConnection activeDirectoryImportConnection = connectionDataSource as ActiveDirectoryImportConnection;
			UserProfileADImportPropertyMappingCollection userProfileADImportPropertyMappingCollection = activeDirectoryImportConnection.ADImportPropertyMappings();
			UserProfileADImportPropertyMapping userProfileADImportPropertyMapping = userProfileADImportPropertyMappingCollection["SPS-ClaimProviderType"];
			if (userProfileADImportPropertyMapping != null)
			{
				drpClaimProviderType.SelectedValue = userProfileADImportPropertyMapping.ConstantMappingValue;
			}
			ClaimProviderTypeSelection_Changed(null, null);
			UserProfileADImportPropertyMapping userProfileADImportPropertyMapping2 = userProfileADImportPropertyMappingCollection["SPS-ClaimProviderID"];
			if (userProfileADImportPropertyMapping2 != null)
			{
				drpClaimProviderId.SelectedValue = userProfileADImportPropertyMapping2.ConstantMappingValue;
			}
		}
		switch (connectionDataSource.Type)
		{
		case ConnectionType.ActiveDirectoryImport:
		{
			ActiveDirectoryImportConnection activeDirectoryImportConnection2 = connectionDataSource as ActiveDirectoryImportConnection;
			txtboxLDAPFilter.Visible = true;
			txtboxLDAPFilter.Enabled = true;
			if (!Page.IsPostBack)
			{
				txtboxUsernameMap.Text = "uid";
				txtboxServerForestName.Text = ((activeDirectoryImportConnection2.Server == null) ? string.Empty : activeDirectoryImportConnection2.Server);
				chkboxUseSSL.Checked = activeDirectoryImportConnection2.UseSSL;
				chkboxUseDisabledFilter.Checked = activeDirectoryImportConnection2.UseDisabledFilter;
				bool flag = activeDirectoryImportConnection2.NamingContexts.Count > 0 && activeDirectoryImportConnection2.NamingContexts[0].PreferredDomainControllers != null && activeDirectoryImportConnection2.NamingContexts[0].PreferredDomainControllers.Count > 0 && !string.IsNullOrEmpty(activeDirectoryImportConnection2.NamingContexts[0].PreferredDomainControllers[0]);
				if (flag && activeDirectoryImportConnection2.NamingContexts[0].UseOnlyPreferredDomainControllers)
				{
					rbtnAutodetectDC.Enabled = false;
					rbtnSpecifyDC.Checked = true;
					rbtnSpecifyDC.Enabled = true;
					txtboxDomainControllerName.Enabled = true;
					chkboxUseDisabledFilter.Enabled = false;
					txtboxDomainControllerName.Text = activeDirectoryImportConnection2.NamingContexts[0].PreferredDomainControllers[0];
				}
				else
				{
					rbtnAutodetectDC.Enabled = true;
					rbtnSpecifyDC.Enabled = true;
					rbtnAutodetectDC.Checked = !flag;
					rbtnSpecifyDC.Checked = flag;
					txtboxDomainControllerName.Enabled = flag;
					chkboxUseDisabledFilter.Enabled = true;
					txtboxDomainControllerName.Text = (flag ? activeDirectoryImportConnection2.NamingContexts[0].PreferredDomainControllers[0] : "");
				}
				txtboxUsername.Text = activeDirectoryImportConnection2.AccountDomain + "\\" + activeDirectoryImportConnection2.AccountUsername;
				int num = (activeDirectoryImportConnection2.UseSSL ? 636 : 389);
				txtboxPort.Text = num.ToString(NumberFormatInfo.CurrentInfo);
				txtboxServerForestName.Enabled = false;
				txtboxLDAPFilter.Text = activeDirectoryImportConnection2.LdapFilter;
			}
			else if (activeDirectoryImportConnection2 != null)
			{
				if (rbtnSpecifyDC.Checked)
				{
					txtboxDomainControllerName.Enabled = true;
					chkboxUseDisabledFilter.Enabled = false;
				}
				else
				{
					txtboxDomainControllerName.Text = "";
					txtboxDomainControllerName.Enabled = false;
					chkboxUseDisabledFilter.Enabled = true;
				}
			}
			m_namingContexts = activeDirectoryImportConnection2.NamingContexts;
			Help_ExistingContainers.Visible = true;
			break;
		}
		case ConnectionType.ActiveDirectory:
		case ConnectionType.ActiveDirectoryLogon:
		case ConnectionType.ActiveDirectoryResource:
		case ConnectionType.LdapEdirectory:
		case ConnectionType.LdapIBMDirectoryServer:
		case ConnectionType.LdapIPlanet:
		{
			DirectoryServiceConnection directoryServiceConnection = connectionDataSource as DirectoryServiceConnection;
			ActiveDirectoryConnection activeDirectoryConnection = directoryServiceConnection as ActiveDirectoryConnection;
			chkboxUseDisabledFilter.Enabled = false;
			if (!Page.IsPostBack)
			{
				txtboxUsernameMap.Text = "uid";
				txtboxServerForestName.Text = ((directoryServiceConnection.Server == null) ? string.Empty : directoryServiceConnection.Server);
				chkboxUseSSL.Checked = directoryServiceConnection.UseSSL;
				if (activeDirectoryConnection != null)
				{
					bool flag2 = directoryServiceConnection.NamingContexts.Count > 0 && directoryServiceConnection.NamingContexts[0].PreferredDomainControllers != null && directoryServiceConnection.NamingContexts[0].PreferredDomainControllers.Count > 0 && !string.IsNullOrEmpty(directoryServiceConnection.NamingContexts[0].PreferredDomainControllers[0]);
					if (flag2 && directoryServiceConnection.NamingContexts[0].UseOnlyPreferredDomainControllers)
					{
						rbtnAutodetectDC.Enabled = false;
						rbtnSpecifyDC.Checked = true;
						rbtnSpecifyDC.Enabled = true;
						txtboxDomainControllerName.Enabled = true;
						txtboxDomainControllerName.Text = directoryServiceConnection.NamingContexts[0].PreferredDomainControllers[0];
					}
					else
					{
						rbtnAutodetectDC.Enabled = true;
						rbtnSpecifyDC.Enabled = true;
						rbtnAutodetectDC.Checked = !flag2;
						rbtnSpecifyDC.Checked = flag2;
						txtboxDomainControllerName.Enabled = flag2;
						txtboxDomainControllerName.Text = (flag2 ? directoryServiceConnection.NamingContexts[0].PreferredDomainControllers[0] : "");
					}
					txtboxUsername.Text = activeDirectoryConnection.AccountDomain + "\\" + activeDirectoryConnection.AccountUsername;
					int num2 = (activeDirectoryConnection.UseSSL ? 636 : 389);
					txtboxPort.Text = num2.ToString(NumberFormatInfo.CurrentInfo);
					txtboxServerForestName.Enabled = false;
				}
				else
				{
					LdapDirectoryConnection ldapDirectoryConnection = directoryServiceConnection as LdapDirectoryConnection;
					txtboxUsername.Text = ldapDirectoryConnection.AccountUsername;
					txtboxPort.Text = ldapDirectoryConnection.Port.ToString(NumberFormatInfo.CurrentInfo);
					txtboxProviderName.Text = ldapDirectoryConnection.ProviderName;
					rbtnAutodetectDC.Checked = true;
					rbtnSpecifyDC.Checked = false;
					txtboxDomainControllerName.Enabled = false;
					txtboxDomainControllerName.Text = "";
					txtboxServerForestName.Enabled = true;
					PropertyMap propertyMap3 = ldapDirectoryConnection.PropertyMapping["UserName"];
					if (propertyMap3 != null)
					{
						ldapDirectoryConnection.UserIDAttribute = propertyMap3.DataSourcePropertyName;
					}
					txtboxUsernameMap.Text = ldapDirectoryConnection.UserIDAttribute;
				}
			}
			else if (activeDirectoryConnection != null)
			{
				if (rbtnSpecifyDC.Checked)
				{
					txtboxDomainControllerName.Enabled = true;
				}
				else
				{
					txtboxDomainControllerName.Text = "";
					txtboxDomainControllerName.Enabled = false;
				}
			}
			m_namingContexts = directoryServiceConnection.NamingContexts;
			Help_ExistingContainers.Visible = true;
			break;
		}
		case ConnectionType.BusinessDataCatalog:
		{
			BusinessDataCatalogConnection businessDataCatalogConnection = connectionDataSource as BusinessDataCatalogConnection;
			ILobSystemInstance lobSystemInstance = null;
			IEntity entity = null;
			try
			{
				lobSystemInstance = BdcUtility.GetLobSystemInstance(MetadataCatalog, businessDataCatalogConnection.EntityNamespace, businessDataCatalogConnection.EntityName, businessDataCatalogConnection.SystemName);
				entity = BdcUtility.GetEntity(MetadataCatalog, businessDataCatalogConnection.EntityNamespace, businessDataCatalogConnection.EntityName);
			}
			catch (MetadataObjectNotFoundException)
			{
				throw new UIException(StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_EntityNotFound_Error_Text), 5);
			}
			entityPicker.PickedValue = new Pair<ILobSystemInstance, IEntity>(lobSystemInstance, entity);
			if (Page.IsPostBack)
			{
				break;
			}
			string text2 = entityPicker.PickedValue.First.Id + ":" + entityPicker.PickedValue.Second.Id;
			bool fReload = text2 != (string)ViewState["ViewStateForPickedEntity"];
			LoadAppEntity(fReload);
			if (string.IsNullOrEmpty(businessDataCatalogConnection.FilterName))
			{
				rbtnOneToOne.Checked = true;
				drpUPPropName1.SelectedValue = businessDataCatalogConnection.ProfilePropertyName;
				break;
			}
			rbtnOneToMany.Checked = true;
			try
			{
				drpAppFilter.SelectedValue = businessDataCatalogConnection.FilterName;
			}
			catch (ArgumentOutOfRangeException)
			{
				if (businessDataCatalogConnection.FilterName.Length > 0)
				{
					AppFilter_FieldValidator.ErrorMessageLocId = LocStringId.ProfileAdmin_EditDSServer_AppFilterNotFound_Error_Text;
					AppFilter_FieldValidator.IsValid = false;
				}
			}
			drpUPPropName2.SelectedValue = businessDataCatalogConnection.ProfilePropertyName;
			break;
		}
		default:
		{
			string text = string.Format(CultureInfo.CurrentCulture, "Un-recognized connection type: {0}. Ignored, fall back to AD type.", new object[1] { connectionDataSource.Type.ToString() });
			ULS.SendTraceTag(929593461u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", text);
			goto case ConnectionType.ActiveDirectory;
		}
		}
	}

	private void _AddPartitionsContainer(string forestName, string serverName, int portNumber, List<DirectoryServiceNamingContext> selectedNamingContexts, List<string> preferredDomainControllers, bool useOnlyPreferredDomainControllers)
	{
		LdapConnection ldapConnection = null;
		try
		{
			ldapConnection = new LdapConnection(new LdapDirectoryIdentifier(serverName, portNumber));
			_LoadLDAPConnection(ref ldapConnection, useOnlyPreferredDomainControllers);
			string configurationNamingContextDN = GetConfigurationNamingContextDN(ldapConnection);
			if (!string.IsNullOrEmpty(configurationNamingContextDN))
			{
				Guid configurationNamingContextObjectGuid = GetConfigurationNamingContextObjectGuid(ldapConnection, configurationNamingContextDN);
				string configurationNamingContextPartitionsDN = GetConfigurationNamingContextPartitionsDN(ldapConnection, configurationNamingContextDN);
				if (!string.IsNullOrEmpty(configurationNamingContextPartitionsDN))
				{
					List<string> list = new List<string>();
					List<string> containersExcluded = new List<string>();
					list.Add(configurationNamingContextPartitionsDN);
					selectedNamingContexts.Add(new DirectoryServiceNamingContext(configurationNamingContextDN, forestName, isDomain: false, configurationNamingContextObjectGuid, list, containersExcluded, preferredDomainControllers, useOnlyPreferredDomainControllers, isConfigurationNamingContext: true));
				}
			}
		}
		finally
		{
			ldapConnection?.Dispose();
		}
	}

	private bool _LoadAndCommitConnectionInfoFromForm(bool fNewConnection)
	{
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
		string strRedirectPage = ResourceFilePath.LayoutsPageUrlWithSubWebAndTenantCheck("MgrDSServer.aspx?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value));
		SPLongOperation sPLongOperation = new SPLongOperation(this);
		txtboxConnName.Text = txtboxConnName.Text.Trim();
		if (txtboxConnName.Text.Length > 155)
		{
			throw new UIException("Invalid input is detected!", 4);
		}
		bool result = true;
		string text = txtboxConnName.Text;
		ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
		try
		{
			int num;
			bool flag;
			bool flag2;
			string text2;
			string text3;
			string userIDAttribute;
			string text4;
			string acctUserName;
			string acctPassword;
			string acctDomain;
			int num2;
			bool flag3;
			bool flag4;
			string empty2;
			UserProfileApplicationProxy proxy2;
			DirectoryServiceConnection directoryServiceConnection;
			switch (connectionType)
			{
			case ConnectionType.ActiveDirectoryImport:
			{
				string empty3 = string.Empty;
				string empty4 = string.Empty;
				_ = string.Empty;
				_ = string.Empty;
				_ = string.Empty;
				string acctUserName2 = string.Empty;
				string acctPassword2 = string.Empty;
				string acctDomain2 = string.Empty;
				_atoiWithDefault(txtboxPort.Text, 389);
				bool useSSL = chkboxUseSSL.Checked;
				bool useDisabledFilter = chkboxUseDisabledFilter.Checked;
				bool flag5 = rbtnSpecifyDC.Checked;
				string ldapFilter = txtboxLDAPFilter.Text.Trim();
				_GetLoginSpecifications(ref acctUserName2, ref acctPassword2, ref acctDomain2);
				empty3 = txtboxServerForestName.Text.Trim();
				if (string.IsNullOrEmpty(empty3) || empty3.Length > 256 || (flag5 && (string.IsNullOrEmpty(empty4) || empty4.Length > 256)))
				{
					throw new UIException("Invalid input is detected!", 4);
				}
				UserProfileApplicationProxy proxy3 = UserProfileApplicationProxy.GetProxy(ProfileAdminPage.CurrentApplication);
				using (DS.getRevertedSecurityContextIfUnderWebContext())
				{
					UserProfileConfigManager userProfileConfigManager3 = new UserProfileConfigManager(proxy3, ProfileAdminPage.CurrentPartitionId);
					ConnectionManager connectionManager3 = userProfileConfigManager3.ConnectionManager;
					SecureString secureString2 = SPSecureString.FromString(acctPassword2);
					sPLongOperation.Begin();
					try
					{
						List<string> list5 = new List<string>();
						bool useOnlyPreferredDomainControllers2 = false;
						if (flag5)
						{
							list5.Add(empty4);
						}
						if (fNewConnection)
						{
							useOnlyPreferredDomainControllers2 = ProfileAdminPage.CurrentApplicationProxy.UseOnlyPreferredDomainControllers;
						}
						List<DirectoryServiceNamingContext> list6 = _GetSelectedNamingContextsForADImportConnection(list5, useOnlyPreferredDomainControllers2);
						if (list6.Count == 0)
						{
							throw new UIException("Connection could not be updated because no valid containers were selected.", 4);
						}
						string text6 = null;
						text6 = ((drpClaimProviderType.SelectedValue == ClaimsProviderConstants.Trusted) ? drpClaimProviderId.SelectedValue : ((!(drpClaimProviderType.SelectedValue == ClaimsProviderConstants.Forms)) ? drpClaimProviderType.SelectedValue : drpClaimProviderId.SelectedValue));
						if (fNewConnection)
						{
							Guid dcId = Guid.NewGuid();
							connectionManager3.AddActiveDirectoryImportConnection(connectionType, dcId, text, empty3, useSSL, useDisabledFilter, ldapFilter, acctDomain2, acctUserName2, secureString2, list6, drpClaimProviderType.SelectedValue, text6, null);
						}
						else if (connectionManager3[text] is ActiveDirectoryImportConnection activeDirectoryImportConnection)
						{
							activeDirectoryImportConnection.NamingContexts = list6;
							activeDirectoryImportConnection.FilterOutUnlicensed = null;
							activeDirectoryImportConnection.LdapFilter = ldapFilter;
							activeDirectoryImportConnection.UseSSL = useSSL;
							activeDirectoryImportConnection.UseDisabledFilter = useDisabledFilter;
							activeDirectoryImportConnection._SetCredentials(acctDomain2, acctUserName2, secureString2);
							activeDirectoryImportConnection.Update();
						}
					}
					catch (Exception ex3)
					{
						ErrorUtility.RedirectToStandardErrorPage(ex3.Message);
						sPLongOperation.Dispose();
						sPLongOperation = null;
					}
					finally
					{
						sPLongOperation?.End(strRedirectPage);
					}
				}
				break;
			}
			case ConnectionType.ActiveDirectory:
			case ConnectionType.ActiveDirectoryLogon:
			case ConnectionType.ActiveDirectoryResource:
			case ConnectionType.LdapEdirectory:
				num = ((connectionType == ConnectionType.LdapEdirectory) ? 1 : 0);
				goto IL_0379;
			case ConnectionType.LdapIBMDirectoryServer:
			case ConnectionType.LdapIPlanet:
				num = 1;
				goto IL_0379;
			case ConnectionType.BusinessDataCatalog:
				{
					Pair<ILobSystemInstance, IEntity> pickedValue = entityPicker.PickedValue;
					string systemName = string.Empty;
					string entityName = string.Empty;
					string filterName = string.Empty;
					string entityNamespace = string.Empty;
					string empty = string.Empty;
					if (!pickedValue.IsNullOrEmpty)
					{
						systemName = pickedValue.First.Name;
						entityName = pickedValue.Second.Name;
						entityNamespace = pickedValue.Second.Namespace;
					}
					else
					{
						result = false;
					}
					if (rbtnOneToOne.Checked)
					{
						filterName = string.Empty;
						empty = drpUPPropName1.SelectedValue;
					}
					else
					{
						if (drpAppFilter.SelectedValue.Length > 0)
						{
							filterName = drpAppFilter.SelectedValue;
						}
						else
						{
							result = false;
							AppFilter_FieldValidator.IsValid = false;
							AppFilter_FieldValidator.ErrorMessageLocId = LocStringId.ProfileAdmin_EditDSServer_FilterNameRequired_Error_Text;
						}
						empty = drpUPPropName2.SelectedValue;
					}
					UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(ProfileAdminPage.CurrentApplication);
					using (DS.getRevertedSecurityContextIfUnderWebContext())
					{
						UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(proxy, ProfileAdminPage.CurrentPartitionId);
						ConnectionManager connectionManager = userProfileConfigManager.ConnectionManager;
						string name = entityIdentifiers[0].Name;
						string fullName = entityIdentifiers[0].IdentifierType.FullName;
						List<string> list = new List<string>();
						List<DSMLAttribute> list2 = new List<DSMLAttribute>();
						if (entityViewFinder != null)
						{
							foreach (IField field in entityViewFinder.Fields)
							{
								if (string.CompareOrdinal(field.Name, name) != 0)
								{
									ITypeDescriptor typeDescriptor = field.TypeDescriptor;
									string typeName = typeDescriptor.TypeName;
									DSMLSyntax dSMLPropertyType = GetDSMLPropertyType(typeName);
									DSMLAttribute dSMLAttribute = new DSMLAttribute();
									dSMLAttribute.Indexible = false;
									dSMLAttribute.Name = field.Name;
									dSMLAttribute.ID = field.Name;
									dSMLAttribute.SingleValued = true;
									dSMLAttribute.Syntax = dSMLPropertyType;
									list2.Add(dSMLAttribute);
									list.Add(field.Name);
									DSMLAttribute dSMLAttribute2 = new DSMLAttribute();
									dSMLAttribute2.Indexible = false;
									dSMLAttribute2.Name = field.Name + "(M)";
									dSMLAttribute2.ID = field.Name + "(M)";
									dSMLAttribute2.SingleValued = false;
									dSMLAttribute2.Syntax = dSMLPropertyType;
									list2.Add(dSMLAttribute2);
									if (string.CompareOrdinal(typeName, fullName) == 0)
									{
										DSMLAttribute dSMLAttribute3 = new DSMLAttribute();
										dSMLAttribute3.Indexible = false;
										dSMLAttribute3.Name = field.Name + "(R)";
										dSMLAttribute3.ID = field.Name + "(R)";
										dSMLAttribute3.SingleValued = true;
										dSMLAttribute3.Syntax = DSMLSyntax.DN;
										list2.Add(dSMLAttribute3);
									}
								}
							}
						}
						if (entityViewSpecificFinder != null)
						{
							foreach (IField field2 in entityViewSpecificFinder.Fields)
							{
								if (string.CompareOrdinal(field2.Name, name) != 0 && !list.Contains(field2.Name))
								{
									ITypeDescriptor typeDescriptor2 = field2.TypeDescriptor;
									string typeName2 = typeDescriptor2.TypeName;
									DSMLSyntax dSMLPropertyType2 = GetDSMLPropertyType(typeName2);
									DSMLAttribute dSMLAttribute4 = new DSMLAttribute();
									dSMLAttribute4.Indexible = false;
									dSMLAttribute4.Name = field2.Name;
									dSMLAttribute4.ID = field2.Name;
									dSMLAttribute4.SingleValued = true;
									dSMLAttribute4.Syntax = dSMLPropertyType2;
									list2.Add(dSMLAttribute4);
									list.Add(field2.Name);
									DSMLAttribute dSMLAttribute5 = new DSMLAttribute();
									dSMLAttribute5.Indexible = false;
									dSMLAttribute5.Name = field2.Name + "(M)";
									dSMLAttribute5.ID = field2.Name + "(M)";
									dSMLAttribute5.SingleValued = false;
									dSMLAttribute5.Syntax = dSMLPropertyType2;
									list2.Add(dSMLAttribute5);
									if (string.CompareOrdinal(typeName2, fullName) == 0)
									{
										DSMLAttribute dSMLAttribute6 = new DSMLAttribute();
										dSMLAttribute6.Indexible = false;
										dSMLAttribute6.Name = field2.Name + "(R)";
										dSMLAttribute6.ID = field2.Name + "(R)";
										dSMLAttribute6.SingleValued = true;
										dSMLAttribute6.Syntax = DSMLSyntax.DN;
										list2.Add(dSMLAttribute6);
									}
								}
							}
						}
						DSMLAttribute dSMLAttribute7 = new DSMLAttribute();
						dSMLAttribute7.Indexible = true;
						dSMLAttribute7.Name = "SPS-DistinguishedName";
						dSMLAttribute7.ID = "SPS-DistinguishedName";
						dSMLAttribute7.SingleValued = true;
						dSMLAttribute7.Syntax = DSMLSyntax.String;
						list2.Add(dSMLAttribute7);
						sPLongOperation.Begin();
						try
						{
							if (fNewConnection)
							{
								BusinessDataCatalogConnection businessDataCatalogConnection = connectionManager.AddBusinessDataCatalogConnection(text, systemName, entityName, entityNamespace, empty, filterName, name, list2);
								break;
							}
							Connection connection = connectionManager[text];
							if (connection != null && connection is BusinessDataCatalogConnection businessDataCatalogConnection2)
							{
								businessDataCatalogConnection2.FilterName = filterName;
								businessDataCatalogConnection2.ProfilePropertyName = empty;
								businessDataCatalogConnection2.EntityNamespace = entityNamespace;
								connection.Update();
							}
						}
						catch (Exception ex)
						{
							ErrorUtility.RedirectToStandardErrorPage(ex.Message);
							sPLongOperation.Dispose();
							sPLongOperation = null;
						}
						finally
						{
							sPLongOperation?.End(strRedirectPage);
						}
					}
					break;
				}
				IL_0379:
				flag = (byte)num != 0;
				flag2 = connectionType == ConnectionType.ActiveDirectory || connectionType == ConnectionType.ActiveDirectoryLogon || connectionType == ConnectionType.ActiveDirectoryResource || connectionType == ConnectionType.ActiveDirectoryImport;
				text2 = string.Empty;
				text3 = string.Empty;
				empty2 = string.Empty;
				userIDAttribute = (flag ? txtboxUsernameMap.Text : string.Empty);
				text4 = string.Empty;
				if (flag)
				{
					if (txtboxProviderName.Visible)
					{
						text4 = txtboxProviderName.Text.Trim();
					}
					else if (drpClaimProviderId.Enabled)
					{
						text4 = drpClaimProviderId.SelectedValue.Trim();
					}
				}
				acctUserName = string.Empty;
				acctPassword = string.Empty;
				acctDomain = string.Empty;
				num2 = _atoiWithDefault(txtboxPort.Text, 389);
				flag3 = chkboxUseSSL.Checked;
				flag4 = flag2 && rbtnSpecifyDC.Checked;
				_GetLoginSpecifications(ref acctUserName, ref acctPassword, ref acctDomain);
				if (flag2)
				{
					num2 = (flag3 ? 636 : 389);
					text2 = txtboxServerForestName.Text.Trim();
					if (flag4)
					{
						text3 = txtboxDomainControllerName.Text.Trim();
						empty2 = text3;
					}
					else
					{
						empty2 = text2;
					}
				}
				else
				{
					empty2 = txtboxServerForestName.Text.Trim();
				}
				if ((!flag2) ? (string.IsNullOrEmpty(empty2) || empty2.Length > 256 || string.IsNullOrEmpty(text4) || text4.Length > 255) : (string.IsNullOrEmpty(text2) || text2.Length > 256 || (flag4 && (string.IsNullOrEmpty(text3) || text3.Length > 256))))
				{
					throw new UIException("Invalid input is detected!", 4);
				}
				directoryServiceConnection = null;
				proxy2 = UserProfileApplicationProxy.GetProxy(ProfileAdminPage.CurrentApplication);
				using (DS.getRevertedSecurityContextIfUnderWebContext())
				{
					UserProfileConfigManager userProfileConfigManager2 = new UserProfileConfigManager(proxy2, ProfileAdminPage.CurrentPartitionId);
					ConnectionManager connectionManager2 = userProfileConfigManager2.ConnectionManager;
					SecureString secureString = SPSecureString.FromString(acctPassword);
					List<string> list3 = new List<string>();
					bool useOnlyPreferredDomainControllers = false;
					if (flag2)
					{
						if (flag4)
						{
							list3.Add(text3);
							useOnlyPreferredDomainControllers = ((!fNewConnection) ? (rbtnSpecifyDC.Checked && !rbtnAutodetectDC.Enabled) : ProfileAdminPage.CurrentApplicationProxy.UseOnlyPreferredDomainControllers);
						}
						if (fNewConnection)
						{
							text2 = _GetForestDNSName(text2, empty2, num2, useOnlyPreferredDomainControllers);
							txtboxServerForestName.Text = text2;
						}
					}
					sPLongOperation.Begin();
					try
					{
						List<DirectoryServiceNamingContext> list4 = _GetSelectedNamingContexts(list3, useOnlyPreferredDomainControllers);
						if (list4.Count == 0)
						{
							throw new UIException("Connection could not be updated because no containers were selected.", 4);
						}
						if (flag2)
						{
							_AddPartitionsContainer(text2, empty2, num2, list4, list3, useOnlyPreferredDomainControllers);
						}
						if (fNewConnection)
						{
							string text5 = null;
							text5 = ((drpClaimProviderType.SelectedValue == ClaimsProviderConstants.Trusted) ? drpClaimProviderId.SelectedValue : ((!(drpClaimProviderType.SelectedValue == ClaimsProviderConstants.Forms)) ? drpClaimProviderType.SelectedValue : drpClaimProviderId.SelectedValue));
							if (flag)
							{
								directoryServiceConnection = connectionManager2.AddLdapConnection(connectionType, text, empty2, num2, flag3, acctUserName, secureString, userIDAttribute, text4, list4, drpClaimProviderType.SelectedValue, text5);
							}
							else
							{
								directoryServiceConnection = connectionManager2.AddActiveDirectoryConnection(connectionType, text, text2, flag3, acctDomain, acctUserName, secureString, list4, drpClaimProviderType.SelectedValue, text5);
							}
							break;
						}
						Connection connection2 = connectionManager2[text];
						if (connection2 != null)
						{
							directoryServiceConnection = connection2 as DirectoryServiceConnection;
							directoryServiceConnection.UseSSL = flag3;
							directoryServiceConnection.NamingContexts = list4;
							if (flag2)
							{
								ActiveDirectoryConnection activeDirectoryConnection = (ActiveDirectoryConnection)directoryServiceConnection;
								activeDirectoryConnection.Server = text2;
								activeDirectoryConnection.SetCredentials(acctDomain, acctUserName, secureString);
							}
							else
							{
								LdapDirectoryConnection ldapDirectoryConnection = (LdapDirectoryConnection)directoryServiceConnection;
								ldapDirectoryConnection.Server = empty2;
								ldapDirectoryConnection.ProviderName = text4;
								ldapDirectoryConnection.Port = num2;
								ldapDirectoryConnection.SetCredentials(acctUserName, secureString);
							}
							connection2.Update();
						}
					}
					catch (Exception ex2)
					{
						ErrorUtility.RedirectToStandardErrorPage(ex2.Message);
						sPLongOperation.Dispose();
						sPLongOperation = null;
					}
					finally
					{
						sPLongOperation?.End(strRedirectPage);
					}
				}
				break;
			}
		}
		catch (UIException uie)
		{
			_ProcessUIException(uie, PageLevelError1);
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(1714643557u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer._LoadAndCommitConnectionInfoFromForm(): {0}.", ex4);
			PageLevelError1.ErrorText = ex4.Message;
		}
		return result;
	}

	private int _atoiWithDefault(string Text, int nDef)
	{
		if (Text.Trim().Length != 0)
		{
			return Convert.ToInt32(Text, NumberFormatInfo.CurrentInfo);
		}
		return nDef;
	}

	private bool _CheckAuthenticationType()
	{
		if (drpClaimProviderType.SelectedValue != ClaimsProviderConstants.Windows && !drpClaimProviderId.Enabled)
		{
			throw new UIException(StringResourceManager.GetString(LocStringId.ProfileAdmin_ClaimProviderId_Trusted_NotFound), 15);
		}
		return true;
	}

	private bool _CommitNewDC()
	{
		return _LoadAndCommitConnectionInfoFromForm(fNewConnection: true);
	}

	private bool _CommitUpdatedDC()
	{
		return _LoadAndCommitConnectionInfoFromForm(fNewConnection: false);
	}

	public void SelectAll(object sender, EventArgs args)
	{
		if (treeViewDomainList.Nodes == null)
		{
			return;
		}
		foreach (TreeNode node in treeViewDomainList.Nodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)node;
			domainListTreeNode.Checked = true;
			_ProcessNodeCheckedState(domainListTreeNode, fReCalculateParentCheckedState: false);
		}
	}

	protected void TreeNode_SelectionChange(object sender, EventArgs e)
	{
		if (treeViewDomainList != null && treeViewDomainList.Nodes.Count != 0)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)treeViewDomainList.SelectedNode;
			domainListTreeNode.Checked = !domainListTreeNode.Checked;
			if (domainListTreeNode.ChildNodes.Count == 0)
			{
				_ProcessLeafNodeCheckedState(domainListTreeNode, fReCalculateParentCheckedState: true);
			}
			else
			{
				_ProcessNonLeafNodeCheckedState(domainListTreeNode);
			}
			domainListTreeNode.Selected = false;
		}
	}

	protected void TreeNode_Expanded(object sender, TreeNodeEventArgs e)
	{
		if (e != null && e.Node != null)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)e.Node;
			if (domainListTreeNode != null && !domainListTreeNode.IsExpanded)
			{
				ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
				bool useOnlyPreferredDomainControllers = (connectionType == ConnectionType.ActiveDirectory || connectionType == ConnectionType.ActiveDirectoryImport) && rbtnSpecifyDC.Checked && ProfileAdminPage.CurrentApplicationProxy.UseOnlyPreferredDomainControllers;
				_AddChildren(domainListTreeNode, domainListTreeNode.childBaseQuery, domainListTreeNode.dnsRoot, domainListTreeNode.childLDAPFilter, useOnlyPreferredDomainControllers);
			}
		}
	}

	protected void PopulateContainers(object sender, EventArgs args)
	{
		if (txtboxPassword.Text != txtboxConfirmPassword.Text)
		{
			ContainerTreeError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_Schedule_PasswordMismatched_Error_Text);
			return;
		}
		Help_ExistingContainers.Visible = false;
		_ResetTreeView();
		int portNumber = _atoiWithDefault(txtboxPort.Text, 389);
		string server = ((rbtnSpecifyDC.Visible && rbtnSpecifyDC.Checked) ? txtboxDomainControllerName.Text.Trim() : txtboxServerForestName.Text.Trim());
		try
		{
			ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
			bool flag = connectionType == ConnectionType.ActiveDirectory || connectionType == ConnectionType.ActiveDirectoryImport;
			bool useOnlyPreferredDomainControllers = ((!txtboxConnName.Enabled) ? (rbtnSpecifyDC.Checked && !rbtnAutodetectDC.Enabled) : (flag && rbtnSpecifyDC.Checked && ProfileAdminPage.CurrentApplicationProxy.UseOnlyPreferredDomainControllers));
			LdapConnection ldapConnection = new LdapConnection(new LdapDirectoryIdentifier(server, portNumber));
			_LoadLDAPConnection(ref ldapConnection, useOnlyPreferredDomainControllers);
			_GetContainersAndFillTreeView(ldapConnection, useOnlyPreferredDomainControllers);
			switch (treeViewDomainList.Nodes.Count)
			{
			case 1:
				if (treeViewDomainList.Nodes[0].ChildNodes.Count != 0)
				{
					break;
				}
				goto case 0;
			case 0:
				ContainerTreeError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_NoContainers_Error_Text);
				break;
			}
		}
		catch (UIException uie)
		{
			_ProcessUIException(uie, ContainerTreeError);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1634023029u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer.PopulateContainers(): {0}.", ex);
			ContainerTreeError.ErrorText = ex.Message;
		}
	}

	internal static string GetForestDNSNameFromDN(string forestDistinguishedName)
	{
		MatchCollection matchCollection = regEx.Matches(forestDistinguishedName);
		StringBuilder stringBuilder = new StringBuilder();
		foreach (Match item in matchCollection)
		{
			string value = item.Groups[1].ToString();
			stringBuilder.Insert(0, ".");
			stringBuilder.Insert(0, value);
		}
		if (stringBuilder.Length == 0)
		{
			return string.Empty;
		}
		stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		return stringBuilder.ToString();
	}

	internal static string GetForestDNSName(LdapConnection ldapConnection)
	{
		SearchRequest request = new SearchRequest(string.Empty, "(cn=RootDSE)", SearchScope.Base, "rootDomainNamingContext");
		SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(request);
		if (searchResponse.Entries.Count > 0)
		{
			DirectoryAttribute directoryAttribute = searchResponse.Entries[0].Attributes["rootDomainNamingContext"];
			object[] values = directoryAttribute.GetValues(typeof(string));
			if (values.Length > 0)
			{
				return GetForestDNSNameFromDN(directoryAttribute.GetValues(typeof(string)).GetValue(0).ToString());
			}
		}
		return string.Empty;
	}

	private string _GetForestDNSName(string forestName, string serverName, int portNumber, bool useOnlyPreferredDomainControllers)
	{
		LdapConnection ldapConnection = null;
		try
		{
			ldapConnection = new LdapConnection(new LdapDirectoryIdentifier(serverName, portNumber));
			_LoadLDAPConnection(ref ldapConnection, useOnlyPreferredDomainControllers);
			string forestDNSName = GetForestDNSName(ldapConnection);
			if (!string.IsNullOrEmpty(forestDNSName))
			{
				return forestDNSName;
			}
			return forestName;
		}
		finally
		{
			ldapConnection?.Dispose();
		}
	}

	private static string GetConfigurationNamingContextDN(LdapConnection ldapConnection)
	{
		SearchRequest request = new SearchRequest(string.Empty, "(cn=RootDSE)", SearchScope.Base, "configurationNamingContext");
		SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(request);
		if (searchResponse.Entries.Count > 0)
		{
			DirectoryAttribute directoryAttribute = searchResponse.Entries[0].Attributes["configurationNamingContext"];
			object[] values = directoryAttribute.GetValues(typeof(string));
			if (values.Length > 0)
			{
				return directoryAttribute.GetValues(typeof(string)).GetValue(0).ToString();
			}
		}
		return string.Empty;
	}

	private static Guid GetConfigurationNamingContextObjectGuid(LdapConnection ldapConnection, string configurationNamingContextDN)
	{
		if (!string.IsNullOrEmpty(configurationNamingContextDN))
		{
			SearchRequest request = new SearchRequest(configurationNamingContextDN, "(objectClass=*)", SearchScope.Base, "objectGuid");
			SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(request);
			if (searchResponse.Entries.Count > 0)
			{
				return GetObjectGuid(searchResponse.Entries[0].Attributes);
			}
		}
		return Guid.Empty;
	}

	private static string GetConfigurationNamingContextPartitionsDN(LdapConnection ldapConnection)
	{
		return GetConfigurationNamingContextPartitionsDN(ldapConnection, GetConfigurationNamingContextDN(ldapConnection));
	}

	private static string GetConfigurationNamingContextPartitionsDN(LdapConnection ldapConnection, string configurationNamingContextDN)
	{
		if (!string.IsNullOrEmpty(configurationNamingContextDN))
		{
			SearchRequest request = new SearchRequest(configurationNamingContextDN, "(objectClass=crossRefContainer)", SearchScope.OneLevel, "distinguishedName");
			SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(request);
			if (searchResponse.Entries.Count > 0)
			{
				DirectoryAttribute directoryAttribute = searchResponse.Entries[0].Attributes["distinguishedName"];
				object[] values = directoryAttribute.GetValues(typeof(string));
				if (values.Length > 0)
				{
					return directoryAttribute.GetValues(typeof(string)).GetValue(0).ToString();
				}
			}
		}
		return string.Empty;
	}

	private void _GetContainersAndFillTreeView(LdapConnection ldapConnection, bool useOnlyPreferredDomainControllers)
	{
		ConnectionType connectionType = ConnectionType;
		bool isAD = IsAD;
		if (ldapConnection == null)
		{
			return;
		}
		SearchResponse searchResponse = null;
		try
		{
			string empty = string.Empty;
			string empty2 = string.Empty;
			SearchScope searchScope;
			if (isAD)
			{
				empty = "(objectClass=*)";
				empty2 = GetConfigurationNamingContextPartitionsDN(ldapConnection);
				searchScope = SearchScope.OneLevel;
			}
			else if (connectionType == ConnectionType.LdapEdirectory)
			{
				empty = "(objectClass=*)";
				empty2 = string.Empty;
				searchScope = SearchScope.OneLevel;
			}
			else
			{
				empty = "(objectClass=*)";
				empty2 = string.Empty;
				searchScope = SearchScope.Base;
			}
			SearchRequest searchRequest = new SearchRequest(empty2, empty, searchScope, (string[])null);
			searchRequest.SizeLimit = 1000;
			searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
		}
		catch (DirectoryOperationException ex)
		{
			searchResponse = (SearchResponse)ex.Response;
			if (searchResponse == null || searchResponse.Entries.Count < 1)
			{
				throw new UIException(ex.Message, 4);
			}
		}
		catch (LdapException ex2)
		{
			throw new UIException(ex2.Message, 4);
		}
		finally
		{
			if (searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
			{
				if (isAD)
				{
					_AddADTopLevelNodeToTreeView(searchResponse.Entries, useOnlyPreferredDomainControllers);
				}
				else
				{
					_AddLDapTopLevelNodesToTreeView(searchResponse.Entries[0], connectionType, useOnlyPreferredDomainControllers);
				}
			}
		}
		treeViewDomainList.CollapseAll();
		ldapConnection?.Dispose();
	}

	private void _ResetTreeView()
	{
		treeViewDomainList.Nodes.Clear();
	}

	private void _GetLoginSpecifications(ref string acctUserName, ref string acctPassword, ref string acctDomain)
	{
		acctUserName = string.Empty;
		acctPassword = string.Empty;
		acctDomain = string.Empty;
		acctUserName = txtboxUsername.Text;
		acctPassword = txtboxPassword.Text;
		if (IsAD)
		{
			if (!acctUserName.Contains("\\"))
			{
				throw new ArgumentException("account");
			}
			acctDomain = acctUserName.Substring(0, acctUserName.IndexOf('\\'));
			acctUserName = acctUserName.Substring(checked(acctUserName.IndexOf('\\') + 1));
		}
	}

	private void _LoadLDAPConnection(ref LdapConnection ldapConnection, bool useOnlyPreferredDomainControllers)
	{
		bool flag = chkboxUseSSL.Checked;
		try
		{
			if (ldapConnection != null)
			{
				string acctUserName = string.Empty;
				string acctPassword = string.Empty;
				string acctDomain = string.Empty;
				_GetLoginSpecifications(ref acctUserName, ref acctPassword, ref acctDomain);
				NetworkCredential credential;
				if (string.IsNullOrEmpty(acctDomain))
				{
					credential = new NetworkCredential(acctUserName, acctPassword);
					ldapConnection.AuthType = System.DirectoryServices.Protocols.AuthType.Basic;
				}
				else
				{
					credential = new NetworkCredential(acctUserName, acctPassword, acctDomain);
				}
				ldapConnection.Credential = credential;
				ldapConnection.SessionOptions.ProtocolVersion = 3;
				UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
				ldapConnection.Timeout = new TimeSpan(0, 0, currentApplicationProxy.LdapConnectionTimeout);
				if (useOnlyPreferredDomainControllers)
				{
					ldapConnection.SessionOptions.ReferralChasing = ReferralChasingOptions.None;
				}
				if (flag)
				{
					ldapConnection.SessionOptions.SecureSocketLayer = true;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929593462u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditDSServer._LoadLDAPConnection(): {0}.", ex);
			throw new UIException("Fail to discover domain controller for specified domain!", 6, ex);
		}
	}

	private void _AddADTopLevelNodeToTreeView(SearchResultEntryCollection responseEntries, bool useOnlyPreferredDomainControllers)
	{
		if (responseEntries == null)
		{
			return;
		}
		foreach (SearchResultEntry responseEntry in responseEntries)
		{
			SearchResultAttributeCollection attributes = responseEntry.Attributes;
			bool flag = true;
			string text = responseEntry.DistinguishedName;
			string text2 = responseEntry.DistinguishedName;
			string childLDAPFilter = "(objectClass=*)";
			string text3 = txtboxServerForestName.Text.Trim();
			DirectoryAttribute attribute = attributes["systemFlags"];
			string firstAttributeValue = GetFirstAttributeValue(attribute);
			if (firstAttributeValue.Length < 1 || !firstAttributeValue.Equals("3"))
			{
				flag = false;
			}
			else
			{
				string firstAttributeValue2 = GetFirstAttributeValue(attributes, "nCName");
				if (firstAttributeValue2.Length > 0)
				{
					text = firstAttributeValue2;
				}
				string firstAttributeValue3 = GetFirstAttributeValue(attributes, "name");
				if (firstAttributeValue3.Length > 0)
				{
					text2 = firstAttributeValue3;
				}
				string firstAttributeValue4 = GetFirstAttributeValue(attributes, "dnsRoot");
				if (firstAttributeValue4.Length > 0)
				{
					text3 = firstAttributeValue4;
				}
				ConnectionType connectionType = ConnectionType;
				if (connectionType == ConnectionType.ActiveDirectoryImport && !text3.Equals(txtboxServerForestName.Text.Trim(), StringComparison.CurrentCultureIgnoreCase))
				{
					flag = false;
				}
				childLDAPFilter = "(|(objectClass=OrganizationalUnit)(objectClass=OrganizationalPerson)(objectClass=container))";
			}
			if (flag)
			{
				DomainListTreeNode domainListTreeNode = new DomainListTreeNode(text2, text, text, text);
				domainListTreeNode.childLDAPFilter = childLDAPFilter;
				domainListTreeNode.dnsRoot = text3;
				domainListTreeNode.rootServer = ((rbtnSpecifyDC.Visible && rbtnSpecifyDC.Checked) ? txtboxDomainControllerName.Text.Trim() : txtboxServerForestName.Text.Trim());
				domainListTreeNode.domainName = text2;
				_AddBaseEntryObjects(domainListTreeNode, useOnlyPreferredDomainControllers);
				treeViewDomainList.Nodes.Add(domainListTreeNode);
				_AddFirstChild(domainListTreeNode, responseEntry);
				if (_IsNodeIsParentOfSelectedNamingContexts(domainListTreeNode.namingContext, domainListTreeNode.containerName))
				{
					domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Partial;
					_AddChildren(domainListTreeNode, domainListTreeNode.childBaseQuery, domainListTreeNode.dnsRoot, domainListTreeNode.childLDAPFilter, useOnlyPreferredDomainControllers);
					_SetParentNodeState(domainListTreeNode);
				}
			}
		}
	}

	private void _AddLDapTopLevelNodesToTreeView(SearchResultEntry entry, ConnectionType type, bool useOnlyPreferredDomainControllers)
	{
		if (entry == null)
		{
			return;
		}
		IList<string> list;
		if (type == ConnectionType.LdapEdirectory)
		{
			list = new List<string>();
			list.Add(entry.DistinguishedName);
			if (list.Count == 0)
			{
				list = GetAttributeValues(entry.Attributes, "o", "o=");
			}
		}
		else
		{
			list = GetAttributeValues(entry.Attributes, "namingContexts", null);
			if (list.Count == 0)
			{
				list = GetAttributeValues(entry.Attributes, "namingcontexts", null);
			}
		}
		foreach (string item in list)
		{
			DomainListTreeNode domainListTreeNode = new DomainListTreeNode(item, item, item, item);
			domainListTreeNode.childLDAPFilter = "(objectClass=*)";
			domainListTreeNode.dnsRoot = txtboxServerForestName.Text.Trim();
			domainListTreeNode.rootServer = ((rbtnSpecifyDC.Visible && rbtnSpecifyDC.Checked) ? txtboxDomainControllerName.Text.Trim() : txtboxServerForestName.Text.Trim());
			domainListTreeNode.domainName = item;
			_AddBaseEntryObjects(domainListTreeNode, useOnlyPreferredDomainControllers);
			treeViewDomainList.Nodes.Add(domainListTreeNode);
			_AddFirstChild(domainListTreeNode, entry);
			if (_IsNodeIsParentOfSelectedNamingContexts(domainListTreeNode.namingContext, domainListTreeNode.containerName))
			{
				domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Partial;
				_AddChildren(domainListTreeNode, domainListTreeNode.childBaseQuery, domainListTreeNode.dnsRoot, domainListTreeNode.childLDAPFilter, useOnlyPreferredDomainControllers);
				_SetParentNodeState(domainListTreeNode);
			}
		}
	}

	private void _AddFirstChild(DomainListTreeNode node, SearchResultEntry entry)
	{
		string text = GetFirstAttributeValue(entry.Attributes, "name");
		string text2 = entry.DistinguishedName;
		if (string.IsNullOrEmpty(text2))
		{
			text2 = node.containerName;
		}
		if (string.IsNullOrEmpty(text))
		{
			text = text2;
		}
		DomainListTreeNode domainListTreeNode = new DomainListTreeNode(text, "", node.containerName, node.namingContext);
		node.ChildNodes.Add(domainListTreeNode);
		if (node.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked || _IsNodeInSelectedNamingContexts(domainListTreeNode.namingContext, domainListTreeNode.containerName))
		{
			domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
		}
		domainListTreeNode.IsExpandable = false;
		if (ProfileAdminPage.CurrentApplicationProxy.NoILMUsed)
		{
			domainListTreeNode.SelectAction = TreeNodeSelectAction.None;
		}
	}

	private void _DoLdapDirectorySearch(string parentQueryBase, string serverName, string rootServer, int nPortNumber, string filter, int nSearchResultsSize, bool fUsingRootServer, SearchScope scope, bool useOnlyPreferredDomainControllers, ref SearchResponse searchResponse, ref string serverToUse)
	{
		string server = (useOnlyPreferredDomainControllers ? rootServer : serverName);
		LdapConnection ldapConnection = new LdapConnection(new LdapDirectoryIdentifier(server, nPortNumber));
		_LoadLDAPConnection(ref ldapConnection, useOnlyPreferredDomainControllers);
		serverToUse = (useOnlyPreferredDomainControllers ? rootServer : serverName);
		if (ldapConnection == null)
		{
			return;
		}
		SearchRequest searchRequest = new SearchRequest(parentQueryBase, filter, scope, (string[])null);
		searchRequest.SizeLimit = nSearchResultsSize;
		bool flag = false;
		try
		{
			searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
		}
		catch (DirectoryOperationException ex)
		{
			searchResponse = (SearchResponse)ex.Response;
			if (searchResponse == null || searchResponse.Entries.Count < 1)
			{
				throw new UIException(ex.Message, 4);
			}
		}
		catch (LdapException ex2)
		{
			if (fUsingRootServer)
			{
				throw new UIException(ex2.Message, 4);
			}
			flag = true;
		}
		finally
		{
			if (flag && !string.IsNullOrEmpty(rootServer))
			{
				_DoLdapDirectorySearch(parentQueryBase, rootServer, rootServer, nPortNumber, filter, nSearchResultsSize, fUsingRootServer: true, scope, useOnlyPreferredDomainControllers, ref searchResponse, ref serverToUse);
			}
			ldapConnection?.Dispose();
		}
	}

	private void _AddBaseEntryObjects(DomainListTreeNode node, bool useOnlyPreferredDomainControllers)
	{
		if (node == null)
		{
			return;
		}
		int nPortNumber = _atoiWithDefault(txtboxPort.Text, 389);
		SearchResponse searchResponse = null;
		string serverToUse = string.Empty;
		_DoLdapDirectorySearch(node.childBaseQuery, node.dnsRoot, node.rootServer, nPortNumber, "(objectClass=*)", 1000, fUsingRootServer: false, SearchScope.Base, useOnlyPreferredDomainControllers, ref searchResponse, ref serverToUse);
		if (searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
		{
			SearchResultEntry searchResultEntry = searchResponse.Entries[0];
			if (searchResultEntry != null)
			{
				DirectoryAttribute attribute = searchResultEntry.Attributes["objectClass"];
				node.IsDomain = DoesAttributeHaveValue(attribute, "domain");
				node.objectGuid = GetObjectGuid(searchResultEntry.Attributes);
			}
		}
	}

	private void _AddChildren(DomainListTreeNode node, string parentQueryBase, string serverName, string filter, bool useOnlyPreferredDomainControllers)
	{
		if (node == null)
		{
			return;
		}
		int nPortNumber = _atoiWithDefault(txtboxPort.Text, 389);
		SearchResponse searchResponse = null;
		string serverToUse = serverName;
		bool flag = node.DomainChecked != DomainListTreeNode.DomainNodeCheckState.UnChecked;
		_DoLdapDirectorySearch(parentQueryBase, serverName, node.rootServer, nPortNumber, filter, 1000, fUsingRootServer: false, SearchScope.OneLevel, useOnlyPreferredDomainControllers, ref searchResponse, ref serverToUse);
		if (searchResponse == null || searchResponse.Entries == null || searchResponse.Entries.Count <= 0)
		{
			return;
		}
		foreach (SearchResultEntry entry in searchResponse.Entries)
		{
			string text = GetFirstAttributeValue(entry.Attributes, "name");
			if (text.Length == 0)
			{
				text = entry.DistinguishedName;
			}
			DomainListTreeNode domainListTreeNode = new DomainListTreeNode(text, entry.DistinguishedName, entry.DistinguishedName, node.namingContext);
			domainListTreeNode.childLDAPFilter = "(objectClass=*)";
			domainListTreeNode.dnsRoot = serverToUse;
			node.ChildNodes.Add(domainListTreeNode);
			_AddFirstChild(domainListTreeNode, entry);
			if (node.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked)
			{
				domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
			}
			else if (_IsNodeAndAllChildrenSelected(domainListTreeNode.containerName))
			{
				domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
			}
			else if (_IsNodeIsParentOfSelectedNamingContexts(domainListTreeNode.namingContext, domainListTreeNode.containerName))
			{
				domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Partial;
			}
			else if (flag && !ProfileAdminPage.CurrentApplicationProxy.NoILMUsed && !IsNodeInExcludedContainers(domainListTreeNode.namingContext, domainListTreeNode.containerName))
			{
				domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
			}
		}
		node.IsExpanded = true;
	}

	private void _ProcessNodeCheckedState(DomainListTreeNode node, bool fReCalculateParentCheckedState)
	{
		if (node.ChildNodes.Count == 0)
		{
			_ProcessLeafNodeCheckedState(node, fReCalculateParentCheckedState);
		}
		else
		{
			_ProcessNonLeafNodeCheckedState(node);
		}
	}

	private void _ProcessNonLeafNodeCheckedState(DomainListTreeNode node)
	{
		if (node == null)
		{
			return;
		}
		if (node.Checked && node.DomainChecked != DomainListTreeNode.DomainNodeCheckState.Checked)
		{
			_CheckNonLeafNode(node);
		}
		else if (!node.Checked && node.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked)
		{
			_UnCheckNonLeafNode(node);
		}
		else
		{
			foreach (TreeNode childNode in node.ChildNodes)
			{
				DomainListTreeNode node2 = (DomainListTreeNode)childNode;
				_ProcessNodeCheckedState(node2, fReCalculateParentCheckedState: false);
			}
		}
		_SetParentNodeState(node);
	}

	private void _ProcessLeafNodeCheckedState(DomainListTreeNode node, bool fReCalculateParentCheckedState)
	{
		if (node != null)
		{
			node.DomainChecked = (node.Checked ? DomainListTreeNode.DomainNodeCheckState.Checked : DomainListTreeNode.DomainNodeCheckState.UnChecked);
			if (fReCalculateParentCheckedState)
			{
				_SetParentNodeState((DomainListTreeNode)node.Parent);
			}
		}
	}

	private void _CheckNonLeafNode(DomainListTreeNode node)
	{
		if (node == null)
		{
			return;
		}
		foreach (TreeNode childNode in node.ChildNodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)childNode;
			if (domainListTreeNode.ChildNodes.Count > 0)
			{
				_CheckNonLeafNode(domainListTreeNode);
			}
			domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
		}
		node.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
	}

	private void _UnCheckNonLeafNode(DomainListTreeNode node)
	{
		if (node == null)
		{
			return;
		}
		foreach (TreeNode childNode in node.ChildNodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)childNode;
			if (domainListTreeNode.ChildNodes.Count > 0)
			{
				_UnCheckNonLeafNode(domainListTreeNode);
			}
			domainListTreeNode.DomainChecked = DomainListTreeNode.DomainNodeCheckState.UnChecked;
		}
		node.DomainChecked = DomainListTreeNode.DomainNodeCheckState.UnChecked;
	}

	private void _SetParentNodeState(DomainListTreeNode node)
	{
		if (node == null || node.ChildNodes.Count == 0)
		{
			return;
		}
		bool flag = true;
		bool flag2 = false;
		foreach (TreeNode childNode in node.ChildNodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)childNode;
			DomainListTreeNode.DomainNodeCheckState domainChecked = domainListTreeNode.DomainChecked;
			flag = flag && domainChecked == DomainListTreeNode.DomainNodeCheckState.Checked;
			flag2 = flag2 || domainChecked != DomainListTreeNode.DomainNodeCheckState.UnChecked;
		}
		if (flag)
		{
			node.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Checked;
		}
		else if (flag2)
		{
			node.DomainChecked = DomainListTreeNode.DomainNodeCheckState.Partial;
		}
		else
		{
			node.DomainChecked = DomainListTreeNode.DomainNodeCheckState.UnChecked;
		}
		_SetParentNodeState((DomainListTreeNode)node.Parent);
	}

	private List<string> GetAllChildContainers(DomainListTreeNode node, string filter, bool useOnlyPreferredDomainControllers)
	{
		List<string> list = new List<string>();
		if (node == null)
		{
			return list;
		}
		string childBaseQuery = node.childBaseQuery;
		string dnsRoot = node.dnsRoot;
		int nPortNumber = _atoiWithDefault(txtboxPort.Text, 389);
		SearchResponse searchResponse = null;
		string serverToUse = dnsRoot;
		ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
		SearchScope scope = SearchScope.OneLevel;
		if (connectionType == ConnectionType.LdapIBMDirectoryServer || connectionType == ConnectionType.LdapIPlanet)
		{
			scope = SearchScope.Base;
		}
		_DoLdapDirectorySearch(childBaseQuery, dnsRoot, node.rootServer, nPortNumber, filter, 1000, fUsingRootServer: false, scope, useOnlyPreferredDomainControllers, ref searchResponse, ref serverToUse);
		if (searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
		{
			foreach (SearchResultEntry entry in searchResponse.Entries)
			{
				list.Add(entry.DistinguishedName);
			}
		}
		return list;
	}

	private List<DirectoryServiceNamingContext> _GetSelectedNamingContexts(List<string> preferredDomainControllers, bool useOnlyPreferredDomainControllers)
	{
		List<DirectoryServiceNamingContext> list = new List<DirectoryServiceNamingContext>();
		foreach (TreeNode node in treeViewDomainList.Nodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)node;
			List<string> allChildContainers = GetAllChildContainers(domainListTreeNode, "(objectClass=*)", useOnlyPreferredDomainControllers);
			if (domainListTreeNode.DomainChecked == DomainListTreeNode.DomainNodeCheckState.UnChecked)
			{
				continue;
			}
			List<string> containersExcluded = new List<string>();
			List<string> containersIncluded;
			if (domainListTreeNode.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked)
			{
				containersIncluded = GetAllChildContainers(domainListTreeNode, domainListTreeNode.childLDAPFilter, useOnlyPreferredDomainControllers);
				containersIncluded.Add(domainListTreeNode.containerName);
			}
			else
			{
				containersIncluded = new List<string>();
				foreach (TreeNode childNode in domainListTreeNode.ChildNodes)
				{
					DomainListTreeNode domainListTreeNode2 = (DomainListTreeNode)childNode;
					if (!domainListTreeNode2.IsExpandable)
					{
						if (domainListTreeNode2.DomainChecked != DomainListTreeNode.DomainNodeCheckState.UnChecked)
						{
							containersIncluded.Add(domainListTreeNode2.containerName);
							if (allChildContainers.Contains(domainListTreeNode2.containerName))
							{
								allChildContainers.Remove(domainListTreeNode2.containerName);
							}
						}
					}
					else if (domainListTreeNode2.DomainChecked == DomainListTreeNode.DomainNodeCheckState.UnChecked)
					{
						containersExcluded.Add(domainListTreeNode2.containerName);
						if (allChildContainers.Contains(domainListTreeNode2.containerName))
						{
							allChildContainers.Remove(domainListTreeNode2.containerName);
						}
					}
					else if (domainListTreeNode2.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked)
					{
						containersIncluded.Add(domainListTreeNode2.containerName);
						if (allChildContainers.Contains(domainListTreeNode2.containerName))
						{
							allChildContainers.Remove(domainListTreeNode2.containerName);
						}
					}
					else if (domainListTreeNode2.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Partial)
					{
						containersIncluded.Add(domainListTreeNode2.containerName);
						if (allChildContainers.Contains(domainListTreeNode2.containerName))
						{
							allChildContainers.Remove(domainListTreeNode2.containerName);
						}
						_AddExcludedContainersToList(domainListTreeNode2, ref containersExcluded, ref containersIncluded);
					}
				}
			}
			foreach (string item2 in allChildContainers)
			{
				if (!containersExcluded.Contains(item2) && !containersIncluded.Contains(item2))
				{
					containersExcluded.Add(item2);
				}
			}
			DirectoryServiceNamingContext item = new DirectoryServiceNamingContext(domainListTreeNode.containerName, domainListTreeNode.dnsRoot, domainListTreeNode.IsDomain, domainListTreeNode.objectGuid, containersIncluded, containersExcluded, preferredDomainControllers, useOnlyPreferredDomainControllers);
			list.Add(item);
		}
		return list;
	}

	private List<DirectoryServiceNamingContext> _GetSelectedNamingContextsForADImportConnection(List<string> preferredDomainControllers, bool useOnlyPreferredDomainControllers)
	{
		List<DirectoryServiceNamingContext> list = new List<DirectoryServiceNamingContext>();
		bool flag = SPServiceApplicationUtilities.GetPartitionOptions(ProfileAdminPage.CurrentApplication) != SPPartitionOptions.UnPartitioned;
		foreach (TreeNode node in treeViewDomainList.Nodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)node;
			GetAllChildContainers(domainListTreeNode, "(objectClass=*)", useOnlyPreferredDomainControllers);
			if (domainListTreeNode.DomainChecked == DomainListTreeNode.DomainNodeCheckState.UnChecked)
			{
				continue;
			}
			List<string> containersIncluded = new List<string>();
			List<string> containersExcluded = new List<string>();
			if (domainListTreeNode.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked)
			{
				containersIncluded.Add(domainListTreeNode.containerName);
			}
			else
			{
				foreach (TreeNode childNode in domainListTreeNode.ChildNodes)
				{
					DomainListTreeNode domainListTreeNode2 = (DomainListTreeNode)childNode;
					if (!domainListTreeNode2.IsExpandable)
					{
						continue;
					}
					if (domainListTreeNode2.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Checked)
					{
						if (flag)
						{
							string oUName = GetOUName(domainListTreeNode2.containerName);
							if (!string.IsNullOrEmpty(oUName))
							{
								containersIncluded.Add(GetOUName(oUName));
							}
						}
						else
						{
							containersIncluded.Add(domainListTreeNode2.containerName);
						}
					}
					else if (domainListTreeNode2.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Partial)
					{
						_AddExcludedContainersToList(domainListTreeNode2, ref containersExcluded, ref containersIncluded);
					}
				}
			}
			containersExcluded.Clear();
			DirectoryServiceNamingContext item = new DirectoryServiceNamingContext(domainListTreeNode.containerName, domainListTreeNode.dnsRoot, domainListTreeNode.IsDomain, domainListTreeNode.objectGuid, containersIncluded, containersExcluded, preferredDomainControllers, useOnlyPreferredDomainControllers);
			list.Add(item);
		}
		return list;
	}

	private static string GetOUName(string containerName)
	{
		string[] array = containerName.Split(',');
		if (!array[0].StartsWith("OU=", StringComparison.OrdinalIgnoreCase))
		{
			return string.Empty;
		}
		return array[0].Substring(3);
	}

	private void _AddExcludedContainersToList(DomainListTreeNode nodeParent, ref List<string> containersExcluded, ref List<string> containersIncluded)
	{
		bool flag = SPServiceApplicationUtilities.GetPartitionOptions(ProfileAdminPage.CurrentApplication) != SPPartitionOptions.UnPartitioned;
		if (nodeParent.IsExpandable && !nodeParent.IsExpanded)
		{
			ConnectionType connectionType = (ConnectionType)Enum.Parse(typeof(ConnectionType), drpType.SelectedValue, ignoreCase: false);
			bool useOnlyPreferredDomainControllers = (connectionType == ConnectionType.ActiveDirectory || connectionType == ConnectionType.ActiveDirectoryImport) && rbtnSpecifyDC.Checked && ProfileAdminPage.CurrentApplicationProxy.UseOnlyPreferredDomainControllers;
			_AddChildren(nodeParent, nodeParent.childBaseQuery, nodeParent.dnsRoot, nodeParent.childLDAPFilter, useOnlyPreferredDomainControllers);
		}
		foreach (TreeNode childNode in nodeParent.ChildNodes)
		{
			DomainListTreeNode domainListTreeNode = (DomainListTreeNode)childNode;
			if (domainListTreeNode.DomainChecked == DomainListTreeNode.DomainNodeCheckState.UnChecked)
			{
				containersExcluded.Add(domainListTreeNode.containerName);
			}
			else if (domainListTreeNode.DomainChecked == DomainListTreeNode.DomainNodeCheckState.Partial)
			{
				_AddExcludedContainersToList(domainListTreeNode, ref containersExcluded, ref containersIncluded);
			}
			else if (flag)
			{
				string oUName = GetOUName(domainListTreeNode.containerName);
				if (!string.IsNullOrEmpty(oUName))
				{
					containersIncluded.Add(GetOUName(oUName));
				}
			}
			else
			{
				containersIncluded.Add(domainListTreeNode.containerName);
			}
		}
	}

	internal static bool DoesListContain(List<string> stringList, string findString)
	{
		foreach (string @string in stringList)
		{
			if (@string.Equals(findString, StringComparison.CurrentCultureIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private bool _IsNodeInSelectedNamingContexts(string namingContext, string container)
	{
		if (m_namingContexts == null)
		{
			return false;
		}
		foreach (DirectoryServiceNamingContext namingContext2 in m_namingContexts)
		{
			if (namingContext2.DistinguishedName.Equals(namingContext) && DoesListContain(namingContext2.ContainersIncluded, container) && !DoesListContain(namingContext2.ContainersExcluded, container))
			{
				return true;
			}
		}
		return false;
	}

	private bool _IsNodeAndAllChildrenSelected(string namingContext)
	{
		if (m_namingContexts == null)
		{
			return false;
		}
		foreach (DirectoryServiceNamingContext namingContext2 in m_namingContexts)
		{
			if (!DoesListContain(namingContext2.ContainersIncluded, namingContext))
			{
				continue;
			}
			foreach (string item in namingContext2.ContainersExcluded)
			{
				if (item.Contains(namingContext))
				{
					return false;
				}
			}
			return true;
		}
		return false;
	}

	private bool IsNodeInExcludedContainers(string namingContext, string container)
	{
		if (m_namingContexts == null)
		{
			return false;
		}
		foreach (DirectoryServiceNamingContext namingContext2 in m_namingContexts)
		{
			if (!namingContext2.DistinguishedName.Equals(namingContext))
			{
				continue;
			}
			foreach (string item in namingContext2.ContainersExcluded)
			{
				if (item.Contains(container))
				{
					return true;
				}
			}
			return false;
		}
		return false;
	}

	private bool _IsNodeIsParentOfSelectedNamingContexts(string namingContext, string container)
	{
		if (m_namingContexts == null)
		{
			return false;
		}
		foreach (DirectoryServiceNamingContext namingContext2 in m_namingContexts)
		{
			if (!namingContext2.DistinguishedName.Equals(namingContext))
			{
				continue;
			}
			if (DoesListContain(namingContext2.ContainersIncluded, container))
			{
				return true;
			}
			foreach (string item in namingContext2.ContainersIncluded)
			{
				if (item.ToUpper(CultureInfo.CurrentCulture).Contains(container.ToUpper(CultureInfo.CurrentCulture)))
				{
					return true;
				}
			}
		}
		return false;
	}

	private void _ProcessUIException(UIException uie, PageLevelError errorControl)
	{
		switch (uie.ErrorCode)
		{
		case 3:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_DCNotFound_Error_Text);
			break;
		case 0:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_DomainNotFound_Error_Text) + SPRequestParameterUtility.GetValue<string>(base.Request, "dn");
			break;
		case 4:
			Server_FieldValidator.IsValid = false;
			Server_FieldValidator.ErrorMessage = uie.Message;
			strPageLevelErrorText = uie.Message;
			break;
		case 5:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_EntityNotFound_Error_Text);
			break;
		case 2:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_DomainNotExist_Error_Text);
			break;
		case 6:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_FailtoFindDC_Error_Text);
			break;
		case 8:
			Server_FieldValidator.IsValid = false;
			Server_FieldValidator.ErrorMessageLocId = LocStringId.ProfileAdmin_EditDSServer_DSServerUnavailable_Error_Text;
			strPageLevelErrorText = uie.Message;
			break;
		case 9:
			Server_FieldValidator.IsValid = false;
			Server_FieldValidator.ErrorMessageLocId = LocStringId.ProfileAdmin_EditDSServer_DSServerEmpty_Error_Text;
			strPageLevelErrorText = uie.Message;
			break;
		case 13:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_FailToValidateSearch_Error_Text);
			break;
		case 14:
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_EditDSServer_NoReturnOnSampleSearch_Error_Text);
			break;
		}
		if (16 != uie.ErrorCode && strPageLevelErrorText.Length == 0)
		{
			strPageLevelErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_GeneralInputError_Text);
		}
		errorControl.ErrorText = strPageLevelErrorText;
	}

	internal static string _jsConfirmSave()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n                <script language=\"javascript\">\r\n                \r\n                //\r\n                // If there is warning message,pop up confirmation dialog with that message\r\n                // When user click OK, it will submit page with page OK click.\r\n                // Otherwise stay in the page.\r\n                //\r\n                wrnMsg = document.all.item('WrnMsg');\r\n                \r\n                if (null != wrnMsg && wrnMsg.value.length > 0)\r\n                {\r\n                    if (confirm(wrnMsg.value))\r\n                    {\r\n                        document.all.item('Bypass').value = 'Yes';\r\n                        document.all.item('btnOK').click();\r\n                    }\r\n                }\r\n\r\n                </script>\r\n                ");
		return stringBuilder.ToString();
	}
}
