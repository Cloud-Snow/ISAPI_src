using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditResultSourceControl : UserControl
{
	protected enum FocusOnFields
	{
		FocusOn_Name,
		FocusOn_RemoteServiceUrl,
		FocusOn_ReverseProxyCertId
	}

	internal const string SourceIdParam = "sourceid";

	internal const string CopyModeParam = "copymode";

	internal const string ViewModeParam = "view";

	internal const string TestModeParam = "test";

	internal const string ElementToFocusOnQueryStringParamId = "focusOn";

	internal const string ExchangeAutoDiscover = "autodiscover=true";

	internal const string ExchangeAutoDiscoverUrl = "http://auto?autodiscover=true";

	protected const string Basic = "Basic";

	protected const string NTLM = "NTLM";

	protected const string Digest = "Digest";

	internal Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode mode;

	private FederationManager manager;

	protected bool isSSOBasicError;

	protected bool isSSODigestError;

	protected bool isSSONTLMError;

	protected Label pageLevelError;

	protected Button BottomBtnOk;

	protected Button BottomBtnCancel;

	protected Button BottomTestBtnEdit;

	protected InputFormSection nameSourceSection;

	protected InputFormTextBox sourceNameTextBox;

	protected InputFormCustomValidator sourceNameVal;

	protected InputFormControl descriptionInputFormControl;

	protected InputFormTextBox descriptionTextBox;

	protected InputFormTextBox testResultTextBox;

	protected InputFormSection testSourceSection;

	protected InputFormSection sourceProtocolSection;

	protected InputFormRadioButton localSharepointRadioButton;

	protected InputFormRadioButton remoteSharepointRadioButton;

	protected InputFormRadioButton openSearchRadioButton;

	protected InputFormRadioButton exchangeSearchRadioButton;

	protected InputFormSection remoteServiceUrlSection;

	protected InputFormSection sourceUrlSection;

	protected InputFormSection sourceSubTypeSection;

	protected InputFormSection exchangeSourceUrlSection;

	protected InputFormTextBox sourceUrlTextBox;

	protected InputFormTextBox remoteServiceUrlTextBox;

	protected InputFormTextBox exchangeSourceUrlTextBox;

	protected InputFormRadioButton sharepointSearchRadioButton;

	protected InputFormRadioButton peopleSearchRadioButton;

	protected InputFormCheckBox exchangeAutoConfigureCheckBox;

	protected Label exchangeMultiSourceWarning;

	protected InputFormSection queryTransformationSection;

	protected InputFormTextBox queryTransformationConfigureQueryTextBox;

	protected Button btnLaunchQueryBuilder;

	protected HtmlContainerControl authSection;

	protected InputFormSection localSharepointAuthSection;

	protected InputFormSection remoteSharepointAuthSection;

	protected InputFormSection openSearchAuthSection;

	protected InputFormSection exchangeSearchAuthSection;

	protected RadioButtonWithChildren localSharepointDefaultAuthRadioButton;

	protected RadioButtonWithChildren localSharepointBasicAuthRadioButton;

	protected RadioButtonWithChildren remoteSharepointDefaultAuthRadioButton;

	protected RadioButtonWithChildren remoteSharepointReverseProxyAuthRadioButton;

	protected InputFormTextBox remoteReverseProxyCertIdTextBox;

	protected InputFormTextBox localAccessUsernameTextBox;

	protected InputFormTextBox localAccessPasswordTextBox;

	protected InputFormTextBox localAccessPasswordConfirmTextBox;

	protected InputFormTextBox localBasicAuthAccountChangedHidden;

	protected RadioButtonWithChildren noneRadioButton;

	protected RadioButtonWithChildren corpBasicAuthRadioButton;

	protected RadioButtonWithChildren corpDigestAuthRadioButton;

	protected RadioButtonWithChildren ntlmAuthRadioButton;

	protected RadioButtonWithChildren appPoolAuthRadioButton;

	protected RadioButtonWithChildren corpFormsAuthRadioButton;

	protected RadioButtonWithChildren corpCookiesAuthRadioButton;

	protected InputFormTextBox basicAuthUsernameTextBox;

	protected InputFormTextBox basicAuthPasswordTextBox;

	protected InputFormTextBox basicAuthPasswordConfirmTextBox;

	protected InputFormTextBox digestAuthUsernameTextBox;

	protected InputFormTextBox digestAuthPasswordTextBox;

	protected InputFormTextBox digestAuthPasswordConfirmTextBox;

	protected InputFormTextBox ntlmUsernameTextBox;

	protected InputFormTextBox ntlmPasswordTextBox;

	protected InputFormTextBox ntlmPasswordConfirmTextBox;

	protected InputFormTextBox editSourceIdHidden;

	protected InputFormTextBox basicAuthAccountChangedHidden;

	protected InputFormTextBox digestAuthAccountChangedHidden;

	protected InputFormTextBox ntlmAuthAccountChangedHidden;

	protected FormsAuthenticationControl formsAuthenticationControl;

	protected FormsAuthenticationControl cookiesAuthenticationControl;

	protected HtmlInputHidden editSourceFieldToFocusOn;

	protected HiddenField builderReturnData;

	protected HiddenField pageLevel;

	internal SearchObjectOwner objectOwner { get; set; }

	internal SearchServiceApplication ssa { get; set; }

	internal SearchServiceApplicationProxy ssaProxy { get; set; }

	private FederationManager Manager
	{
		get
		{
			if (manager == null)
			{
				if (objectOwner.Level == SearchObjectLevel.Ssa)
				{
					manager = new FederationManager(ssa);
				}
				else
				{
					manager = new FederationManager(ssaProxy);
				}
			}
			return manager;
		}
	}

	private Source Source { get; set; }

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		localSharepointRadioButton.CheckedChanged += RenderDynamicSections;
		remoteSharepointRadioButton.CheckedChanged += RenderDynamicSections;
		openSearchRadioButton.CheckedChanged += RenderDynamicSections;
		exchangeSearchRadioButton.CheckedChanged += RenderDynamicSections;
		formsAuthenticationControl.SearchApplication = ssa;
		cookiesAuthenticationControl.SearchApplication = ssa;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		Page.RegisterHiddenField(ClientID + "isSSOBasicError", isSSOBasicError.ToString(CultureInfo.InvariantCulture).ToUpperInvariant());
		Page.RegisterHiddenField(ClientID + "isSSODigestError", isSSODigestError.ToString(CultureInfo.InvariantCulture).ToUpperInvariant());
		Page.RegisterHiddenField(ClientID + "isSSONTLMError", isSSONTLMError.ToString(CultureInfo.InvariantCulture).ToUpperInvariant());
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Dialog.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Rte.js", localizable: false);
		ScriptLink.RegisterScriptAfterUI(Page, "Srch.Resources.resx", localizable: false, defer: true);
		pageLevelError.Visible = false;
		pageLevelError.Text = SPHttpUtility.HtmlEncode(string.Empty);
		sourceNameVal.IsValid = true;
		pageLevel.Value = SearchObjectAdminPageBase.LevelParameterValues[objectOwner.Level];
		if (!base.IsPostBack)
		{
			sourceNameTextBox.Focus();
			if (!string.IsNullOrEmpty(base.Request.QueryString["focusOn"]))
			{
				int result = -1;
				string s = base.Request.QueryString["focusOn"];
				if (int.TryParse(s, out result))
				{
					switch ((FocusOnFields)result)
					{
					case FocusOnFields.FocusOn_RemoteServiceUrl:
						remoteServiceUrlTextBox.Focus();
						break;
					case FocusOnFields.FocusOn_ReverseProxyCertId:
						remoteReverseProxyCertIdTextBox.Focus();
						break;
					default:
						sourceNameTextBox.Focus();
						break;
					}
				}
			}
		}
		string text = base.Request.QueryString["sourceid"];
		string value = base.Request.QueryString["copymode"];
		string value2 = base.Request.QueryString["view"];
		string value3 = base.Request.QueryString["test"];
		Guid guid = Guid.Empty;
		if (!string.IsNullOrEmpty(text))
		{
			guid = new Guid(text);
			if (!string.IsNullOrEmpty(value))
			{
				mode = Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode;
			}
			else if (!string.IsNullOrEmpty(value2))
			{
				mode = Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
			}
			else if (!string.IsNullOrEmpty(value3))
			{
				mode = Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
			}
			else
			{
				mode = Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode;
			}
		}
		else
		{
			mode = Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.AddSourceMode;
		}
		if (guid != Guid.Empty)
		{
			Source = Manager.GetSource(guid, objectOwner);
			if (Source.BuiltIn && !string.IsNullOrEmpty(value3))
			{
				ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TestResultSource_CantEditBuiltInSource));
			}
		}
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode && Source.Owner.Level != objectOwner.Level)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_AccessDenied_Text));
			mode = Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
		}
		RegisterScripts();
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode)
		{
			SetReadOnly();
		}
		if (base.IsPostBack)
		{
			if (Page.Request.Form[ClientID + "isSSOBasicError"].Equals("true", StringComparison.OrdinalIgnoreCase))
			{
				isSSOBasicError = true;
			}
			else
			{
				isSSOBasicError = false;
			}
			if (Page.Request.Form[ClientID + "isSSODigestError"].Equals("true", StringComparison.OrdinalIgnoreCase))
			{
				isSSODigestError = true;
			}
			else
			{
				isSSODigestError = false;
			}
			if (Page.Request.Form[ClientID + "isSSONTLMError"].Equals("true", StringComparison.OrdinalIgnoreCase))
			{
				isSSONTLMError = true;
			}
			else
			{
				isSSONTLMError = false;
			}
			if (!exchangeSearchRadioButton.Checked)
			{
				return;
			}
			exchangeMultiSourceWarning.Visible = false;
			if (exchangeAutoConfigureCheckBox.Checked)
			{
				exchangeSourceUrlTextBox.Text = "http://auto?autodiscover=true";
				exchangeSourceUrlTextBox.Visible = false;
			}
			else
			{
				if (exchangeSourceUrlTextBox.Text.Contains("autodiscover=true"))
				{
					exchangeSourceUrlTextBox.Text = string.Empty;
				}
				exchangeSourceUrlTextBox.Visible = true;
			}
			if (DoesAppropriateNumberOfExchangeSourceExists())
			{
				exchangeMultiSourceWarning.Visible = true;
				exchangeMultiSourceWarning.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSources_MutipleExchangeSources_Warning));
			}
		}
		else
		{
			LoadSource();
			ShowHideSections();
			if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode)
			{
				BottomBtnOk.Visible = false;
				TestSource(guid);
			}
			else
			{
				BottomTestBtnEdit.Visible = false;
			}
		}
	}

	protected void RenderDynamicSections(object sender, EventArgs e)
	{
		ShowHideSections();
	}

	protected void ShowHideSections()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			remoteSharepointRadioButton.Visible = false;
			remoteSharepointRadioButton.Checked = false;
		}
		else
		{
			sourceProtocolSection.Description = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_SourceTypeHelp_Text) + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_SourceTypeRemoteSPHelp_Text);
		}
		remoteServiceUrlSection.Visible = remoteSharepointRadioButton.Checked && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		sourceUrlSection.Visible = openSearchRadioButton.Checked && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		sourceSubTypeSection.Visible = (localSharepointRadioButton.Checked || remoteSharepointRadioButton.Checked) && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		exchangeSourceUrlSection.Visible = exchangeSearchRadioButton.Checked && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		localSharepointAuthSection.Visible = localSharepointRadioButton.Checked && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
		remoteSharepointAuthSection.Visible = remoteSharepointRadioButton.Checked && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
		openSearchAuthSection.Visible = openSearchRadioButton.Checked && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
		if (openSearchAuthSection.Visible && objectOwner.Level != SearchObjectLevel.Ssa && IsNonDefaultTenant(objectOwner.SPSiteSubscriptionId))
		{
			appPoolAuthRadioButton.Visible = false;
		}
		exchangeSearchAuthSection.Visible = false;
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode)
		{
			authSection.Visible = false;
		}
		else
		{
			authSection.Visible = !exchangeSearchRadioButton.Checked;
		}
		btnLaunchQueryBuilder.Enabled = (localSharepointRadioButton.Checked || remoteSharepointRadioButton.Checked) && mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
		testSourceSection.Visible = mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		descriptionInputFormControl.Visible = mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		sourceProtocolSection.Visible = mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		queryTransformationSection.Visible = mode != Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode)
		{
			nameSourceSection.Description = "";
		}
	}

	private void LoadSource()
	{
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode)
		{
			editSourceIdHidden.Text = SPHttpUtility.HtmlEncode(Source.Id.ToString());
		}
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.AddSourceMode && !base.IsPostBack)
		{
			queryTransformationConfigureQueryTextBox.Text = SPHttpUtility.NoEncode("{searchTerms}");
		}
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode)
		{
			sourceNameTextBox.Text = SPHttpUtility.NoEncode(Source.Name);
			descriptionTextBox.Text = SPHttpUtility.NoEncode(Source.Description);
			if (Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalSharePointProviderGuid || Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalPeopleProviderGuid)
			{
				localSharepointRadioButton.Checked = true;
				remoteSharepointRadioButton.Checked = false;
				openSearchRadioButton.Checked = false;
				exchangeSearchRadioButton.Checked = false;
				remoteServiceUrlSection.Visible = false;
				sharepointSearchRadioButton.Checked = Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalSharePointProviderGuid;
				peopleSearchRadioButton.Checked = Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalPeopleProviderGuid;
				sourceSubTypeSection.Visible = true;
				sourceUrlSection.Visible = false;
				exchangeSourceUrlSection.Visible = false;
			}
			else if (Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.RemoteSharePointProviderGuid || Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.RemotePeopleProviderGuid)
			{
				localSharepointRadioButton.Checked = false;
				remoteSharepointRadioButton.Checked = true;
				openSearchRadioButton.Checked = false;
				exchangeSearchRadioButton.Checked = false;
				remoteServiceUrlSection.Visible = true;
				sourceSubTypeSection.Visible = true;
				sourceUrlSection.Visible = false;
				exchangeSourceUrlSection.Visible = false;
				sharepointSearchRadioButton.Checked = Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.RemoteSharePointProviderGuid;
				peopleSearchRadioButton.Checked = Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.RemotePeopleProviderGuid;
				remoteServiceUrlTextBox.Text = SPHttpUtility.NoEncode(Source.ConnectionUrlTemplate);
			}
			else if (Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.OpenSearchProviderGuid)
			{
				localSharepointRadioButton.Checked = false;
				remoteSharepointRadioButton.Checked = false;
				openSearchRadioButton.Checked = true;
				exchangeSearchRadioButton.Checked = false;
				remoteServiceUrlSection.Visible = false;
				sourceSubTypeSection.Visible = false;
				sourceUrlSection.Visible = true;
				exchangeSourceUrlSection.Visible = false;
				sourceUrlTextBox.Text = SPHttpUtility.NoEncode(Source.ConnectionUrlTemplate);
			}
			else if (Source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.ExchangeSearchProviderGuid)
			{
				localSharepointRadioButton.Checked = false;
				remoteSharepointRadioButton.Checked = false;
				openSearchRadioButton.Checked = false;
				exchangeSearchRadioButton.Checked = true;
				remoteServiceUrlSection.Visible = false;
				sourceSubTypeSection.Visible = false;
				sourceUrlSection.Visible = false;
				exchangeSourceUrlSection.Visible = true;
				if (Source.ConnectionUrlTemplate.Contains("autodiscover=true"))
				{
					exchangeAutoConfigureCheckBox.Checked = true;
					exchangeSourceUrlTextBox.Visible = false;
				}
				exchangeSourceUrlTextBox.Text = SPHttpUtility.NoEncode(Source.ConnectionUrlTemplate);
				exchangeMultiSourceWarning.Visible = false;
			}
			if (Source.QueryTransform != null)
			{
				queryTransformationConfigureQueryTextBox.Text = SPHttpUtility.NoEncode(Source.QueryTransform.QueryTemplate);
				Microsoft.Office.Server.Search.Administration.QueryBuilderState qbState = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.CreateQueryBuilderState(Source.QueryTransform, "ResultSource");
				builderReturnData.Value = SPHttpUtility.NoEncode(Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.SerializeQueryBuilderState(qbState));
			}
		}
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode)
		{
			authSection.Visible = false;
		}
		else
		{
			InitializeAuthenticationSection();
		}
	}

	private bool SaveSource()
	{
		if (!Page.IsValid)
		{
			return false;
		}
		try
		{
			if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.AddSourceMode || mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode)
			{
				Source = Manager.CreateSource(objectOwner);
			}
			else
			{
				Guid sourceId = new Guid(editSourceIdHidden.Text);
				Source = Manager.GetSource(sourceId, objectOwner);
			}
			Source.Name = sourceNameTextBox.Text;
			Source.Description = descriptionTextBox.Text;
			if (localSharepointRadioButton.Checked)
			{
				Source.ConnectionUrlTemplate = string.Empty;
				if (sharepointSearchRadioButton.Checked)
				{
					Source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalSharePointProviderGuid;
				}
				else
				{
					Source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.LocalPeopleProviderGuid;
				}
			}
			else if (remoteSharepointRadioButton.Checked)
			{
				Source.ConnectionUrlTemplate = remoteServiceUrlTextBox.Text;
				if (sharepointSearchRadioButton.Checked)
				{
					Source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.RemoteSharePointProviderGuid;
				}
				else
				{
					Source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.RemotePeopleProviderGuid;
				}
			}
			else if (openSearchRadioButton.Checked)
			{
				Source.ConnectionUrlTemplate = sourceUrlTextBox.Text;
				Source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.OpenSearchProviderGuid;
			}
			else if (exchangeSearchRadioButton.Checked)
			{
				Source.ConnectionUrlTemplate = exchangeSourceUrlTextBox.Text;
				Source.ProviderId = Microsoft.Office.Server.Search.Administration.Query.SearchProvider.ExchangeSearchProviderGuid;
			}
			if (builderReturnData != null && !string.IsNullOrEmpty(builderReturnData.Value))
			{
				Microsoft.Office.Server.Search.Administration.QueryBuilderState builderState = Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.DeserializeQueryBuilderState(builderReturnData.Value);
				QueryTransformProperties overrideProperties = new QueryTransformProperties();
				Microsoft.Office.Server.Search.Administration.QueryRulesUtilities.ReadQueryBuilderState(builderState, overrideProperties);
				Source.CreateQueryTransform(overrideProperties, queryTransformationConfigureQueryTextBox.Text);
			}
			else
			{
				Source.CreateQueryTransform(queryTransformationConfigureQueryTextBox.Text);
			}
			FillSourceAuthenticationInfo();
			Source.Commit();
		}
		catch (UnauthorizedAccessException ex)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(ex.Message);
			return false;
		}
		catch (SearchObjectConcurrencyException ex2)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(ex2.Message);
			return false;
		}
		catch (SearchObjectDuplicateNameException ex3)
		{
			sourceNameVal.ErrorMessage = SPHttpUtility.HtmlEncode(ex3.Message);
			sourceNameVal.IsValid = false;
			return false;
		}
		catch (SPException ex4)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(ex4.Message);
			return false;
		}
		catch (Exception ex5)
		{
			pageLevelError.Visible = true;
			pageLevelError.Text = SPHttpUtility.HtmlEncode(ex5.Message);
			return false;
		}
		return true;
	}

	protected void FillSourceAuthenticationInfo()
	{
		if (localSharepointRadioButton.Checked)
		{
			if (localSharepointDefaultAuthRadioButton.Checked)
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.LocalNTAuth);
			}
			else if (!string.IsNullOrEmpty(localBasicAuthAccountChangedHidden.Text))
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SingleAccountBasicAuth);
				AccountAuthCredentials accountAuthCredentials = new AccountAuthCredentials();
				accountAuthCredentials.UserName = localAccessUsernameTextBox.Text;
				accountAuthCredentials.Password = localAccessPasswordTextBox.Text;
				Source.AuthInfo.Data = accountAuthCredentials;
			}
			return;
		}
		if (remoteSharepointRadioButton.Checked)
		{
			if (remoteSharepointDefaultAuthRadioButton.Checked)
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.PerUserBasicAuth);
				return;
			}
			Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SSO);
			SsoAuthData ssoAuthData = new SsoAuthData();
			ssoAuthData.SsoAppId = remoteReverseProxyCertIdTextBox.Text;
			Source.AuthInfo.Data = ssoAuthData;
			return;
		}
		if (openSearchRadioButton.Checked)
		{
			bool flag = IsNonDefaultTenant(objectOwner.SPSiteSubscriptionId);
			if (noneRadioButton.Checked)
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.Anonymous);
			}
			else if (corpBasicAuthRadioButton.Checked)
			{
				if (!string.IsNullOrEmpty(basicAuthAccountChangedHidden.Text))
				{
					Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SingleAccountBasicAuth);
					AccountAuthCredentials accountAuthCredentials2 = new AccountAuthCredentials();
					accountAuthCredentials2.UserName = basicAuthUsernameTextBox.Text;
					accountAuthCredentials2.Password = basicAuthPasswordTextBox.Text;
					Source.AuthInfo.Data = accountAuthCredentials2;
				}
			}
			else if (corpDigestAuthRadioButton.Checked)
			{
				if (!string.IsNullOrEmpty(digestAuthAccountChangedHidden.Text))
				{
					Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SingleAccountDigest);
					AccountAuthCredentials accountAuthCredentials3 = new AccountAuthCredentials();
					accountAuthCredentials3.UserName = digestAuthUsernameTextBox.Text;
					accountAuthCredentials3.Password = digestAuthPasswordTextBox.Text;
					Source.AuthInfo.Data = accountAuthCredentials3;
				}
			}
			else if (ntlmAuthRadioButton.Checked)
			{
				if (!string.IsNullOrEmpty(ntlmAuthAccountChangedHidden.Text))
				{
					Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SingleAccountNTLM);
					AccountAuthCredentials accountAuthCredentials4 = new AccountAuthCredentials();
					accountAuthCredentials4.UserName = ntlmUsernameTextBox.Text;
					accountAuthCredentials4.Password = ntlmPasswordTextBox.Text;
					Source.AuthInfo.Data = accountAuthCredentials4;
				}
			}
			else if (appPoolAuthRadioButton.Checked && flag)
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.Anonymous);
			}
			else if (appPoolAuthRadioButton.Checked && !flag)
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.ApplicationPoolIdentity);
			}
			else if (corpFormsAuthRadioButton.Checked)
			{
				if (formsAuthenticationControl.HasChanges)
				{
					Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SingleAccountFormsAuthentication);
					FormsAuthCredentials formsAuthCredentials = new FormsAuthCredentials();
					if (formsAuthenticationControl.PrivateInputs != null && formsAuthenticationControl.PrivateInputs.AllKeys != null)
					{
						for (int i = 0; i < formsAuthenticationControl.PrivateInputs.AllKeys.Length; i++)
						{
							formsAuthCredentials.SecureableNameValuePairs.Add(formsAuthenticationControl.PrivateInputs.AllKeys[i], Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringFromString(formsAuthenticationControl.PrivateInputs[i]));
						}
					}
					if (formsAuthenticationControl.PublicInputs != null && formsAuthenticationControl.PublicInputs.AllKeys != null)
					{
						for (int j = 0; j < formsAuthenticationControl.PublicInputs.AllKeys.Length; j++)
						{
							formsAuthCredentials.NameValuePairs.Add(formsAuthenticationControl.PublicInputs.AllKeys[j], formsAuthenticationControl.PublicInputs[j]);
						}
					}
					formsAuthCredentials.ErrorPageUrl = formsAuthenticationControl.LoginPageLocation;
					formsAuthCredentials.AuthSubmissionPath = formsAuthenticationControl.AuthSubmissionPath;
					formsAuthCredentials.AuthSubmissionMethod = formsAuthenticationControl.AuthSubmissionMethod;
					Source.AuthInfo.Data = formsAuthCredentials;
				}
			}
			else if (corpCookiesAuthRadioButton.Checked && cookiesAuthenticationControl.HasChanges)
			{
				Source.AuthInfo = new AuthenticationInformation(FederationAuthType.SingleAccountCookie);
				CookieAuthData cookieAuthData = new CookieAuthData();
				if (cookiesAuthenticationControl.Cookies != null)
				{
					foreach (Cookie cookie in cookiesAuthenticationControl.Cookies)
					{
						cookieAuthData.Cookies.Add(cookie);
					}
				}
				cookieAuthData.ErrorPageUrl = cookiesAuthenticationControl.LoginPageLocation;
				Source.AuthInfo.Data = cookieAuthData;
			}
		}
		if (exchangeSearchRadioButton.Checked)
		{
			Source.AuthInfo = null;
		}
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                // event handler for when the admin changes the username or password of a local source.\r\n                //\r\n                function OnLocalAccountChange()\r\n                {\r\n                    document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(localBasicAuthAccountChangedHidden.ClientID));
		stringBuilder.Append("').value = '1';\r\n                }\r\n                ");
		stringBuilder.Append("\r\n                function OnBasicAuthAccountChange()\r\n                {\r\n                    document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(basicAuthAccountChangedHidden.ClientID));
		stringBuilder.Append("').value = '1';\r\n                }\r\n                function OnDigestAuthAccountChange()\r\n                {\r\n                    document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(digestAuthAccountChangedHidden.ClientID));
		stringBuilder.Append("').value = '1';\r\n                }\r\n                function OnNTLMAuthAccountChange()\r\n                {\r\n                    document.getElementById('");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(ntlmAuthAccountChangedHidden.ClientID));
		stringBuilder.Append("').value = '1';\r\n                }\r\n            ");
		SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "__EditResultSourceScripts__", stringBuilder.ToString());
	}

	protected void InitializeAuthenticationSection()
	{
		if (localSharepointRadioButton.Checked)
		{
			if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode || Source == null || Source.AuthInfo == null || Source.AuthInfo.AuthenticationType == FederationAuthType.LocalNTAuth)
			{
				localSharepointDefaultAuthRadioButton.Checked = true;
				return;
			}
			FederationAuthType authenticationType = Source.AuthInfo.AuthenticationType;
			if (authenticationType == FederationAuthType.SingleAccountBasicAuth)
			{
				AccountAuthCredentials accountAuthCredentials = Source.AuthInfo.Data as AccountAuthCredentials;
				localSharepointBasicAuthRadioButton.Checked = true;
				localAccessUsernameTextBox.Text = SPHttpUtility.NoEncode(accountAuthCredentials.UserName);
				localAccessPasswordTextBox.Text = SPHttpUtility.NoEncode("random password");
				localAccessPasswordConfirmTextBox.Text = localAccessPasswordTextBox.Text;
				if (string.IsNullOrEmpty(accountAuthCredentials.UserName) || string.IsNullOrEmpty(accountAuthCredentials.Password))
				{
					localBasicAuthAccountChangedHidden.Text = SPHttpUtility.NoEncode("1");
				}
			}
		}
		else if (remoteSharepointRadioButton.Checked)
		{
			if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode || Source == null || Source.AuthInfo == null)
			{
				remoteSharepointDefaultAuthRadioButton.Checked = true;
				return;
			}
			FederationAuthType authenticationType2 = Source.AuthInfo.AuthenticationType;
			if (authenticationType2 == FederationAuthType.SSO)
			{
				SsoAuthData ssoAuthData = Source.AuthInfo.Data as SsoAuthData;
				remoteSharepointReverseProxyAuthRadioButton.Checked = true;
				if (ssoAuthData.SsoAppId != null)
				{
					remoteReverseProxyCertIdTextBox.Text = SPHttpUtility.NoEncode(ssoAuthData.SsoAppId);
				}
			}
			else
			{
				remoteSharepointDefaultAuthRadioButton.Checked = true;
			}
		}
		else
		{
			if (!openSearchRadioButton.Checked)
			{
				return;
			}
			if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode || Source == null || Source.AuthInfo == null)
			{
				noneRadioButton.Checked = true;
				return;
			}
			switch (Source.AuthInfo.AuthenticationType)
			{
			case FederationAuthType.ApplicationPoolIdentity:
				if (IsNonDefaultTenant(objectOwner.SPSiteSubscriptionId))
				{
					noneRadioButton.Checked = true;
				}
				else
				{
					appPoolAuthRadioButton.Checked = true;
				}
				break;
			case FederationAuthType.SingleAccountBasicAuth:
			{
				AccountAuthCredentials accountAuthCredentials4 = Source.AuthInfo.Data as AccountAuthCredentials;
				corpBasicAuthRadioButton.Checked = true;
				basicAuthUsernameTextBox.Text = SPHttpUtility.NoEncode(accountAuthCredentials4.UserName);
				basicAuthPasswordTextBox.Text = SPHttpUtility.NoEncode("random password");
				basicAuthPasswordConfirmTextBox.Text = basicAuthPasswordTextBox.Text;
				if (string.IsNullOrEmpty(accountAuthCredentials4.UserName) || string.IsNullOrEmpty(accountAuthCredentials4.Password))
				{
					basicAuthAccountChangedHidden.Text = SPHttpUtility.NoEncode("1");
				}
				break;
			}
			case FederationAuthType.SingleAccountDigest:
			{
				AccountAuthCredentials accountAuthCredentials2 = Source.AuthInfo.Data as AccountAuthCredentials;
				corpDigestAuthRadioButton.Checked = true;
				digestAuthUsernameTextBox.Text = SPHttpUtility.NoEncode(accountAuthCredentials2.UserName);
				digestAuthPasswordTextBox.Text = SPHttpUtility.NoEncode("random password");
				digestAuthPasswordConfirmTextBox.Text = digestAuthPasswordTextBox.Text;
				if (string.IsNullOrEmpty(accountAuthCredentials2.UserName) || string.IsNullOrEmpty(accountAuthCredentials2.Password))
				{
					digestAuthAccountChangedHidden.Text = SPHttpUtility.NoEncode("1");
				}
				break;
			}
			case FederationAuthType.SingleAccountFormsAuthentication:
			{
				FormsAuthCredentials formsAuthCredentials = Source.AuthInfo.Data as FormsAuthCredentials;
				corpFormsAuthRadioButton.Checked = true;
				NameValueCollection nameValueCollection3 = new NameValueCollection();
				NameValueCollection nameValueCollection4 = new NameValueCollection();
				StringCollection stringCollection2 = new StringCollection();
				nameValueCollection3.Add("publicinput", "publicinput");
				nameValueCollection4.Add("privateinput", "privateinput");
				stringCollection2.Add("storedcookie");
				string text2 = "http://server/login.aspx";
				Uri loginPageUri2 = new Uri(text2);
				string text3 = "get";
				if (formsAuthCredentials != null)
				{
					loginPageUri2 = new Uri(formsAuthCredentials.ErrorPageUrl);
					text2 = (string.IsNullOrEmpty(formsAuthCredentials.AuthSubmissionPath) ? text2 : formsAuthCredentials.AuthSubmissionPath);
					text3 = (string.IsNullOrEmpty(formsAuthCredentials.AuthSubmissionMethod) ? text3 : formsAuthCredentials.AuthSubmissionMethod);
				}
				formsAuthenticationControl.Initialize(loginPageUri2, text3, text2, nameValueCollection3, nameValueCollection4, stringCollection2, Source.LastModifiedDate.ToLocalTime());
				break;
			}
			case FederationAuthType.SingleAccountNTLM:
			{
				ntlmAuthRadioButton.Checked = true;
				AccountAuthCredentials accountAuthCredentials3 = Source.AuthInfo.Data as AccountAuthCredentials;
				bool flag = false;
				if (accountAuthCredentials3 != null)
				{
					flag = !string.IsNullOrEmpty(accountAuthCredentials3.UserName) && !string.IsNullOrEmpty(accountAuthCredentials3.Password);
					ntlmUsernameTextBox.Text = SPHttpUtility.NoEncode(accountAuthCredentials3.UserName);
					ntlmPasswordTextBox.Text = SPHttpUtility.NoEncode("random password");
					ntlmPasswordConfirmTextBox.Text = ntlmPasswordTextBox.Text;
				}
				if (!flag)
				{
					ntlmAuthAccountChangedHidden.Text = SPHttpUtility.NoEncode("1");
				}
				break;
			}
			case FederationAuthType.SingleAccountCookie:
			{
				corpCookiesAuthRadioButton.Checked = true;
				CookieAuthData cookieAuthData = Source.AuthInfo.Data as CookieAuthData;
				NameValueCollection nameValueCollection = new NameValueCollection();
				NameValueCollection nameValueCollection2 = new NameValueCollection();
				StringCollection stringCollection = new StringCollection();
				nameValueCollection.Add("publicinput", "publicinput");
				nameValueCollection2.Add("privateinput", "privateinput");
				stringCollection.Add("storedcookie");
				string text = "http://server/login.aspx";
				Uri loginPageUri = new Uri(text);
				string authSubmissionMethod = "get";
				if (cookieAuthData != null)
				{
					loginPageUri = new Uri(cookieAuthData.ErrorPageUrl);
				}
				cookiesAuthenticationControl.Initialize(loginPageUri, authSubmissionMethod, text, nameValueCollection, nameValueCollection2, stringCollection, Source.LastModifiedDate.ToLocalTime());
				break;
			}
			default:
				noneRadioButton.Checked = true;
				break;
			}
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (Page.IsValid && SaveSource())
		{
			RedirectToManageSourcePage();
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		RedirectToManageSourcePage();
	}

	protected void RedirectToManageSourcePage()
	{
		string empty = string.Empty;
		if (objectOwner.Level == SearchObjectLevel.Ssa)
		{
			empty = "ManageResultSourcesSSA.aspx?" + SearchObjectAdminPageBase.GetPageLevelParam(objectOwner.Level);
			empty = SearchApplicationAdminPageBase.AddSearchApplicationParameterToUrl(empty, ssa);
			SPUtility.Redirect(empty, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		else
		{
			empty = "ManageResultSources.aspx?" + SearchObjectAdminPageBase.GetPageLevelParam(objectOwner.Level);
			SPUtility.Redirect(empty, SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
		}
	}

	public void ValidateLocalSourceBasicAuthUserName(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (localSharepointRadioButton.Checked && localSharepointBasicAuthRadioButton.Checked)
		{
			args.IsValid = !string.IsNullOrEmpty(localAccessUsernameTextBox.Text);
		}
	}

	public void ValidateLocalSourceBasicAuthPassword(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (localSharepointBasicAuthRadioButton.Checked && localSharepointBasicAuthRadioButton.Checked)
		{
			args.IsValid = localAccessPasswordTextBox.Text != null && string.Equals(localAccessPasswordTextBox.Text, localAccessPasswordConfirmTextBox.Text, StringComparison.Ordinal);
		}
	}

	public void ValidateBasicAuthUserName(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (openSearchRadioButton.Checked && corpBasicAuthRadioButton.Checked)
		{
			args.IsValid = !string.IsNullOrEmpty(basicAuthUsernameTextBox.Text);
		}
	}

	public void ValidateBasicAuthPassword(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (openSearchRadioButton.Checked && corpBasicAuthRadioButton.Checked)
		{
			args.IsValid = basicAuthPasswordTextBox.Text != null && string.Equals(basicAuthPasswordTextBox.Text, basicAuthPasswordConfirmTextBox.Text, StringComparison.Ordinal);
		}
	}

	public void ValidateDigestAuthUserName(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (openSearchRadioButton.Checked && corpDigestAuthRadioButton.Checked)
		{
			args.IsValid = !string.IsNullOrEmpty(digestAuthUsernameTextBox.Text);
		}
	}

	public void ValidateDigestAuthPassword(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (openSearchRadioButton.Checked && corpDigestAuthRadioButton.Checked)
		{
			args.IsValid = digestAuthPasswordTextBox != null && string.Equals(digestAuthPasswordTextBox.Text, digestAuthPasswordConfirmTextBox.Text, StringComparison.Ordinal);
		}
	}

	public void ValidateNTLMUserName(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (openSearchRadioButton.Checked && ntlmAuthRadioButton.Checked)
		{
			args.IsValid = !string.IsNullOrEmpty(ntlmUsernameTextBox.Text);
		}
	}

	public void ValidateNTLMPassword(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (openSearchRadioButton.Checked && ntlmAuthRadioButton.Checked)
		{
			args.IsValid = string.Equals(ntlmPasswordTextBox.Text, ntlmPasswordConfirmTextBox.Text, StringComparison.Ordinal);
		}
	}

	public void ValidateReverseProxyAuthCertSSOId(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (remoteSharepointRadioButton.Checked && remoteSharepointReverseProxyAuthRadioButton.Checked)
		{
			args.IsValid = !string.IsNullOrEmpty(remoteReverseProxyCertIdTextBox.Text);
		}
	}

	public void ValidateRemoteServiceUrl(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (!remoteSharepointRadioButton.Checked)
		{
			return;
		}
		args.IsValid = !string.IsNullOrEmpty(remoteServiceUrlTextBox.Text);
		if (!args.IsValid)
		{
			return;
		}
		try
		{
			new Uri(remoteServiceUrlTextBox.Text);
		}
		catch (UriFormatException)
		{
			args.IsValid = false;
		}
	}

	private void SetReadOnly()
	{
		BottomBtnOk.Visible = false;
		BottomBtnCancel.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ManageResultSources_OK_ButtonText);
		sourceNameTextBox.Enabled = false;
		descriptionTextBox.Enabled = false;
		testResultTextBox.Enabled = false;
		localSharepointRadioButton.Enabled = false;
		remoteSharepointRadioButton.Enabled = false;
		openSearchRadioButton.Enabled = false;
		exchangeSearchRadioButton.Enabled = false;
		sourceUrlTextBox.Enabled = false;
		remoteServiceUrlTextBox.Enabled = false;
		exchangeSourceUrlTextBox.Enabled = false;
		sharepointSearchRadioButton.Enabled = false;
		peopleSearchRadioButton.Enabled = false;
		exchangeAutoConfigureCheckBox.Enabled = false;
		exchangeMultiSourceWarning.Enabled = false;
		localSharepointDefaultAuthRadioButton.Enabled = false;
		localSharepointBasicAuthRadioButton.Enabled = false;
		remoteSharepointDefaultAuthRadioButton.Enabled = false;
		remoteSharepointReverseProxyAuthRadioButton.Enabled = false;
		remoteReverseProxyCertIdTextBox.Enabled = false;
		queryTransformationConfigureQueryTextBox.Enabled = false;
		btnLaunchQueryBuilder.Enabled = false;
		localAccessUsernameTextBox.Enabled = false;
		localAccessPasswordTextBox.Enabled = false;
		localAccessPasswordConfirmTextBox.Enabled = false;
		noneRadioButton.Enabled = false;
		corpBasicAuthRadioButton.Enabled = false;
		corpDigestAuthRadioButton.Enabled = false;
		ntlmAuthRadioButton.Enabled = false;
		appPoolAuthRadioButton.Enabled = false;
		corpFormsAuthRadioButton.Enabled = false;
		corpCookiesAuthRadioButton.Enabled = false;
		basicAuthUsernameTextBox.Enabled = false;
		basicAuthPasswordTextBox.Enabled = false;
		basicAuthPasswordConfirmTextBox.Enabled = false;
		digestAuthUsernameTextBox.Enabled = false;
		digestAuthPasswordTextBox.Enabled = false;
		digestAuthPasswordConfirmTextBox.Enabled = false;
		ntlmUsernameTextBox.Enabled = false;
		ntlmPasswordTextBox.Enabled = false;
		ntlmPasswordConfirmTextBox.Enabled = false;
		formsAuthenticationControl.Enabled = false;
		cookiesAuthenticationControl.Enabled = false;
	}

	private void TestSource(Guid sourceId)
	{
		int num = 0;
		bool flag;
		string text;
		do
		{
			flag = false;
			manager.GetSource(sourceId, objectOwner);
			KeywordQuery keywordQuery = new KeywordQuery(SPContext.Current.Web);
			keywordQuery.SourceId = sourceId;
			keywordQuery.QueryText = "Microsoft";
			keywordQuery.SortList.Clear();
			keywordQuery.RefinementFilters.Clear();
			keywordQuery.HiddenConstraints = "";
			keywordQuery.Refiners = "";
			keywordQuery.SelectProperties.Clear();
			keywordQuery.HitHighlightedProperties.Clear();
			keywordQuery.EnableStemming = false;
			keywordQuery.EnablePhonetic = false;
			keywordQuery.EnableNicknames = false;
			keywordQuery.TrimDuplicates = false;
			keywordQuery.BypassResultTypes = false;
			keywordQuery.ReorderingRules.Clear();
			keywordQuery.EnableInterleaving = false;
			keywordQuery.EnableQueryRules = false;
			keywordQuery.ProcessBestBets = false;
			keywordQuery.ProcessPersonalFavorites = false;
			SearchExecutor searchExecutor = new SearchExecutor();
			text = "";
			try
			{
				searchExecutor.ExecuteQuery(keywordQuery);
			}
			catch (RemoteSharepointException ex)
			{
				editSourceFieldToFocusOn.Value = 1.ToString();
				RemoteSharepointException.RemoteSharePointExceptionInfo details = RemoteSharepointException.GetDetails(ex.Message);
				StringBuilder stringBuilder = new StringBuilder();
				switch (details.exType)
				{
				case RemoteSharepointException.RemoteSharePointExceptionType.WebException:
					stringBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RemoteSharepointSourceTestFailureReason_Web));
					break;
				case RemoteSharepointException.RemoteSharePointExceptionType.CertException:
					stringBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RemoteSharepointSourceTestFailureReason_SSO));
					editSourceFieldToFocusOn.Value = 2.ToString();
					break;
				default:
					stringBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RemoteSharepointSourceTestFailureReason_General));
					break;
				}
				stringBuilder.Append(" ");
				stringBuilder.Append(details.exMessage);
				text = stringBuilder.ToString();
			}
			catch (ArgumentOutOfRangeException ex2)
			{
				text = ex2.Message;
				if (ex2.InnerException != null)
				{
					text = text + "(" + ex2.InnerException.Message + ")";
				}
				if (text.Contains("Parameter name: SourceId"))
				{
					num++;
					if (num < 20)
					{
						flag = true;
						Thread.Sleep(1000);
					}
				}
			}
			catch (Exception ex3)
			{
				text = ex3.Message;
				if (ex3.InnerException != null)
				{
					text = text + "(" + ex3.InnerException.Message + ")";
				}
			}
		}
		while (flag);
		BottomBtnCancel.OnClientClick = "CancelTestSource();return false;";
		if (string.IsNullOrEmpty(text))
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TestResultSource_TestDetailsTextBox_Value_Succeeded);
			BottomTestBtnEdit.Visible = false;
			BottomBtnCancel.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Schema_OkButton_Text));
		}
		else
		{
			BottomTestBtnEdit.Visible = true;
		}
		testResultTextBox.Text = SPHttpUtility.HtmlEncode(text);
	}

	private bool DoesAppropriateNumberOfExchangeSourceExists()
	{
		SearchObjectFilter filter = new SearchObjectFilter(objectOwner);
		int num = (from source in Manager.ListSources(filter, includeInactive: false)
			where source.ProviderId == Microsoft.Office.Server.Search.Administration.Query.SearchProvider.ExchangeSearchProviderGuid
			select source).Count();
		if (mode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode)
		{
			return num > 1;
		}
		return num > 0;
	}

	private static bool IsNonDefaultTenant(Guid subscriptionId)
	{
		if (subscriptionId == Guid.Empty || subscriptionId == SearchObjectOwner.DefaultTenantId)
		{
			return false;
		}
		return true;
	}
}
