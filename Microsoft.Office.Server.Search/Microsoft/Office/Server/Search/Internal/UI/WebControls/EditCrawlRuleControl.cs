using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Remoting;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditCrawlRuleControl : UserControl
{
	protected enum PageMode
	{
		AddRuleMode,
		EditRuleMode
	}

	protected PageMode mode;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator valCustomPath;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator valCustomCredentials;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator valCustomCookie;

	protected PageLevelError pageLevelError;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox pathTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox useRegExp;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton excludeRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton includeRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox suppressIndexingCheckBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox includeComplexUrlsCheckBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox includeComplexUrlsInExclusionsCheckBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox crawlAsHttpCheckBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton defaultAccessRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton httpAnonymousAccessRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton accountAccessRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton certificateAccessRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton formsAuthRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton cookiesAuthRadioButton;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox accountAccessUsernameTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox accountAccessPasswordTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox accountAccessPasswordConfirmTextBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCheckBox basicAuthCheckBox;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator accountUsernameValidator;

	protected InputFormDropDownList certificateAccessDropDown;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator certificateAccessValidator;

	protected TextBoxLoc accountChangedHidden;

	protected FormsAuthenticationControl formsAuthenticationControl;

	protected CookiesAuthenticationControl cookiesAuthenticationControl;

	private Microsoft.Office.Server.Search.Administration.Content content;

	private SearchServiceApplication searchApp;

	private int startAtIndex;

	private SearchUserControlMode userControlMode;

	public SearchServiceApplication SearchApp
	{
		get
		{
			return searchApp;
		}
		set
		{
			searchApp = value;
		}
	}

	internal int StartAt
	{
		get
		{
			return startAtIndex;
		}
		set
		{
			startAtIndex = value;
		}
	}

	public SearchUserControlMode UserControlMode
	{
		get
		{
			return userControlMode;
		}
		set
		{
			userControlMode = value;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		formsAuthenticationControl.SearchApplication = SearchApp;
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		RegisterScripts();
		pathTextBox.Focus();
		string text = base.Request.QueryString["path"];
		string text2 = base.Request.QueryString["addPath"];
		if (string.IsNullOrEmpty(text))
		{
			mode = PageMode.AddRuleMode;
			if (!string.IsNullOrEmpty(text2))
			{
				pathTextBox.Text = text2;
			}
		}
		else
		{
			mode = PageMode.EditRuleMode;
		}
		content = new Microsoft.Office.Server.Search.Administration.Content(SearchApp);
		if (base.IsPostBack)
		{
			return;
		}
		string[] array = content.ClientCertificateNames;
		if (array == null)
		{
			array = new string[0];
		}
		for (int num = array.Length - 1; num >= 0; num--)
		{
			if (!string.IsNullOrEmpty(array[num]))
			{
				certificateAccessDropDown.Items.Add(array[num]);
			}
		}
		string text3 = content.DefaultGatheringAccount;
		if (string.IsNullOrEmpty(text3))
		{
			text3 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ManageSearchService_None_Label);
		}
		defaultAccessRadioButton.Text = string.Format(CultureInfo.CurrentCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_DefaultAccessRadio_Label), new object[1] { text3 });
		if (mode == PageMode.AddRuleMode)
		{
			if (!base.IsPostBack && string.Compare(base.Request.QueryString["addruletype"], CrawlRuleType.InclusionRule.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				bool result = false;
				if (!bool.TryParse(base.Request.QueryString["addsuppressindexing"], out result))
				{
					result = false;
				}
				bool result2 = false;
				if (!bool.TryParse(base.Request.QueryString["addcomplexurl"], out result2))
				{
					result2 = false;
				}
				bool result3 = false;
				if (!bool.TryParse(base.Request.QueryString["addcrawlashttp"], out result3))
				{
					result3 = false;
				}
				CrawlRuleAuthenticationType authType = CrawlRuleAuthenticationType.DefaultRuleAccess;
				string strA = base.Request.QueryString["addauthtype"];
				if (string.Compare(strA, CrawlRuleAuthenticationType.DefaultRuleAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.DefaultRuleAccess;
				}
				else if (string.Compare(strA, CrawlRuleAuthenticationType.BasicAccountRuleAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.BasicAccountRuleAccess;
				}
				else if (string.Compare(strA, CrawlRuleAuthenticationType.NTLMAccountRuleAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.NTLMAccountRuleAccess;
				}
				else if (string.Compare(strA, CrawlRuleAuthenticationType.CertificateRuleAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.CertificateRuleAccess;
				}
				else if (string.Compare(strA, CrawlRuleAuthenticationType.FormRuleAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.FormRuleAccess;
				}
				else if (string.Compare(strA, CrawlRuleAuthenticationType.CookieRuleAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.CookieRuleAccess;
				}
				else if (string.Compare(strA, CrawlRuleAuthenticationType.AnonymousAccess.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
				{
					authType = CrawlRuleAuthenticationType.AnonymousAccess;
				}
				PreFillProvisionValues(result, result2, result3, authType, null, fillPassword: false, base.Request.QueryString["addcertname"], null, null, DateTime.UtcNow);
			}
		}
		else
		{
			CrawlRule crawlRule = null;
			try
			{
				crawlRule = content.CrawlRules[text];
			}
			catch
			{
				pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_NoSuchRule_Error);
				return;
			}
			pathTextBox.Text = crawlRule.Path;
			useRegExp.Checked = crawlRule.IsAdvancedRegularExpression;
			if (crawlRule.Type == CrawlRuleType.ExclusionRule)
			{
				excludeRadioButton.Checked = true;
				includeRadioButton.Checked = false;
				includeComplexUrlsInExclusionsCheckBox.Checked = crawlRule.FollowComplexUrls;
			}
			else if (crawlRule.Type == CrawlRuleType.InclusionRule)
			{
				PreFillProvisionValues(crawlRule.SuppressIndexing, crawlRule.FollowComplexUrls, crawlRule.CrawlAsHttp, crawlRule.AuthenticationType, crawlRule.AuthenticationPath, fillPassword: true, crawlRule.AccountName, crawlRule.ErrorPages, crawlRule.Method, crawlRule.AccountLastModified);
			}
			else
			{
				pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_InvalidType_Error);
			}
		}
	}

	private void PreFillProvisionValues(bool suppressIndexing, bool followComplexUrls, bool crawlAsHttp, CrawlRuleAuthenticationType authType, string authPath, bool fillPassword, string accountName, StringCollection errorPages, string method, DateTime accountLastModified)
	{
		excludeRadioButton.Checked = false;
		includeRadioButton.Checked = true;
		suppressIndexingCheckBox.Checked = suppressIndexing;
		includeComplexUrlsCheckBox.Checked = followComplexUrls;
		crawlAsHttpCheckBox.Checked = crawlAsHttp;
		defaultAccessRadioButton.Checked = false;
		httpAnonymousAccessRadioButton.Checked = false;
		accountAccessRadioButton.Checked = false;
		certificateAccessRadioButton.Checked = false;
		formsAuthRadioButton.Checked = false;
		cookiesAuthRadioButton.Checked = false;
		switch (authType)
		{
		case CrawlRuleAuthenticationType.DefaultRuleAccess:
			defaultAccessRadioButton.Checked = true;
			break;
		case CrawlRuleAuthenticationType.BasicAccountRuleAccess:
			accountAccessRadioButton.Checked = true;
			basicAuthCheckBox.Checked = false;
			accountAccessUsernameTextBox.Text = accountName;
			if (fillPassword)
			{
				accountAccessPasswordTextBox.Text = "randompassword1";
				accountAccessPasswordConfirmTextBox.Text = "randompassword2";
			}
			break;
		case CrawlRuleAuthenticationType.NTLMAccountRuleAccess:
			accountAccessRadioButton.Checked = true;
			basicAuthCheckBox.Checked = true;
			accountAccessUsernameTextBox.Text = accountName;
			if (fillPassword)
			{
				accountAccessPasswordTextBox.Text = "randompassword1";
				accountAccessPasswordConfirmTextBox.Text = "randompassword2";
			}
			break;
		case CrawlRuleAuthenticationType.CertificateRuleAccess:
		{
			certificateAccessRadioButton.Checked = true;
			ListItem listItem = certificateAccessDropDown.Items.FindByValue(accountName);
			if (listItem != null)
			{
				certificateAccessDropDown.SelectedIndex = certificateAccessDropDown.Items.IndexOf(listItem);
			}
			else
			{
				certificateAccessDropDown.SelectedIndex = 0;
			}
			break;
		}
		case CrawlRuleAuthenticationType.FormRuleAccess:
		{
			formsAuthRadioButton.Checked = true;
			if (string.IsNullOrEmpty(authPath) || string.IsNullOrEmpty(method))
			{
				break;
			}
			Uri loginPageUri2 = new Uri(authPath);
			if (errorPages != null && errorPages.Count > 0)
			{
				try
				{
					loginPageUri2 = new Uri(errorPages[0]);
				}
				catch (UriFormatException)
				{
				}
			}
			NameValueCollection nameValueCollection = new NameValueCollection();
			NameValueCollection nameValueCollection2 = new NameValueCollection();
			StringCollection stringCollection2 = new StringCollection();
			nameValueCollection.Add("publicinput", "publicinput");
			nameValueCollection2.Add("privateinput", "privateinput");
			stringCollection2.Add("storedcookie");
			formsAuthenticationControl.Initialize(loginPageUri2, method, authPath, nameValueCollection, nameValueCollection2, stringCollection2, accountLastModified.ToLocalTime());
			break;
		}
		case CrawlRuleAuthenticationType.CookieRuleAccess:
		{
			cookiesAuthRadioButton.Checked = true;
			StringCollection stringCollection = new StringCollection();
			stringCollection.Add("storedcookie");
			Uri loginPageUri = null;
			if (!IsCookieFromFile(errorPages) && errorPages != null)
			{
				StringEnumerator enumerator = errorPages.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						try
						{
							loginPageUri = new Uri(current);
						}
						catch (UriFormatException)
						{
							continue;
						}
						break;
					}
				}
				finally
				{
					if (enumerator is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
			}
			StringCollection validErrorPages = GetValidErrorPages(errorPages);
			cookiesAuthenticationControl.Initialize(loginPageUri, null, null, stringCollection, validErrorPages, accountLastModified.ToLocalTime());
			break;
		}
		case CrawlRuleAuthenticationType.AnonymousAccess:
			httpAnonymousAccessRadioButton.Checked = true;
			break;
		default:
			defaultAccessRadioButton.Enabled = false;
			httpAnonymousAccessRadioButton.Enabled = false;
			accountAccessRadioButton.Enabled = false;
			certificateAccessRadioButton.Enabled = false;
			formsAuthRadioButton.Enabled = false;
			cookiesAuthRadioButton.Enabled = false;
			break;
		}
	}

	private static StringCollection GetValidErrorPages(StringCollection errorPages)
	{
		StringCollection stringCollection = new StringCollection();
		if (errorPages != null)
		{
			StringEnumerator enumerator = errorPages.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					if (!"file://local".Equals(current, StringComparison.OrdinalIgnoreCase))
					{
						stringCollection.Add(current);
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
		}
		return stringCollection;
	}

	private static bool IsCookieFromFile(StringCollection errorPages)
	{
		if (errorPages != null)
		{
			StringEnumerator enumerator = errorPages.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					if ("file://local".Equals(current, StringComparison.OrdinalIgnoreCase))
					{
						return true;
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
		}
		return false;
	}

	protected void DeleteRule(CrawlRule rule)
	{
		if (rule != null)
		{
			string path = rule.Path;
			content = new Microsoft.Office.Server.Search.Administration.Content(SearchApp);
			rule = content.CrawlRules[path];
			rule.Delete();
		}
	}

	protected void RollBackUpdateForRule(string rulePath, string oldPath, CrawlRuleType oldType, bool oldSuppress, bool oldFollow, bool oldRegExp)
	{
		content = new Microsoft.Office.Server.Search.Administration.Content(SearchApp);
		CrawlRule crawlRule = content.CrawlRules[rulePath];
		if (crawlRule != null)
		{
			crawlRule.Path = oldPath;
			crawlRule.Type = oldType;
			crawlRule.SuppressIndexing = oldSuppress;
			crawlRule.FollowComplexUrls = oldFollow;
			crawlRule.IsAdvancedRegularExpression = oldRegExp;
			crawlRule.Update();
		}
	}

	private void HandleComException(COMException ce, CrawlRuleAuthenticationType authType)
	{
		switch (ce.ErrorCode)
		{
		case -2147218174:
			valCustomPath.IsValid = false;
			valCustomPath.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditCrawlRule_DuplicateError);
			break;
		case -2147218096:
			valCustomPath.IsValid = false;
			valCustomPath.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_InvalidPath_Error);
			break;
		case -2147218132:
		case -2147023570:
			switch (authType)
			{
			case CrawlRuleAuthenticationType.NTLMAccountRuleAccess:
			case CrawlRuleAuthenticationType.BasicAccountRuleAccess:
				accountUsernameValidator.IsValid = false;
				accountUsernameValidator.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ContentAccessAccount_InvalidLogin_Error);
				break;
			case CrawlRuleAuthenticationType.CertificateRuleAccess:
				certificateAccessValidator.IsValid = false;
				break;
			}
			break;
		default:
			throw ce;
		}
	}

	internal void Commit()
	{
		if (!Page.IsValid)
		{
			return;
		}
		string text = base.Request.QueryString["path"];
		if (string.IsNullOrEmpty(text))
		{
			mode = PageMode.AddRuleMode;
		}
		else
		{
			mode = PageMode.EditRuleMode;
		}
		string text2 = pathTextBox.Text;
		bool flag = false;
		bool suppressIndexing = false;
		bool flag2 = false;
		bool crawlAsHttp = false;
		bool isAdvancedRegularExpression = false;
		if (useRegExp.Checked)
		{
			isAdvancedRegularExpression = true;
		}
		if (excludeRadioButton.Checked)
		{
			flag = false;
			flag2 = (includeComplexUrlsInExclusionsCheckBox.Checked ? true : false);
		}
		else
		{
			if (!includeRadioButton.Checked)
			{
				pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_InvalidType_Error);
				return;
			}
			flag = true;
			suppressIndexing = (suppressIndexingCheckBox.Checked ? true : false);
			flag2 = (includeComplexUrlsCheckBox.Checked ? true : false);
			crawlAsHttp = (crawlAsHttpCheckBox.Checked ? true : false);
		}
		CrawlRuleAuthenticationType crawlRuleAuthenticationType = CrawlRuleAuthenticationType.DefaultRuleAccess;
		string text3 = string.Empty;
		string strIn = string.Empty;
		if (flag)
		{
			if (defaultAccessRadioButton.Checked)
			{
				crawlRuleAuthenticationType = CrawlRuleAuthenticationType.DefaultRuleAccess;
			}
			else if (httpAnonymousAccessRadioButton.Checked)
			{
				crawlRuleAuthenticationType = CrawlRuleAuthenticationType.AnonymousAccess;
			}
			else if (accountAccessRadioButton.Checked)
			{
				text3 = accountAccessUsernameTextBox.Text;
				strIn = accountAccessPasswordTextBox.Text;
				crawlRuleAuthenticationType = (basicAuthCheckBox.Checked ? CrawlRuleAuthenticationType.NTLMAccountRuleAccess : CrawlRuleAuthenticationType.BasicAccountRuleAccess);
			}
			else if (certificateAccessRadioButton.Checked)
			{
				crawlRuleAuthenticationType = CrawlRuleAuthenticationType.CertificateRuleAccess;
				text3 = certificateAccessDropDown.SelectedItem.Text;
			}
			else if (formsAuthRadioButton.Checked)
			{
				crawlRuleAuthenticationType = CrawlRuleAuthenticationType.FormRuleAccess;
				if (!formsAuthenticationControl.IsValid)
				{
					valCustomCookie.IsValid = false;
					return;
				}
			}
			else
			{
				if (!cookiesAuthRadioButton.Checked)
				{
					pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_InvalidAuthType_Error);
					return;
				}
				crawlRuleAuthenticationType = CrawlRuleAuthenticationType.CookieRuleAccess;
				if (!cookiesAuthenticationControl.IsValid)
				{
					valCustomCookie.IsValid = false;
					return;
				}
			}
		}
		if (content == null)
		{
			content = new Microsoft.Office.Server.Search.Administration.Content(SearchApp);
		}
		CrawlRule crawlRule = null;
		if (mode == PageMode.AddRuleMode)
		{
			try
			{
				crawlRule = content.CrawlRules.Create((!flag) ? CrawlRuleType.ExclusionRule : CrawlRuleType.InclusionRule, useRegExp.Checked, text2);
				crawlRule.SuppressIndexing = suppressIndexing;
				crawlRule.FollowComplexUrls = flag2;
				crawlRule.IsAdvancedRegularExpression = isAdvancedRegularExpression;
				crawlRule.CrawlAsHttp = crawlAsHttp;
				crawlRule.Update();
				if (flag)
				{
					switch (crawlRuleAuthenticationType)
					{
					case CrawlRuleAuthenticationType.FormRuleAccess:
						SetFormsAuthCredentials(crawlRule);
						break;
					case CrawlRuleAuthenticationType.CookieRuleAccess:
						SetCookiesAuthCredentials(crawlRule);
						break;
					default:
						if (!string.IsNullOrEmpty(accountChangedHidden.Text) || crawlRuleAuthenticationType != crawlRule.AuthenticationType)
						{
							crawlRule.SetCredentials(crawlRuleAuthenticationType, text3, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringFromString(strIn));
						}
						break;
					}
				}
			}
			catch (RemotingException ex)
			{
				DeleteRule(crawlRule);
				HandleComException((COMException)ex.InnerException, crawlRuleAuthenticationType);
				return;
			}
			catch (COMException ce)
			{
				DeleteRule(crawlRule);
				HandleComException(ce, crawlRuleAuthenticationType);
				return;
			}
			catch (Exception)
			{
				DeleteRule(crawlRule);
				throw;
			}
		}
		else if (mode == PageMode.EditRuleMode)
		{
			string oldPath = string.Empty;
			CrawlRuleType oldType = CrawlRuleType.InclusionRule;
			bool oldSuppress = false;
			bool oldFollow = false;
			bool oldRegExp = false;
			try
			{
				crawlRule = content.CrawlRules[text];
				oldPath = crawlRule.Path;
				oldType = crawlRule.Type;
				oldSuppress = crawlRule.SuppressIndexing;
				oldFollow = crawlRule.FollowComplexUrls;
				oldRegExp = crawlRule.IsAdvancedRegularExpression;
				crawlRule.Path = text2;
				crawlRule.IsAdvancedRegularExpression = useRegExp.Checked;
				if (flag)
				{
					crawlRule.Type = CrawlRuleType.InclusionRule;
				}
				else
				{
					crawlRule.Type = CrawlRuleType.ExclusionRule;
				}
				crawlRule.SuppressIndexing = suppressIndexing;
				crawlRule.FollowComplexUrls = flag2;
				crawlRule.CrawlAsHttp = crawlAsHttp;
				crawlRule.Update();
			}
			catch (RemotingException ex3)
			{
				RollBackUpdateForRule(text, oldPath, oldType, oldSuppress, oldFollow, oldRegExp);
				HandleComException((COMException)ex3.InnerException, crawlRuleAuthenticationType);
				return;
			}
			catch (COMException ce2)
			{
				RollBackUpdateForRule(text, oldPath, oldType, oldSuppress, oldFollow, oldRegExp);
				HandleComException(ce2, crawlRuleAuthenticationType);
				return;
			}
			catch (Exception)
			{
				RollBackUpdateForRule(text, oldPath, oldType, oldSuppress, oldFollow, oldRegExp);
				throw;
			}
			try
			{
				if (flag)
				{
					switch (crawlRuleAuthenticationType)
					{
					case CrawlRuleAuthenticationType.FormRuleAccess:
						SetFormsAuthCredentials(crawlRule);
						goto end_IL_0427;
					case CrawlRuleAuthenticationType.CookieRuleAccess:
						SetCookiesAuthCredentials(crawlRule);
						goto end_IL_0427;
					case CrawlRuleAuthenticationType.CertificateRuleAccess:
						if (!(text3 != crawlRule.AccountName))
						{
							break;
						}
						crawlRule.SetCredentials(crawlRuleAuthenticationType, text3, null);
						goto end_IL_0427;
					}
					if (!string.IsNullOrEmpty(accountChangedHidden.Text) || crawlRuleAuthenticationType != crawlRule.AuthenticationType)
					{
						crawlRule.SetCredentials(crawlRuleAuthenticationType, text3, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringFromString(strIn));
					}
				}
				end_IL_0427:;
			}
			catch (RemotingException ex5)
			{
				HandleComException((COMException)ex5.InnerException, crawlRuleAuthenticationType);
				return;
			}
			catch (COMException ce3)
			{
				HandleComException(ce3, crawlRuleAuthenticationType);
				return;
			}
		}
		int num = 30;
		StartAt = crawlRule.Priority / num * num;
	}

	private void SetFormsAuthCredentials(CrawlRule rule)
	{
		if (formsAuthenticationControl.HasChanges)
		{
			StringCollection stringCollection = new StringCollection();
			stringCollection.Add(NormalizeLocation(formsAuthenticationControl.LoginPageLocation));
			rule.SetCredentials(CrawlRuleAuthenticationType.FormRuleAccess, formsAuthenticationControl.AuthSubmissionMethod, formsAuthenticationControl.AuthSubmissionPath, GetEncodedPairs(formsAuthenticationControl.PublicInputs), GetEncodedPairs(formsAuthenticationControl.PrivateInputs), stringCollection);
		}
	}

	private static NameValueCollection GetEncodedPairs(NameValueCollection pairs)
	{
		NameValueCollection nameValueCollection = new NameValueCollection();
		if (pairs != null)
		{
			for (int i = 0; i < pairs.AllKeys.Length; i++)
			{
				nameValueCollection.Add(SPHttpUtility.UrlKeyValueEncode(pairs.AllKeys[i]), SPHttpUtility.UrlKeyValueEncode(pairs[i]));
			}
		}
		return nameValueCollection;
	}

	private static string NormalizeLocation(string location)
	{
		try
		{
			Uri uri = new Uri(location);
			string text = uri.ToString();
			if (!string.IsNullOrEmpty(uri.Query))
			{
				text = text.Substring(0, text.Length - uri.Query.Length);
			}
			return SPHttpUtility.UrlPathEncode(text, allowHashParameter: true);
		}
		catch (UriFormatException)
		{
			return location;
		}
	}

	private void SetCookiesAuthCredentials(CrawlRule rule)
	{
		if (!cookiesAuthenticationControl.HasChanges)
		{
			return;
		}
		StringCollection stringCollection = new StringCollection();
		if (cookiesAuthenticationControl.ObtainsCookieFromUrl)
		{
			stringCollection.Add(NormalizeLocation(cookiesAuthenticationControl.LoginPageLocation));
		}
		else
		{
			stringCollection.Add("file://local");
			string[] errorPageLocations = cookiesAuthenticationControl.GetErrorPageLocations();
			string[] array = errorPageLocations;
			foreach (string value in array)
			{
				stringCollection.Add(value);
			}
		}
		rule.SetCredentials(CrawlRuleAuthenticationType.CookieRuleAccess, cookiesAuthenticationControl.CookiesAsStrings, stringCollection);
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>");
		stringBuilder.Append("\r\n                    function OnAuthenticationTypeChange()\r\n                    {\r\n                        // hide the authentiction controls\r\n                        document.getElementById('accountAccessSection').style.display = 'none';\r\n                        document.getElementById('certificateAccessSection').style.display = 'none';\r\n                        document.getElementById('formsAuthSection').style.display = 'none';\r\n                        document.getElementById('cookiesAuthSection').style.display = 'none';");
		stringBuilder.Append("\r\n                        document.getElementById('authenticationHelpText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_DefaultAuthenticationText)));
		stringBuilder.Append("';\r\n                        \r\n                        // show the ones necessary\r\n                        if(document.getElementById('");
		stringBuilder.Append(accountAccessRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                        {            \r\n                            document.getElementById('accountAccessSection').style.display = 'block';");
		stringBuilder.Append("\r\n                            document.getElementById('authenticationHelpText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_OtherAccountAuthenticationText)));
		stringBuilder.Append("';\r\n\r\n                        }\r\n                        else if(document.getElementById('");
		stringBuilder.Append(certificateAccessRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                        {\r\n                            document.getElementById('certificateAccessSection').style.display = 'block';");
		stringBuilder.Append("\r\n                            document.getElementById('authenticationHelpText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_ClientCertificateAuthenticationText)));
		stringBuilder.Append("';\r\n                        }\r\n                        else if(document.getElementById('");
		stringBuilder.Append(formsAuthRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                        {\r\n                            document.getElementById('formsAuthSection').style.display = 'block';");
		stringBuilder.Append("\r\n                            document.getElementById('authenticationHelpText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_FormsAuthenticationText)));
		stringBuilder.Append("<br/><br/>");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_FormsAuthenticationCautionText)));
		stringBuilder.Append("';\r\n                        }\r\n                        else if(document.getElementById('");
		stringBuilder.Append(cookiesAuthRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                        {\r\n                            document.getElementById('cookiesAuthSection').style.display = 'block';");
		stringBuilder.Append("\r\n                            document.getElementById('authenticationHelpText').innerHTML = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditCrawlRule_CookiesAuthenticationText)));
		stringBuilder.Append("';\r\n                        }\r\n                    }");
		stringBuilder.Append("\r\n                    function OnRuleTypeChange(init)\r\n                    {\r\n                        // disable various buttons\r\n                        if(document.getElementById('");
		stringBuilder.Append(excludeRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                        {\r\n                            document.getElementById('");
		stringBuilder.Append(includeComplexUrlsInExclusionsCheckBox.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(defaultAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(httpAnonymousAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(accountAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(certificateAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(suppressIndexingCheckBox.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(includeComplexUrlsCheckBox.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(crawlAsHttpCheckBox.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(formsAuthRadioButton.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(cookiesAuthRadioButton.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                        }\r\n                        else if(document.getElementById('");
		stringBuilder.Append(includeRadioButton.ClientID);
		stringBuilder.Append("').checked)\r\n                        {\r\n                            document.getElementById('");
		stringBuilder.Append(includeComplexUrlsInExclusionsCheckBox.ClientID);
		stringBuilder.Append("').disabled = true;\r\n                            document.getElementById('");
		stringBuilder.Append(defaultAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(httpAnonymousAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(accountAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(certificateAccessRadioButton.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(suppressIndexingCheckBox.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(includeComplexUrlsCheckBox.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(crawlAsHttpCheckBox.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(formsAuthRadioButton.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                            document.getElementById('");
		stringBuilder.Append(cookiesAuthRadioButton.ClientID);
		stringBuilder.Append("').disabled = false;\r\n                        }\r\n                        \r\n                        if(!init)\r\n                        {            \r\n                            // set authentication back to default\r\n                            document.getElementById('");
		stringBuilder.Append(defaultAccessRadioButton.ClientID);
		stringBuilder.Append("').checked = true;\r\n                            document.getElementById('");
		stringBuilder.Append(httpAnonymousAccessRadioButton.ClientID);
		stringBuilder.Append("').checked = false;\r\n                            document.getElementById('");
		stringBuilder.Append(accountAccessRadioButton.ClientID);
		stringBuilder.Append("').checked = false;\r\n                            document.getElementById('");
		stringBuilder.Append(certificateAccessRadioButton.ClientID);
		stringBuilder.Append("').checked = false;\r\n                        }\r\n                        \r\n                        OnAuthenticationTypeChange();\r\n                    }");
		stringBuilder.Append("\r\n                    function OnAccountChange()\r\n                    {\r\n                        document.getElementById('");
		stringBuilder.Append(accountChangedHidden.ClientID);
		stringBuilder.Append("').value = '1';\r\n                    }");
		stringBuilder.Append("\r\n                    function OnLoad()\r\n                    {\r\n                        // set the authentication input controls accordingly\r\n                        OnRuleTypeChange(true);\r\n                    }\r\n\r\n                    // append an onload event handler\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    { \r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnLoad');\r\n                    ");
		stringBuilder.Append("</script>");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__EditCrawlRuleScripts__", stringBuilder.ToString());
	}

	public void AccountUsernameValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (accountAccessRadioButton.Checked && string.IsNullOrEmpty(accountAccessUsernameTextBox.Text))
		{
			args.IsValid = false;
		}
	}

	public void AccountPasswordValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (accountAccessRadioButton.Checked && accountAccessPasswordTextBox.Text != accountAccessPasswordConfirmTextBox.Text)
		{
			args.IsValid = false;
		}
	}
}
