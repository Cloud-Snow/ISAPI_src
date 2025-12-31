using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Specifies a control that is part of the Search Administration user interface (UI), used when configuring federated locations to set credentials for locations configured to use forms authentication. </summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class FormsAuthenticationControl : WebControl, IPostBackEventHandler, INamingContainer
{
	private const string FormsAuthenticationProxyPageName = "FormsAuthenticationProxyPage.aspx";

	private const string FormsAuthInfoHiddenFieldName = "__FORMSAUTHINFO";

	private const string FormsAuthInfoViewStateKey = "FormsAuthenticationInformation";

	private const string LastModifiedTimeViewStateKey = "LastModifiedTime";

	private SearchServiceApplication searchApp;

	private SearchServiceApplicationProxy searchAppProxy;

	private NameValueCollection formPrivateInputs;

	private NameValueCollection formPublicInputs;

	private Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity formsAuthCredentialsValidity;

	private uint maxCookieLength = uint.MaxValue;

	private bool hasCookies;

	private CookieCollection cookies;

	private string loginPageLocation;

	private string authSubmissionMethod;

	private string authSubmissionPath;

	private bool padLeft;

	private string caption;

	private string buttonText;

	private AuthMode mode;

	/// <summary>Specifies the text that is displayed in the control's caption.</summary>
	protected Literal captionLabel;

	/// <summary>The text box control for the Web Part.</summary>
	protected TextBox urlTextBox;

	private DateTime LastModified
	{
		get
		{
			if (ViewState["LastModifiedTime"] == null)
			{
				ViewState["LastModifiedTime"] = DateTime.MinValue;
			}
			return (DateTime)ViewState["LastModifiedTime"];
		}
		set
		{
			ViewState["LastModifiedTime"] = value;
		}
	}

	/// <summary>Gets or sets the maximum allowed length for the forms authentication logon cookies.</summary>
	public uint MaxCookieLength
	{
		get
		{
			return maxCookieLength;
		}
		set
		{
			maxCookieLength = value;
		}
	}

	/// <summary>Gets a value indicating whether the values for the forms logon control have changed.</summary>
	public bool HasChanges
	{
		get
		{
			if (ViewState["HasChanges"] != null)
			{
				return (bool)ViewState["HasChanges"];
			}
			return false;
		}
		set
		{
			ViewState.Add("HasChanges", value);
		}
	}

	/// <summary>Gets the collection of name/value pairs representing the logon page input.</summary>
	/// <returns>The collection of name/value pairs.</returns>
	public NameValueCollection PublicInputs => new NameValueCollection(formPublicInputs);

	/// <summary>Gets the collection of name/value pairs stored as <see cref="T:System.Security.SecureString" /> values representing the logon page input.
	///
	/// </summary>
	/// <returns>The collection of name/value pairs.
	/// </returns>
	public NameValueCollection PrivateInputs => new NameValueCollection(formPrivateInputs);

	/// <summary>Gets a value indicating whether the control contains any forms authentication logon cookies. </summary>
	public bool HasCookies => hasCookies;

	/// <summary>Gets a value that indicates whether the control passes validation.</summary>
	/// <returns>true if the control passes validation; otherwise, false.</returns>
	public bool IsValid
	{
		get
		{
			if (HasCookies)
			{
				return ValidateCookieLength();
			}
			return false;
		}
	}

	/// <summary>Gets the forms authentication logon cookies.</summary>
	public CookieCollection Cookies => cookies;

	/// <summary>Gets the forms authentication logon cookies as string values.</summary>
	public StringCollection CookiesAsStrings
	{
		get
		{
			StringCollection stringCollection = new StringCollection();
			foreach (Cookie cookie in Cookies)
			{
				string format = "{0}={1}";
				stringCollection.Add(string.Format(CultureInfo.InvariantCulture, format, new object[2] { cookie.Name, cookie.Value }));
			}
			return stringCollection;
		}
	}

	/// <summary>Gets the forms logon page URL.</summary>
	/// <returns>The string that contains the logon page URL.
	/// </returns>
	public string LoginPageLocation => loginPageLocation;

	/// <summary>Gets the protocol method used for the request to the logon page.</summary>
	/// <returns>The string that represents the protocol method.</returns>
	public string AuthSubmissionMethod => authSubmissionMethod;

	/// <summary>Gets the URL that the logon page request is submitted to.</summary>
	public string AuthSubmissionPath => authSubmissionPath;

	public SearchServiceApplication SearchApplication
	{
		get
		{
			if (searchApp == null)
			{
				searchApp = SearchApplicationAdminPageBase.GetCurrentSearchApplication(Page.Request, cached: false);
			}
			return searchApp;
		}
		set
		{
			searchApp = value;
		}
	}

	public SearchServiceApplicationProxy SearchApplicationProxy
	{
		get
		{
			if (searchAppProxy == null)
			{
				searchAppProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
			}
			return searchAppProxy;
		}
		set
		{
			searchAppProxy = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether text entered in the control can be right-aligned, padding with spaces on the left.</summary>
	/// <returns>true if the control can be right-aligned and padded with spaces on the left; otherwise, false.
	/// </returns>
	public bool PadLeft
	{
		get
		{
			return padLeft;
		}
		set
		{
			padLeft = value;
		}
	}

	/// <summary>Gets the text that is displayed for the logon page URL text box.</summary>
	public string Caption
	{
		get
		{
			return caption;
		}
		set
		{
			caption = value;
		}
	}

	/// <summary>Gets the text that is displayed on the Enter Credentials button of the control.</summary>
	public string ButtonText
	{
		get
		{
			return buttonText;
		}
		set
		{
			buttonText = value;
		}
	}

	/// <summary>Gets or sets the authentication mode for the control.</summary>
	public AuthMode Mode
	{
		get
		{
			return mode;
		}
		set
		{
			if (Enum.IsDefined(typeof(AuthMode), value))
			{
				mode = value;
				return;
			}
			throw new InvalidEnumArgumentException("value", (int)value, typeof(AuthMode));
		}
	}

	/// <summary>Initializes a new instance of the <see cref="M:Microsoft.Office.Server.Search.WebControls.FormsAuthenticationControl.#ctor" /> class.</summary>
	public FormsAuthenticationControl()
	{
		captionLabel = new Literal();
		urlTextBox = new TextBox();
		mode = AuthMode.Form;
		caption = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_Caption);
		buttonText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_ButtonText);
		ClearState();
	}

	/// <summary>Initializes the control.</summary>
	/// <param name="loginPageUri">The URL for the forms logon page. </param>
	/// <param name="authSubmissionMethod">The request method for the forms logon page.</param>
	/// <param name="authSubmissionPath">The URL that the forms logon page is submitted to.</param>
	/// <param name="publicInputs">A collection of name/value pairs representing the logon page input.</param>
	/// <param name="privateInputs">A collection of name/value pairs stored as <see cref="T:System.Security.SecureString" /> values representing the logon page input.
	///
	/// </param>
	/// <param name="cookies">A collection containing the forms authentication cookies.
	/// </param>
	/// <param name="lastModified"></param>
	public void Initialize(Uri loginPageUri, string authSubmissionMethod, string authSubmissionPath, NameValueCollection publicInputs, NameValueCollection privateInputs, StringCollection cookies, DateTime lastModified)
	{
		LastModified = lastModified;
		EnsureChildControls();
		formPublicInputs.Clear();
		formPrivateInputs.Clear();
		this.cookies = new CookieCollection();
		this.authSubmissionMethod = authSubmissionMethod;
		this.authSubmissionPath = authSubmissionPath;
		if (loginPageUri != null)
		{
			loginPageLocation = loginPageUri.AbsoluteUri;
		}
		else
		{
			loginPageLocation = string.Empty;
		}
		urlTextBox.Text = loginPageLocation;
		if (publicInputs != null)
		{
			formPublicInputs = new NameValueCollection(publicInputs);
		}
		if (privateInputs != null)
		{
			formPrivateInputs = new NameValueCollection(privateInputs);
		}
		if (cookies != null)
		{
			int num = 0;
			StringEnumerator enumerator = cookies.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					this.cookies.Add(new Cookie("name" + num++, current));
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
		hasCookies = this.cookies.Count > 0;
		SerializeState();
	}

	/// <summary>Raises the OnLoad event for the <see cref="T:Microsoft.Office.Server.Search.WebControls.FormsAuthenticationControl" /> control.</summary>
	/// <param name="e">The event data.
	/// </param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Page.ClientScript.RegisterHiddenField("__FORMSAUTHINFO", string.Empty);
		EnsureChildControls();
		if (!SearchService.Service.SearchApplications.IsEmpty)
		{
			RestoreState();
		}
		if (!IsLocationEquivalent(urlTextBox.Text, loginPageLocation))
		{
			ClearState();
		}
	}

	/// <summary>Raises the PreRender event that occurs immediately before the <see cref="T:Microsoft.Office.Server.Search.WebControls.FormsAuthenticationControl" /> control is rendered to its containing Web page.</summary>
	/// <param name="e">The event data.
	/// </param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		formsAuthCredentialsValidity = Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.NoCookies;
		if (hasCookies)
		{
			if (!ValidateCookieLength())
			{
				formsAuthCredentialsValidity = Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.CookieTooLong;
			}
			else
			{
				formsAuthCredentialsValidity = Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.Ok;
			}
		}
		else if (Page.IsPostBack)
		{
			if (string.IsNullOrEmpty(urlTextBox.Text))
			{
				formsAuthCredentialsValidity = Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.UrlMissing;
			}
			else
			{
				formsAuthCredentialsValidity = Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.CouldNotAuthenticate;
			}
		}
		Page.ClientScript.RegisterHiddenField(ID + "_CookieFromUrl_Status", formsAuthCredentialsValidity.ToString(CultureInfo.InvariantCulture));
	}

	private static bool IsLocationEquivalent(string location1, string location2)
	{
		if (string.IsNullOrEmpty(location1) || string.IsNullOrEmpty(location2))
		{
			return false;
		}
		Uri uri = new Uri(location1);
		Uri uri2 = new Uri(location2);
		return uri.ToString().Equals(uri2.ToString(), StringComparison.OrdinalIgnoreCase);
	}

	/// <summary>Creates the child server controls that are rendered in this control.
	/// </summary>
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		captionLabel.ID = "CAPTIONLABEL";
		Controls.Add(captionLabel);
		urlTextBox.ID = "URLTEXTBOX";
		urlTextBox.Attributes.Add("class", "ms-fileinput");
		Controls.Add(urlTextBox);
		string key = ClientID + "__DIALOGLAUNCHSCRIPTS";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			string urlRedirect = string.Empty;
			if (SearchApplication != null)
			{
				urlRedirect = SearchApplicationAdminPageBase.FormatPageUrl(SearchAdminPageBase.CentralAdministrationUrl + "_admin/search/FormsAuthenticationProxyPage.aspx", SearchApplication);
			}
			else if (SearchApplicationProxy != null)
			{
				SPUtility.DetermineRedirectUrl("FormsAuthenticationProxyPage.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "", out urlRedirect);
			}
			string script = "\r\n\r\nfunction " + GetPrefixedName("LeftTrim") + "(sString) \r\n{\r\n    while (sString.substring(0,1) == ' ')\r\n    {\r\n        sString = sString.substring(1, sString.length);\r\n    }\r\n    return sString;\r\n}\r\n\r\nfunction " + GetPrefixedName("NormalizeUrl") + "(url)\r\n{\r\n    if (url == null)\r\n    {\r\n        return null;\r\n    }\r\n    else\r\n    {\r\n        var trimmedUrl = " + GetPrefixedName("LeftTrim") + "(url);\r\n        var isUrlOk = trimmedUrl.indexOf('http://');\r\n        if (isUrlOk != 0)\r\n        {\r\n            isUrlOk = trimmedUrl.indexOf('https://');\r\n        }\r\n        \r\n        if (isUrlOk == 0)\r\n        {\r\n            return  trimmedUrl;  \r\n        }\r\n        else\r\n        {\r\n            return null;\r\n        }\r\n    }\r\n}\r\n\r\nfunction " + GetPrefixedName("pdialog") + "(pagename, location)\r\n{\r\n    var callback = function(dialogResult,returnValue)\r\n    {\r\n        if (undefined != returnValue)\r\n        {   \r\n            var returnValueElement = document.getElementById('__FORMSAUTHINFO');\r\n            returnValueElement.value=returnValue;\r\n            " + Page.ClientScript.GetPostBackEventReference(this, string.Empty) + ";\r\n        }\r\n    }\r\n\r\n    var digestValue = document.getElementById('__REQUESTDIGEST').value;\r\n    var args = new Array();\r\n    args[0] = digestValue;\r\n    args[1] = location;\r\n\r\n    var options = {width:720, height:550, scrollbars:'yes'};\r\n    SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { SP.UI.ModalDialog.commonModalDialogOpen(pagename, options, callback, args); });\r\n}\r\n\r\nfunction " + GetPrefixedName("DoFormsAuth") + "()\r\n{\r\n    var url = document.getElementById('" + urlTextBox.ClientID + "').value;\r\n    var normalizedUrl = " + GetPrefixedName("NormalizeUrl") + "(url);\r\n    if (normalizedUrl == null)\r\n    {\r\n        alert('" + ScriptEncode(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_EnterAValidUrl) + "');\r\n    }\r\n    else\r\n    {\r\n        var proxyPageUrl = '" + urlRedirect + "';" + GetPrefixedName("pdialog") + "(proxyPageUrl, normalizedUrl );\r\n    }\r\n}\r\n\r\nfunction " + GetPrefixedName("EnableFormsAuthUI") + "()\r\n{\r\n    var el = document.getElementById('" + ClientID + "__AuthenticateButton');\r\n    if (el != null)\r\n    {\r\n        el.disabled=false;\r\n    }\r\n    el = document.getElementById('" + urlTextBox.ClientID + "');\r\n    if (el != null)\r\n    {\r\n        el.disabled=false;\r\n    }\r\n}\r\n\r\nfunction " + GetPrefixedName("DisableFormsAuthUI") + "()\r\n{\r\n    var el = document.getElementById('" + ClientID + "__AuthenticateButton');\r\n    if (el != null)\r\n    {\r\n        el.disabled=true;\r\n    }\r\n    el = document.getElementById('" + urlTextBox.ClientID + "');\r\n    if (el != null)\r\n    {\r\n        el.disabled=true;\r\n    }\r\n}\r\n\r\n";
			Page.ClientScript.RegisterClientScriptBlock(Page.GetType(), key, script, addScriptTags: true);
		}
	}

	/// <summary>Renders the HTML for the control.</summary>
	/// <param name="writer">The rendered content of the control. </param>
	protected override void Render(HtmlTextWriter writer)
	{
		EnsureChildControls();
		writer.WriteBeginTag(HtmlTextWriterTag.Span.ToString());
		writer.WriteAttribute(HtmlTextWriterAttribute.Id.ToString(), ClientID);
		if (PadLeft)
		{
			writer.WriteAttribute(HtmlTextWriterAttribute.Style.ToString(), "padding-left:11px");
		}
		else
		{
			writer.WriteAttribute(HtmlTextWriterAttribute.Style.ToString(), "padding-left:0px");
		}
		writer.Write('>'.ToString());
		writer.WriteBeginTag(HtmlTextWriterTag.Table.ToString());
		writer.WriteAttribute(HtmlTextWriterAttribute.Cellpadding.ToString(), "0");
		writer.WriteAttribute(HtmlTextWriterAttribute.Cellspacing.ToString(), "0");
		writer.WriteAttribute(HtmlTextWriterAttribute.Id.ToString(), ClientID);
		writer.Write('>'.ToString());
		WriteControlsRow(writer);
		WriteStatusRow(writer);
		writer.WriteEndTag(HtmlTextWriterTag.Table.ToString());
		writer.WriteEndTag(HtmlTextWriterTag.Span.ToString());
	}

	private bool ValidateCookieLength()
	{
		if (Cookies != null)
		{
			int num = 0;
			foreach (Cookie cookie in Cookies)
			{
				num += cookie.Name.Length;
				num += cookie.Value.Length;
				num++;
				if (num > maxCookieLength)
				{
					return false;
				}
			}
		}
		return true;
	}

	private static string ScriptEncode(string input)
	{
		return SPHttpUtility.EcmaScriptStringLiteralEncode(input);
	}

	private static string ScriptEncode(Microsoft.Office.Server.Search.LocStringId locId)
	{
		return ScriptEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(locId));
	}

	private void WriteStatusRow(HtmlTextWriter writer)
	{
		if (!Enabled)
		{
			return;
		}
		Label label = new Label();
		switch (formsAuthCredentialsValidity)
		{
		case Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.UrlMissing:
			if (Mode == AuthMode.Cookie)
			{
				label.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_CookiesAuthUrlFieldMissingErrorMessage));
			}
			else
			{
				label.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_FormsAuthUrlFieldMissingErrorMessage));
			}
			label.ForeColor = Color.Red;
			break;
		case Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.CouldNotAuthenticate:
			label.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_CouldNotAuthenticateStatusMessage), new object[1] { buttonText }));
			label.ForeColor = Color.Red;
			break;
		case Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.CookieTooLong:
			label.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CookiesAuth_CookieTooLong));
			label.ForeColor = Color.Red;
			break;
		case Microsoft.Office.Server.Search.WebControls.FormsAuthCredentialsValidity.Ok:
			if (Mode == AuthMode.Cookie)
			{
				label.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_CookiesAuthSuccessStatusMessage), new object[2]
				{
					FormatDate(LastModified),
					FormatTime(LastModified)
				}));
			}
			else
			{
				label.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FormsAuthControl_FormsAuthSuccessStatusMessage), new object[2]
				{
					FormatDate(LastModified),
					FormatTime(LastModified)
				}));
			}
			break;
		}
		writer.WriteBeginTag(HtmlTextWriterTag.Tr.ToString());
		writer.WriteAttribute(HtmlTextWriterAttribute.Style.ToString(), "padding-top:0px");
		writer.Write('>'.ToString());
		if (!string.IsNullOrEmpty(caption))
		{
			WriteControl(new Literal(), writer, null);
		}
		WriteControl(label, writer, "1");
		writer.WriteEndTag(HtmlTextWriterTag.Tr.ToString());
	}

	private void WriteControlsRow(HtmlTextWriter writer)
	{
		writer.WriteBeginTag(HtmlTextWriterTag.Tr.ToString());
		writer.Write('>'.ToString());
		if (!string.IsNullOrEmpty(caption))
		{
			captionLabel.Text = "<nobr>" + SPHttpUtility.HtmlEncode(Caption) + "</nobr>";
			WriteControl(captionLabel, writer, null);
		}
		RenderTextBoxAndButton(writer);
		writer.WriteEndTag(HtmlTextWriterTag.Tr.ToString());
	}

	private void RenderTextBoxAndButton(HtmlTextWriter writer)
	{
		urlTextBox.Columns = 40;
		urlTextBox.Enabled = Enabled;
		writer.WriteBeginTag(HtmlTextWriterTag.Td.ToString());
		writer.WriteAttribute(HtmlTextWriterAttribute.Align.ToString(), "left");
		writer.WriteAttribute(HtmlTextWriterAttribute.Nowrap.ToString(), "nowrap");
		writer.Write('>'.ToString());
		string text = (string.IsNullOrEmpty(ToolTip) ? caption : ToolTip);
		urlTextBox.ToolTip = text;
		urlTextBox.Attributes.Add(HtmlTextWriterAttribute.Alt.ToString(), text);
		urlTextBox.Attributes.Add(HtmlTextWriterAttribute.Title.ToString(), text);
		urlTextBox.RenderControl(writer);
		writer.Write("&nbsp;&nbsp;");
		writer.WriteBeginTag(HtmlTextWriterTag.Input.ToString());
		writer.WriteAttribute(HtmlTextWriterAttribute.Class.ToString(), "ms-fileinput");
		writer.WriteAttribute(HtmlTextWriterAttribute.Type.ToString(), "button");
		writer.WriteAttribute(HtmlTextWriterAttribute.Name.ToString(), ClientID + "__AuthenticateButton");
		writer.WriteAttribute(HtmlTextWriterAttribute.Id.ToString(), ClientID + "__AuthenticateButton");
		writer.WriteAttribute(HtmlTextWriterAttribute.Value.ToString(), ButtonText);
		writer.WriteAttribute(HtmlTextWriterAttribute.Title.ToString(), buttonText);
		writer.WriteAttribute(HtmlTextWriterAttribute.Alt.ToString(), buttonText);
		writer.WriteAttribute(HtmlTextWriterAttribute.Accesskey.ToString(), string.IsNullOrEmpty(AccessKey) ? "N" : AccessKey);
		writer.WriteAttribute(HtmlTextWriterAttribute.Onclick.ToString(), GetPrefixedName("DoFormsAuth();"));
		if (!Enabled)
		{
			writer.WriteAttribute(HtmlTextWriterAttribute.Disabled.ToString(), "true");
		}
		writer.Write('>'.ToString());
		writer.WriteEndTag(HtmlTextWriterTag.Input.ToString());
		writer.Write("<image id='" + ClientID + "_LROIMAGE' src='" + SPContext.Current.Web.Url + "/_layouts/images/loading.gif' style='display:none'></image>");
		writer.WriteEndTag(HtmlTextWriterTag.Td.ToString());
	}

	private static void WriteControl(Control control, HtmlTextWriter writer, string colSpan)
	{
		writer.WriteBeginTag(HtmlTextWriterTag.Td.ToString());
		writer.WriteAttribute(HtmlTextWriterAttribute.Class.ToString(), "ms-authoringcontrols");
		if (!string.IsNullOrEmpty(colSpan))
		{
			writer.WriteAttribute(HtmlTextWriterAttribute.Colspan.ToString(), colSpan);
		}
		writer.Write('>'.ToString());
		control.RenderControl(writer);
		writer.WriteEndTag(HtmlTextWriterTag.Td.ToString());
	}

	internal static string FormatDate(DateTime dateTime)
	{
		return dateTime.ToString("d", CultureInfo.CurrentUICulture);
	}

	internal static string FormatTime(DateTime dateTime)
	{
		return dateTime.ToString("T", CultureInfo.CurrentUICulture);
	}

	/// <summary>Notifies the control that it should handle an incoming postback event. </summary>
	/// <param name="eventArgument">The event data.
	/// </param>
	public void RaisePostBackEvent(string eventArgument)
	{
		SaveFormsAuthInfo();
		HasChanges = true;
	}

	private void SaveFormsAuthInfo()
	{
		LastModified = DateTime.Now;
		string valueToDecode = Page.Request.Form["__FORMSAUTHINFO"];
		valueToDecode = SPHttpUtility.HtmlDecode(valueToDecode);
		ViewState.Add("FormsAuthenticationInformation", valueToDecode);
		RestoreState();
	}

	internal void ClearUI()
	{
		urlTextBox.Text = string.Empty;
		HasChanges = true;
		ClearState();
	}

	private void ClearState()
	{
		authSubmissionMethod = null;
		loginPageLocation = null;
		authSubmissionPath = null;
		formPrivateInputs = new NameValueCollection();
		formPublicInputs = new NameValueCollection();
		cookies = new CookieCollection();
		hasCookies = false;
	}

	private void SerializeState()
	{
		string value = SerializeAuthenticationInfo(AuthSubmissionPath, AuthSubmissionMethod, formPublicInputs, formPrivateInputs, Cookies, loginPageLocation);
		ViewState.Add("FormsAuthenticationInformation", value);
	}

	private void RestoreState()
	{
		ClearState();
		string text = ViewState["FormsAuthenticationInformation"] as string;
		Microsoft.Office.Server.Search.Administration.AESEncryptionUtility aESEncryptionUtility = null;
		if (SearchApplication == null && SearchApplicationProxy == null)
		{
			return;
		}
		if (!string.IsNullOrEmpty(text))
		{
			if (SearchApplication != null)
			{
				aESEncryptionUtility = new Microsoft.Office.Server.Search.Administration.AESEncryptionUtility(SearchApplication);
			}
			else if (SearchApplicationProxy != null)
			{
				aESEncryptionUtility = new Microsoft.Office.Server.Search.Administration.AESEncryptionUtility(SearchApplicationProxy);
			}
			text = aESEncryptionUtility.Decrypt(text);
			XmlDocument xmlDocument = new XmlDocument();
			XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
			xmlReaderSettings.CloseInput = true;
			xmlReaderSettings.XmlResolver = null;
			XmlReaderSettings settings = xmlReaderSettings;
			using (XmlReader reader = XmlReader.Create(new StringReader(text), settings))
			{
				xmlDocument.Load(reader);
			}
			XmlElement documentElement = xmlDocument.DocumentElement;
			loginPageLocation = SPHttpUtility.UrlKeyValueDecode(documentElement.GetAttribute("LOGINPAGEURL"));
			authSubmissionMethod = SPHttpUtility.UrlKeyValueDecode(documentElement.GetAttribute("METHOD"));
			if (string.IsNullOrEmpty(authSubmissionMethod))
			{
				authSubmissionMethod = "GET";
			}
			authSubmissionPath = SPHttpUtility.UrlKeyValueDecode(documentElement.GetAttribute("ACTION"));
			XmlNodeList elementsByTagName = documentElement.GetElementsByTagName("PUBLICINPUT");
			if (elementsByTagName != null)
			{
				foreach (XmlElement item in elementsByTagName)
				{
					string name = SPHttpUtility.UrlKeyValueDecode(item.GetAttribute("NAME"));
					string value = SPHttpUtility.UrlKeyValueDecode(item.GetAttribute("VALUE"));
					formPublicInputs.Add(name, value);
				}
			}
			XmlNodeList elementsByTagName2 = documentElement.GetElementsByTagName("PRIVATEINPUT");
			if (elementsByTagName2 != null)
			{
				foreach (XmlElement item2 in elementsByTagName2)
				{
					string name2 = SPHttpUtility.UrlKeyValueDecode(item2.GetAttribute("NAME"));
					string value2 = SPHttpUtility.UrlKeyValueDecode(item2.GetAttribute("VALUE"));
					formPrivateInputs.Add(name2, value2);
				}
			}
			XmlNodeList elementsByTagName3 = documentElement.GetElementsByTagName("COOKIE");
			if (elementsByTagName3 != null)
			{
				foreach (XmlElement item3 in elementsByTagName3)
				{
					string name3 = SPHttpUtility.UrlKeyValueDecode(item3.GetAttribute("NAME"));
					string value3 = SPHttpUtility.UrlKeyValueDecode(item3.GetAttribute("VALUE"));
					string path = SPHttpUtility.UrlKeyValueDecode(item3.GetAttribute("PATH"));
					string domain = SPHttpUtility.UrlKeyValueDecode(item3.GetAttribute("DOMAIN"));
					cookies.Add(new Cookie(name3, value3, path, domain));
				}
			}
		}
		hasCookies = cookies.Count > 0;
	}

	internal static string GetFormInputName(string inputName, out bool isPrivate)
	{
		isPrivate = false;
		if (!string.IsNullOrEmpty(inputName))
		{
			string text = SPHttpUtility.UrlKeyValueDecode(inputName);
			if (text.StartsWith("SCRAPPED_PUBLIC_", StringComparison.Ordinal))
			{
				return text.Substring("SCRAPPED_PUBLIC_".Length);
			}
			if (text.StartsWith("SCRAPPED_PRIVATE_", StringComparison.Ordinal))
			{
				isPrivate = true;
				return text.Substring("SCRAPPED_PRIVATE_".Length);
			}
		}
		return null;
	}

	internal string SerializeAuthenticationInfo(string formAction, string formMethod, NameValueCollection publicInputs, NameValueCollection privateInputs, CookieCollection cookies, string loginPage)
	{
		Microsoft.Office.Server.Search.Administration.AESEncryptionUtility aESEncryptionUtility = null;
		if (SearchApplication != null)
		{
			aESEncryptionUtility = new Microsoft.Office.Server.Search.Administration.AESEncryptionUtility(SearchApplication);
		}
		else
		{
			if (!(SearchApplicationProxy != null))
			{
				return string.Empty;
			}
			aESEncryptionUtility = new Microsoft.Office.Server.Search.Administration.AESEncryptionUtility(SearchApplicationProxy);
		}
		return SerializeAuthenticationInfo(aESEncryptionUtility, formAction, formMethod, publicInputs, privateInputs, cookies, loginPage);
	}

	internal static string SerializeAuthenticationInfo(Microsoft.Office.Server.Search.Administration.AESEncryptionUtility encryptionUtil, string formAction, string formMethod, NameValueCollection publicInputs, NameValueCollection privateInputs, CookieCollection cookies, string loginPage)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("FORM");
		xmlDocument.AppendChild(xmlElement);
		if (!string.IsNullOrEmpty(loginPage))
		{
			WriteAttributeString("LOGINPAGEURL", loginPage, xmlElement);
		}
		if (!string.IsNullOrEmpty(formMethod))
		{
			WriteAttributeString("METHOD", formMethod, xmlElement);
		}
		if (!string.IsNullOrEmpty(formAction))
		{
			WriteAttributeString("ACTION", formAction, xmlElement);
		}
		XmlElement xmlElement2 = xmlDocument.CreateElement("INPUTS");
		xmlElement.AppendChild(xmlElement2);
		if (publicInputs != null)
		{
			for (int i = 0; i < publicInputs.Count; i++)
			{
				string attrValue = publicInputs.AllKeys[i];
				XmlElement xmlElement3 = xmlDocument.CreateElement("PUBLICINPUT");
				xmlElement2.AppendChild(xmlElement3);
				WriteAttributeString("NAME", attrValue, xmlElement3);
				WriteAttributeString("VALUE", publicInputs[i], xmlElement3);
			}
		}
		if (privateInputs != null)
		{
			for (int j = 0; j < privateInputs.Count; j++)
			{
				string attrValue2 = privateInputs.AllKeys[j];
				XmlElement xmlElement4 = xmlDocument.CreateElement("PRIVATEINPUT");
				xmlElement2.AppendChild(xmlElement4);
				WriteAttributeString("NAME", attrValue2, xmlElement4);
				WriteAttributeString("VALUE", privateInputs[j], xmlElement4);
			}
		}
		if (cookies != null)
		{
			XmlElement xmlElement5 = xmlDocument.CreateElement("COOKIES");
			xmlElement.AppendChild(xmlElement5);
			foreach (Cookie cookie in cookies)
			{
				XmlElement xmlElement6 = xmlDocument.CreateElement("COOKIE");
				xmlElement5.AppendChild(xmlElement6);
				WriteAttributeString("NAME", cookie.Name, xmlElement6);
				WriteAttributeString("VALUE", cookie.Value, xmlElement6);
				WriteAttributeString("PATH", cookie.Path, xmlElement6);
				WriteAttributeString("DOMAIN", cookie.Domain, xmlElement6);
			}
		}
		return encryptionUtil.Encrypt(xmlDocument.OuterXml);
	}

	internal static string SerializeAuthenticationInfo(SearchServiceApplication ssa, string formAction, string formMethod, NameValueCollection formInputs, CookieCollection cookies, string loginPage)
	{
		Microsoft.Office.Server.Search.Administration.AESEncryptionUtility encryptionUtil = new Microsoft.Office.Server.Search.Administration.AESEncryptionUtility(ssa);
		return SerializeAuthenticationInfo(encryptionUtil, formAction, formMethod, formInputs, cookies, loginPage);
	}

	internal static string SerializeAuthenticationInfo(SearchServiceApplicationProxy ssaProxy, string formAction, string formMethod, NameValueCollection formInputs, CookieCollection cookies, string loginPage)
	{
		Microsoft.Office.Server.Search.Administration.AESEncryptionUtility encryptionUtil = new Microsoft.Office.Server.Search.Administration.AESEncryptionUtility(ssaProxy);
		return SerializeAuthenticationInfo(encryptionUtil, formAction, formMethod, formInputs, cookies, loginPage);
	}

	internal static string SerializeAuthenticationInfo(Microsoft.Office.Server.Search.Administration.AESEncryptionUtility encryptionUtil, string formAction, string formMethod, NameValueCollection formInputs, CookieCollection cookies, string loginPage)
	{
		NameValueCollection nameValueCollection = new NameValueCollection();
		NameValueCollection nameValueCollection2 = new NameValueCollection();
		for (int i = 0; i < formInputs.Count; i++)
		{
			string inputName = formInputs.AllKeys[i];
			bool isPrivate;
			string formInputName = GetFormInputName(inputName, out isPrivate);
			if (!string.IsNullOrEmpty(formInputName))
			{
				if (isPrivate)
				{
					nameValueCollection2.Add(formInputName, formInputs[i]);
				}
				else
				{
					nameValueCollection.Add(formInputName, formInputs[i]);
				}
			}
		}
		return SerializeAuthenticationInfo(encryptionUtil, formAction, formMethod, nameValueCollection, nameValueCollection2, cookies, loginPage);
	}

	private static void WriteAttributeString(string attrName, string attrValue, XmlElement elem)
	{
		elem.SetAttribute(SPHttpUtility.UrlKeyValueEncode(attrName), SPHttpUtility.UrlKeyValueEncode(attrValue));
	}

	private string GetPrefixedName(string name)
	{
		return ClientID + "_" + name;
	}

	internal string GetEnableUIScriptReference()
	{
		return GetPrefixedName("EnableFormsAuthUI();");
	}

	internal string GetDisableUIScriptReference()
	{
		return GetPrefixedName("DisableFormsAuthUI();");
	}
}
