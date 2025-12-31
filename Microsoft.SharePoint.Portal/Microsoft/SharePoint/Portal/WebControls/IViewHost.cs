using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[Obsolete("This page is deprecated.")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class IViewHost : Page
{
	private SAPProducer producer;

	private string iviewUrl;

	private string errorMessage;

	private string LoginSubmit
	{
		get
		{
			string text = SPRequestParameterUtility.GetValue<string>(base.Request, "login_submit");
			if (string.IsNullOrEmpty(text))
			{
				text = "on";
			}
			return text;
		}
	}

	private string LoginDoRedirect
	{
		get
		{
			string text = SPRequestParameterUtility.GetValue<string>(base.Request, "login_do_redirect");
			if (string.IsNullOrEmpty(text))
			{
				text = "1";
			}
			return text;
		}
	}

	private string NoCertStoring
	{
		get
		{
			string text = SPRequestParameterUtility.GetValue<string>(base.Request, "no_cert_storing");
			if (string.IsNullOrEmpty(text))
			{
				text = "on";
			}
			return text;
		}
	}

	private string JAuthScheme
	{
		get
		{
			string text = SPRequestParameterUtility.GetValue<string>(base.Request, "j_authscheme");
			if (string.IsNullOrEmpty(text))
			{
				text = "default";
			}
			return text;
		}
	}

	private string UidPasswordLogon
	{
		get
		{
			string text = SPRequestParameterUtility.GetValue<string>(base.Request, "uidPasswordLogon");
			if (string.IsNullOrEmpty(text))
			{
				text = "Log+on";
			}
			return text;
		}
	}

	private SAPProducer Producer
	{
		get
		{
			if (producer == null)
			{
				string value = SPRequestParameterUtility.GetValue<string>(base.Request, "SAPHostName");
				if (value == null)
				{
					throw new ArgumentException("SAPHostName must be specified");
				}
				Dictionary<string, SAPProducer> producers = IViewConfigurationToolPart.Producers;
				if (!string.IsNullOrEmpty(IViewConfigurationToolPart.ConfigurationFileError))
				{
					throw new ArgumentException(IViewConfigurationToolPart.ConfigurationFileError);
				}
				if (!producers.ContainsKey(value))
				{
					throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.IView_ServerNotTrustedError), new object[1] { SPHttpUtility.HtmlEncode(value) }));
				}
				producer = producers[value];
			}
			return producer;
		}
	}

	private string IViewUrl
	{
		get
		{
			if (iviewUrl == null)
			{
				iviewUrl = SPRequestParameterUtility.GetValue<string>(base.Request, "IViewUrl");
				if (string.IsNullOrEmpty(iviewUrl))
				{
					throw new ArgumentException("IViewUrl must be specified");
				}
			}
			return iviewUrl;
		}
	}

	private string SSOApplicationName => Producer.SsoApplicationName;

	protected override void OnLoad(EventArgs args)
	{
		string hiddenFieldInitialValue = string.Empty;
		string hiddenFieldInitialValue2 = string.Empty;
		try
		{
			if (!string.IsNullOrEmpty(SSOApplicationName))
			{
				ISecureStoreProvider secureStoreProvider = SecureStoreProviderFactory.Create();
				try
				{
					using SecureStoreCredentialCollection secureStoreCredentialCollection = secureStoreProvider.GetCredentials(SSOApplicationName);
					SecureString secureString = null;
					SecureString secureString2 = null;
					if (secureStoreCredentialCollection != null)
					{
						foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
						{
							if (item == null)
							{
								continue;
							}
							switch (item.CredentialType)
							{
							case SecureStoreCredentialType.UserName:
							case SecureStoreCredentialType.WindowsUserName:
								if (secureString == null)
								{
									secureString = item.Credential;
								}
								break;
							case SecureStoreCredentialType.Password:
							case SecureStoreCredentialType.WindowsPassword:
								if (secureString2 == null)
								{
									secureString2 = item.Credential;
								}
								break;
							}
							if (secureString2 != null && secureString != null)
							{
								break;
							}
						}
						if (secureString != null)
						{
							hiddenFieldInitialValue = IViewUtility.GetStringFromSecureString(secureString);
						}
						if (secureString2 != null)
						{
							hiddenFieldInitialValue2 = IViewUtility.GetStringFromSecureString(secureString2);
						}
					}
				}
				catch (SecureStoreTargetApplicationNotFoundException)
				{
					errorMessage = IViewDisplayStrings.SsoApplicationNotFound;
				}
				catch (SecureStoreCredentialsNotFoundException ex2)
				{
					string text = ((ex2.CredentialManagementUrl != null) ? ex2.CredentialManagementUrl.ToString() : string.Empty);
					string text2 = IViewUtility.Format("<{0} {1}=\"javascript:var ssoWindow= window.open('{2}')\">{3}{4}{5}</{0}>", HtmlConstants.A, HtmlConstants.HRef, WCUtil.EcmaText(text), HtmlConstants.BTagStart, IViewDisplayStrings.Link, HtmlConstants.BTagEnd);
					errorMessage = string.Format(CultureInfo.CurrentCulture, IViewDisplayStrings.SetSsoCredentials, new object[1] { text2 });
				}
				catch (SecureStoreException)
				{
					errorMessage = IViewDisplayStrings.SsoError;
				}
			}
			base.OnLoad(args);
			SPPageContentManager.RegisterHiddenField(this, "login_submit", LoginSubmit);
			SPPageContentManager.RegisterHiddenField(this, "login_do_redirect", LoginDoRedirect);
			SPPageContentManager.RegisterHiddenField(this, "no_cert_storing", NoCertStoring);
			SPPageContentManager.RegisterHiddenField(this, "j_authscheme", JAuthScheme);
			SPPageContentManager.RegisterHiddenField(this, "j_user", hiddenFieldInitialValue);
			SPPageContentManager.RegisterHiddenField(this, "j_password", hiddenFieldInitialValue2);
			SPPageContentManager.RegisterHiddenField(this, "uidPasswordLogon", UidPasswordLogon);
			SPPageContentManager.RegisterHiddenField(this, "SubmitURL", GetSubmitUrl());
		}
		catch (ArgumentException ex4)
		{
			IViewUtility.LogException(ex4, "IViewHost.OnLoad");
			errorMessage = ex4.Message;
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		if (!string.IsNullOrEmpty(errorMessage))
		{
			writer.Write("<link rel=\"stylesheet\" type=\"text/css\" href=\"/_layouts/" + CultureInfo.CurrentCulture.LCID + "/styles/core.css\"/>");
			writer.Write("<html>\n<body class=\"ms-WPBody\">");
			MessagePanel messagePanel = new MessagePanel();
			Controls.Add(messagePanel);
			messagePanel.AddMessage(MessageKind.Error, htmlEncode: false, errorMessage);
			messagePanel.RenderControl(writer);
			Controls.Remove(messagePanel);
			writer.Write("\n</body>\n</html>");
		}
		else
		{
			base.Render(writer);
		}
	}

	private string GetSubmitUrl()
	{
		string text = IViewUrl.Trim();
		if (!text.StartsWith("/", StringComparison.OrdinalIgnoreCase) && !Producer.ServerUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text = "/" + text;
		}
		return Producer.ServerUrl + text;
	}
}
