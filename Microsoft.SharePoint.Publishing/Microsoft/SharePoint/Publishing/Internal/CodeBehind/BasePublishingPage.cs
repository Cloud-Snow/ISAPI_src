using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class BasePublishingPage : LayoutsPageBase
{
	protected const string DialogClosingScript = "window.frameElement.commitPopup({0});";

	internal const string FinishUrlParameterName = "Source";

	internal const string CancelUrlParameterName = "CancelSource";

	private const string PublishingUrlReferrer = "__PublishingUrlReferrer";

	private const string PublishingCancelUrl = "__PublishingCancelUrl";

	private PublishingWeb contextPublishingWeb;

	private string finishUrl;

	private string referrerUrl;

	private SPRegionalSettings contextRegionalSettings;

	internal PublishingWeb CurrentPublishingWeb => contextPublishingWeb;

	internal SPRegionalSettings CurrentRegionalSettings => contextRegionalSettings;

	protected bool RequestComesFromADialog => base.Request.QueryString["IsDlg"] == "1";

	internal virtual string FinishUrl
	{
		get
		{
			string text = SPHttpUtility.UrlPathDecode(base.Request.QueryString["Source"], allowHashParameter: false);
			if (text == null)
			{
				text = ((finishUrl != null) ? finishUrl : referrerUrl);
			}
			return text;
		}
		set
		{
			finishUrl = value;
		}
	}

	internal virtual string AlternateUrl => contextPublishingWeb.Web.ServerRelativeUrl;

	internal virtual string CancelUrl
	{
		get
		{
			string text = SPHttpUtility.UrlPathDecode(base.Request.QueryString["CancelSource"], allowHashParameter: false);
			if (text == null)
			{
				string text2 = ViewState["__PublishingCancelUrl"] as string;
				if (string.IsNullOrEmpty(text2))
				{
					return referrerUrl;
				}
				return text2;
			}
			return text;
		}
		set
		{
			ViewState["__PublishingCancelUrl"] = value;
		}
	}

	public BasePublishingPage()
	{
		base.RightsCheckMode = RightsCheckModes.OnPreInit;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		base.Response.Cache.SetCacheability(HttpCacheability.NoCache);
		SPContext context = SPContext.GetContext(HttpContext.Current);
		contextRegionalSettings = context.RegionalSettings;
		contextPublishingWeb = PublishingWeb.GetPublishingWeb(context.Web);
		if (contextPublishingWeb == null)
		{
			throw new InvalidOperationException(Resources.GetString("ErrorContextSiteNotCreated"));
		}
		if (!base.IsPostBack)
		{
			try
			{
				if (base.Request.UrlReferrer != null)
				{
					string text = SPUtility.GetWebLayoutsFolder(contextPublishingWeb.Web) + "settings.aspx";
					referrerUrl = text;
					ViewState["__PublishingUrlReferrer"] = referrerUrl;
				}
				return;
			}
			catch (UriFormatException)
			{
				ULS.SendTraceTag(946304885u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "BasePublishingPage.OnLoad: UrlReferrer could not parse '{0}'", base.Request.RawUrl);
				return;
			}
		}
		referrerUrl = ViewState["__PublishingUrlReferrer"] as string;
	}

	protected void CloseDialog(string returnValue)
	{
		base.Response.Write("<script type='text/javascript'>" + string.Format(CultureInfo.InvariantCulture, "window.frameElement.commitPopup({0});", new object[1] { returnValue }) + "</script>");
		base.Response.Flush();
		base.Response.End();
	}

	protected void CloseDialog()
	{
		CloseDialog(string.Empty);
	}

	protected void ConfigureCancelButton(Button cancelButton)
	{
		if (RequestComesFromADialog)
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "closeDialogScript", "function closeDialog(){ if(typeof(window.frameElement) != 'undefined' && window.frameElement != null) { window.frameElement.cancelPopUp(); return false; } }");
			cancelButton.UseSubmitBehavior = false;
			cancelButton.OnClientClick = "javascript: return closeDialog();";
		}
	}

	protected void HandleCancelButtonClick(object sender, EventArgs e)
	{
		if (base.Request.QueryString["IsDlg"] == "1")
		{
			CloseDialog();
		}
		else
		{
			RedirectToCancelUrl();
		}
	}

	internal void CloseDialogOrRedirectToFinishUrl(SPRedirectFlags flags = SPRedirectFlags.Default)
	{
		CloseDialogOrRedirectToFinishUrl(string.Empty, flags);
	}

	internal void CloseDialogOrRedirectToFinishUrl(string returnValue, SPRedirectFlags flags = SPRedirectFlags.Default)
	{
		if (RequestComesFromADialog)
		{
			CloseDialog(returnValue);
		}
		else
		{
			RedirectToFinishUrl(flags);
		}
	}

	internal void RedirectToFinishUrl(SPRedirectFlags flags = SPRedirectFlags.Default)
	{
		if (FinishUrl != null)
		{
			SPUtility.Redirect(FinishUrl, flags, Context);
		}
		else
		{
			SPUtility.Redirect(AlternateUrl, flags, Context);
		}
	}

	internal void RedirectToCancelUrl()
	{
		if (CancelUrl != null)
		{
			SPUtility.Redirect(CancelUrl, SPRedirectFlags.Default, Context);
		}
		else
		{
			SPUtility.Redirect(AlternateUrl, SPRedirectFlags.Default, Context);
		}
	}
}
