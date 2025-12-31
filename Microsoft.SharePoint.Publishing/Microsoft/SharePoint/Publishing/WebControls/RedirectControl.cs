using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Server control that redirects the current user to the URL specified in the RedirectURL field of the current page. This redirect happens only if the page is currently published and that user does not have rights to edit the page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RedirectControl : Control
{
	private enum RenderMessage
	{
		ForPublishedPage,
		ForUnPublishedPage
	}

	private const string MainEditPageFunctionName = "SwitchRedirectPageToEditMode";

	private const string SwitchRedirectPageToEditModePostBackEventArgument = "switchRedirectPageToEdit";

	private RenderMessage message;

	private string onlyURL;

	private bool currentFileIsPublished;

	private bool setHeaderForRedirect;

	private bool pageCheckOutAttempted;

	private int secBeforeRedirect = 5;

	/// <summary>A read/write property to get or set the number of seconds before redirection to another Web page or document.</summary>
	/// <returns>An integer representing the number of seconds before redirection occurs.</returns>
	public int SecondsBeforeRedirect
	{
		get
		{
			return secBeforeRedirect;
		}
		set
		{
			secBeforeRedirect = value;
		}
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Init" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		CombinedBasePermissions combinedBasePermissions = ConsoleNode.CurrentPermissions();
		SPBasePermissions listItemPermissions = combinedBasePermissions.ListItemPermissions;
		currentFileIsPublished = SPContext.Current.FileLevel == SPFileLevel.Published;
		string text = null;
		try
		{
			text = SPContext.Current.ListItem["RedirectURL"].ToString();
		}
		catch (ArgumentException)
		{
		}
		catch (NullReferenceException)
		{
		}
		if (!string.IsNullOrEmpty(text))
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(text);
			if (!string.IsNullOrEmpty(sPFieldUrlValue.Url))
			{
				if (SPContext.Current != null)
				{
					SPSite site = SPContext.Current.Site;
					onlyURL = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(sPFieldUrlValue.Url, site.Zone);
				}
				else
				{
					onlyURL = sPFieldUrlValue.Url;
				}
			}
		}
		if (ConsoleNode.UserHasRightsBasedOnEffectiveBasePermissions(SPBasePermissions.EditListItems, listItemPermissions, PermissionMode.All))
		{
			if (currentFileIsPublished && !ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
			{
				message = RenderMessage.ForPublishedPage;
				setHeaderForRedirect = true;
			}
			else
			{
				message = RenderMessage.ForUnPublishedPage;
			}
		}
		else if (ConsoleNode.UserHasRightsBasedOnEffectiveBasePermissions(SPBasePermissions.ViewListItems, listItemPermissions, PermissionMode.All) && !string.IsNullOrEmpty(onlyURL))
		{
			SPUtility.Redirect(onlyURL, SPRedirectFlags.Trusted | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		CssRegistration.Register("Themable/portal.css");
		base.OnInit(e);
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack)
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.ForceCheckout && !pageCheckOutAttempted && ConsoleUtilities.IsCurrentlyInSomeEditMode(Page))
			{
				SPFile contextualFile = ConsoleUtilities.ContextualFile;
				if (contextualFile != null && WebPartManager.GetCurrentWebPartManager(Page).Personalization.Scope == PersonalizationScope.Shared)
				{
					if (contextualFile.CheckOutType == SPFile.SPCheckOutType.None)
					{
						contextualFile.CheckOut();
						contextualFile.Update();
						if (contextualFile.Level.Equals(SPFileLevel.Checkout))
						{
							message = RenderMessage.ForUnPublishedPage;
							setHeaderForRedirect = false;
						}
					}
					else if (ConsoleUtilities.IsCheckedOutByOtherUser(contextualFile))
					{
						ULS.SendTraceTag(930036021u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Current page can not be edited because it is checked out by another user: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
						returnCheckOutFailedOnEditModeError("AlreadyCheckedOut");
					}
					else
					{
						message = RenderMessage.ForUnPublishedPage;
						setHeaderForRedirect = false;
					}
				}
			}
			pageCheckOutAttempted = true;
		}
		base.OnLoad(e);
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.PreRender" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (setHeaderForRedirect)
		{
			string script = "function SwitchRedirectPageToEditMode() { " + ConsoleUtilities.WebPartModeSwitchingJavascript(Page, switchToDesign: true) + Page.ClientScript.GetPostBackEventReference(this, "switchRedirectPageToEdit") + "; }";
			SPPageContentManager.RegisterClientScriptBlock(Page, typeof(RedirectControl), "mainEditModeScript", script);
		}
		base.OnPreRender(e);
	}

	/// <summary>Notifies controls to create any child controls they contain in preparation for posting back or rendering.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (setHeaderForRedirect)
		{
			LiteralControl literalControl = new LiteralControl();
			string valueToEncode = "<meta http-equiv=\"refresh\" content=\"" + secBeforeRedirect + "; url=" + HttpEncodingUtility.HtmlAttributeEncode(onlyURL) + "\" />";
			literalControl.Text = SPHttpUtility.NoEncode(valueToEncode);
			Page.Header.Controls.Add(literalControl);
		}
		base.CreateChildControls();
	}

	/// <summary>Sends server control content to a provided <see cref="T:System.Web.UI.HtmlTextWriter" /> object, which writes the content to be rendered on the client.</summary>
	/// <param name="writer">The <see cref="T:System.Web.UI.HtmlTextWriter" /> object that receives the server control content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		string text = "";
		string text2 = "";
		string text3 = "";
		switch (message)
		{
		case RenderMessage.ForPublishedPage:
			text = Resources.GetFormattedString("RedirectPagePublishedPageMessage", SPHttpUtility.HtmlEncode(onlyURL), secBeforeRedirect.ToString(CultureInfo.InvariantCulture.NumberFormat));
			text3 += "<a class = \"ms-redirectControl\" id=\"openPageInEditMode\" href=\"javascript:SwitchRedirectPageToEditMode();\">";
			text3 += Resources.GetString("RedirectPagePublishedPageMessageHyperLinkText");
			text3 += "</a>";
			writer.Write("<div class=\"ms-redirectControl\">" + text + "</div>");
			writer.Write("<div>" + text3 + "</div>");
			break;
		case RenderMessage.ForUnPublishedPage:
			text = Resources.GetString("RedirectPageunPublishedPageMessage");
			if (!string.IsNullOrEmpty(onlyURL))
			{
				string text4 = text3;
				text3 = text4 + "<a class = \"ms-redirectControl\" target=\"_blank\" href=\"" + HttpEncodingUtility.HtmlAttributeEncode(onlyURL) + "\" title=\"" + Resources.GetString("RedirectPageunPublishedPageMessageHyperLinkToolTip") + "\">" + Resources.GetString("RedirectPageunPublishedPageMessageHyperLinkText") + "</a>";
			}
			text2 = Resources.GetFormattedString("RedirectPageunPublishedPageMessagePreviewMessage", text3);
			writer.Write("<div class=\"ms-redirectControl\">" + text + "</div>");
			writer.Write("<div class=\"ms-redirectControl\">" + text2 + "</div>");
			break;
		}
		writer.Write("<br/>");
		base.Render(writer);
	}

	private static void returnCheckOutFailedOnEditModeError(string errorMessageName)
	{
		if (ConsoleUtilities.GetContextualFormModeFromPostedForm() != SPControlMode.Display)
		{
			HttpContext current = HttpContext.Current;
			SPUtility.Redirect(ConsoleUtilities.AddQueryStringParameterToUrl(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.AbsoluteUri), "AuthoringError", errorMessageName), SPRedirectFlags.Default, current);
		}
		else
		{
			SPUtility.TransferToErrorPage(Resources.GetFormattedString("CheckOutFailedGetRequestExceptionCase"));
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.RedirectControl" /> class.</summary>
	public RedirectControl()
	{
	}
}
