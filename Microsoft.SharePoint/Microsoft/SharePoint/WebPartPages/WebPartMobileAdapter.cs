using System;
using System.Drawing;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.Adapters;
using System.Web.UI.MobileControls;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides the common functionality needed by all adapters that make Web Parts on SharePoint pages accessible from mobile devices.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WebPartMobileAdapter : ControlAdapter, IDisposable
{
	/// <summary>Specifies whether an icon in a Web Part on a mobile page will function as a clickable link and, if so, whether it will link to the detailed view of the Web Part or the summary view.</summary>
	protected enum WebPartIconLink
	{
		/// <summary>Not a link.</summary>
		NoLink,
		/// <summary>Link to detailed view.</summary>
		LinkToDetailView,
		/// <summary>Link to summary view.</summary>
		LinkToSummaryView
	}

	private enum ControlContainerType
	{
		SummaryView,
		SummaryViewForFullBrowser,
		DetailView,
		DetailViewForFullBrowser
	}

	private ControlCollection m_currentControlContainer;

	private ControlContainerType m_currentContainerType;

	private Microsoft.SharePoint.Mobile.WebControls.SPMobileControlContainer m_summaryViewContainer;

	private Microsoft.SharePoint.Mobile.WebControls.SPMobileControlContainer m_detailViewContainer;

	private System.Web.UI.WebControls.Panel m_summaryViewContainerForFullBrowser;

	private System.Web.UI.WebControls.Panel m_detailViewContainerForFullBrowser;

	private System.Web.UI.MobileControls.Panel m_webPartContentPanel;

	private bool hasBeenDisposed;

	private System.Web.UI.WebControls.Panel m_webPartPagePanel;

	/// <summary>Gets the Web Part that is being adapted.</summary>
	/// <returns>The Web Part that is being adapted. (If the adapted Web Part is an <see cref="T: Microsoft.SharePoint.WebPartPages.WebPart" />, it is cast to <see cref="T:System.Web.UI.WebControls.WebParts.WebPart" /> and returned.)</returns>
	protected new System.Web.UI.WebControls.WebParts.WebPart Control
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.Control as System.Web.UI.WebControls.WebParts.WebPart;
		}
	}

	/// <summary>Gets a collection of the child controls the adapter will use to render the Web Part on a mobile page.</summary>
	/// <returns>The child controls as a collection that can be iterated.</returns>
	protected ControlCollection Controls => m_currentControlContainer;

	/// <summary>Gets the URL of the icon that represents the Web Part.</summary>
	/// <returns>The URL of the icon’s image file. </returns>
	protected virtual string WebPartIconUrl => "/" + SPUtility.ContextLayoutsFolder + "/images/itgen.gif";

	protected virtual string TitleIconUrl
	{
		get
		{
			if (CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft)
			{
				return "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpsummarytitlertl.gif";
			}
			return "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpsummarytitle.gif";
		}
	}

	/// <summary>Gets the URL of the icon that renders beside the title in the detailed view of the Web Part on a mobile page.</summary>
	/// <returns>The URL of the icon.</returns>
	protected virtual string DetailViewTitleIconUrl
	{
		get
		{
			if (CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft)
			{
				return "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpdetailtitlertl.gif";
			}
			return "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpdetailtitle.gif";
		}
	}

	/// <summary>Gets the URL of the icon that renders beside the title in the summary view of the Web Part on a mobile page.</summary>
	/// <returns>The URL of the icon.</returns>
	protected virtual string SummaryViewTitleIconUrl
	{
		get
		{
			if (CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft)
			{
				return "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpsummarytitlertl.gif";
			}
			return "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpsummarytitle.gif";
		}
	}

	/// <summary>Gets the URL of the bullet image that is used when the adapter renders a bulleted list of items.</summary>
	/// <returns>The URL of the image file.</returns>
	protected virtual string ItemBulletIconUrl => "/" + SPUtility.ContextLayoutsFolder + "/images/mblwpitembullet.gif";

	/// <summary>Gets the current SharePoint Web site</summary>
	/// <returns>The Web site.</returns>
	protected SPWeb Web
	{
		get
		{
			if (HttpContext.Current != null)
			{
				return SPControl.GetContextWeb(HttpContext.Current);
			}
			return null;
		}
	}

	/// <summary>Gets the display title of the Web Part that is being adapted.</summary>
	/// <returns>The title of the Web Part.</returns>
	protected string WebPartTitle
	{
		get
		{
			if (MobilePage != null)
			{
				if (MobilePage.TargetWebPartManager == null)
				{
					return Control.DisplayTitle;
				}
				return MobilePage.TargetWebPartManager.GetDisplayTitleInMobilePage(Control, includeClosedWebParts: false);
			}
			if (MobileWebPage != null)
			{
				if (MobileWebPage.TargetWebPartManager == null)
				{
					return Control.DisplayTitle;
				}
				return MobileWebPage.TargetWebPartManager.GetDisplayTitleInMobilePage(Control, includeClosedWebParts: false);
			}
			return Control.DisplayTitle;
		}
	}

	/// <summary>Gets URL of the mobile summary view page of the Web Part.</summary>
	/// <returns>The URL of the page.</returns>
	protected virtual string SummaryViewPageUrl
	{
		get
		{
			string targetWebPartPageUrl = WebPartMobileUtility.GetTargetWebPartPageUrl();
			string webRelativeUrlFromUrl = Web.GetWebRelativeUrlFromUrl(targetWebPartPageUrl, includeQueryString: false, canonicalizeUrl: false);
			string urlToEncode = Web.Url + '/' + webRelativeUrlFromUrl;
			string url = SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true, encodeUnicodeCharacters: true);
			return SPMobileUtility.AppendMobileQueryString(url, redirectToMobilePage: true);
		}
	}

	/// <summary>Gets the URL of the detailed mobile view page of the Web Part that is being adapted.</summary>
	/// <returns>The URL of the detailed mobile view page.</returns>
	protected virtual string DetailViewPageUrl => WebPartMobileUtility.GetDetailViewPageUrl(Web, Control.ID);

	/// <summary>Gets the URL of the Javascript function that provides expanding and collapsing of the Web Part.</summary>
	/// <returns>The URL of the Javascript function.</returns>
	protected string ExpandCollapseFunctionUrl => WebPartMobileUtility.GetExpandCollapseFunctionUrl(Control.ID);

	/// <summary>Gets an object that represents the current page, if the page is an <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" /> object.</summary>
	/// <returns>A  <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" /> that represents the current page. This is null (Nothing in Visual Basic) if the current page is not of the type <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" />.</returns>
	protected WebPartMobilePage MobilePage => base.Page as WebPartMobilePage;

	private bool IsSafeControlAdapter
	{
		get
		{
			if (MobilePage != null)
			{
				if (MobilePage.TargetWebPartManager != null && MobilePage.TargetWebPartManager.Web != null && MobilePage.TargetWebPartManager.Web.SafeControls != null)
				{
					string unsafeErrorMessage = string.Empty;
					SPWeb web = MobilePage.TargetWebPartManager.Web;
					SafeControls safeControls = web.SafeControls;
					return safeControls.IsSafeControl(web.IsAppWeb, GetType(), out unsafeErrorMessage);
				}
				return false;
			}
			if (MobileWebPage != null)
			{
				if (MobileWebPage.TargetWebPartManager != null && MobileWebPage.TargetWebPartManager.Web != null && MobileWebPage.TargetWebPartManager.Web.SafeControls != null)
				{
					string unsafeErrorMessage2 = string.Empty;
					SPWeb web2 = MobileWebPage.TargetWebPartManager.Web;
					SafeControls safeControls2 = web2.SafeControls;
					return safeControls2.IsSafeControl(web2.IsAppWeb, GetType(), out unsafeErrorMessage2);
				}
				return false;
			}
			return false;
		}
	}

	private string ContentPanelId => WebPartMobileUtility.WebPartMobileContentPanelId;

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	internal System.Web.UI.MobileControls.Panel WebPartContentPanel
	{
		get
		{
			if (m_webPartContentPanel == null)
			{
				m_webPartContentPanel = ((MobilePage is Microsoft.SharePoint.MobileControls.SPMobileWikiPage) ? RetrieveWikiWebPartPanel() : RetrieveWebPartPanel());
			}
			return m_webPartContentPanel;
		}
	}

	protected WebPartMobileWebPage MobileWebPage => base.Page as WebPartMobileWebPage;

	internal System.Web.UI.WebControls.Panel WebPartPagePanel
	{
		get
		{
			if (m_webPartPagePanel == null)
			{
				m_webPartPagePanel = ((MobileWebPage is Microsoft.SharePoint.Mobile.WebControls.SPMobileWikiPage) ? RetrieveWikiWebPartPanelAdv() : RetrieveWebPartPanelAdv());
			}
			return m_webPartPagePanel;
		}
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnInit(System.EventArgs)" /> method of the control that is being adapted.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override void OnInit(EventArgs e)
	{
		if (MobilePage == null && MobileWebPage == null)
		{
			base.OnInit(e);
		}
		else
		{
			OnInitForMobile(e);
		}
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnLoad(System.EventArgs)" /> method of the control that is being adapted.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override void OnLoad(EventArgs e)
	{
		if (MobilePage == null && MobileWebPage == null)
		{
			base.OnLoad(e);
			return;
		}
		OnLoadForMobile(e);
		if (Control == null)
		{
			string text = GetType().ToString();
			string message = WebPartPageResource.GetString("MobileInvalidWebPartMapping", text);
			throw new NotSupportedException(message);
		}
		if (MobilePage != null)
		{
			if (MobilePage.SupportsExpandCollapse)
			{
				CreateChildControlsForFullBrowser();
			}
			else
			{
				CreateChildControlsForMobile();
			}
		}
		else if (MobileWebPage != null)
		{
			if (MobileWebPage.SupportsExpandCollapse)
			{
				CreateChildControlsForFullBrowserAdv();
			}
			else
			{
				CreateChildControlsForMobileAdv();
			}
		}
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnPreRender(System.EventArgs)" /> method of the control that is being adapted.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override void OnPreRender(EventArgs e)
	{
		if (MobilePage == null && MobileWebPage == null)
		{
			base.OnPreRender(e);
		}
		else
		{
			OnPreRenderForMobile(e);
		}
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnUnload(System.EventArgs)" /> method of the control that is being adapted.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override void OnUnload(EventArgs e)
	{
		if (MobilePage == null && MobileWebPage == null)
		{
			base.OnUnload(e);
		}
		else
		{
			OnUnloadForMobile(e);
		}
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnInit(System.EventArgs)" /> method of the control that is being adapted when the control is on a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" />.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	protected virtual void OnInitForMobile(EventArgs e)
	{
		base.OnInit(e);
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnLoad(System.EventArgs)" /> method of the control that is being adapted when the control is on a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" />.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	protected virtual void OnLoadForMobile(EventArgs e)
	{
		base.OnLoad(e);
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnPreRender(System.EventArgs)" /> method of the control that is being adapted when the control is on a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" />.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	protected virtual void OnPreRenderForMobile(EventArgs e)
	{
		base.OnPreRender(e);
	}

	/// <summary>Replaces the <see cref="M:System.Web.UI.Control.OnUnload(System.EventArgs)" /> method of the control that is being adapted when the control is on a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" />.</summary>
	/// <param name="e">An object that contains data for the event.</param>
	protected virtual void OnUnloadForMobile(EventArgs e)
	{
		base.OnUnload(e);
	}

	/// <summary>When overridden in a derived class, renders a detailed view of the Web Part on mobile devices.</summary>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected virtual void CreateControlsForDetailView()
	{
		System.Web.UI.MobileControls.Image image = CreateWebPartIcon(WebPartIconLink.LinkToSummaryView);
		image.BreakAfter = false;
		System.Web.UI.MobileControls.Label child = CreateWebPartLabel();
		System.Web.UI.MobileControls.Label label = new System.Web.UI.MobileControls.Label();
		label.Text = WebPartPageResource.GetString("MobileDetailViewNotImplemented");
		Controls.Add(image);
		Controls.Add(child);
		Controls.Add(label);
	}

	/// <summary>When overridden in a derived class, renders a summary view of the Web Part on mobile devices.</summary>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected virtual void CreateControlsForSummaryView()
	{
		System.Web.UI.MobileControls.Image image = CreateWebPartIcon(WebPartIconLink.LinkToDetailView);
		image.BreakAfter = false;
		System.Web.UI.MobileControls.Label child = CreateWebPartLabel();
		Controls.Add(image);
		Controls.Add(child);
	}

	private void SetCurrentControlContainer(ControlContainerType type)
	{
		m_currentContainerType = type;
		switch (type)
		{
		case ControlContainerType.SummaryView:
			if (m_summaryViewContainer == null)
			{
				m_summaryViewContainer = new Microsoft.SharePoint.Mobile.WebControls.SPMobileControlContainer();
			}
			m_currentControlContainer = m_summaryViewContainer.Controls;
			break;
		case ControlContainerType.SummaryViewForFullBrowser:
			if (m_summaryViewContainerForFullBrowser == null)
			{
				m_summaryViewContainerForFullBrowser = new System.Web.UI.WebControls.Panel();
				m_summaryViewContainerForFullBrowser.ID = Control.ID + WebPartMobileUtility.SummaryViewIdPostFix;
			}
			m_currentControlContainer = m_summaryViewContainerForFullBrowser.Controls;
			break;
		case ControlContainerType.DetailView:
			if (m_detailViewContainer == null)
			{
				m_detailViewContainer = new Microsoft.SharePoint.Mobile.WebControls.SPMobileControlContainer();
			}
			m_currentControlContainer = m_detailViewContainer.Controls;
			break;
		case ControlContainerType.DetailViewForFullBrowser:
			if (m_detailViewContainerForFullBrowser == null)
			{
				m_detailViewContainerForFullBrowser = new System.Web.UI.WebControls.Panel();
				m_detailViewContainerForFullBrowser.ID = Control.ID + WebPartMobileUtility.DetailViewIdPostFix;
				m_detailViewContainerForFullBrowser.Style["display"] = "none";
			}
			m_currentControlContainer = m_detailViewContainerForFullBrowser.Controls;
			break;
		}
	}

	/// <summary>Gets a label containing the title of the Web Part.</summary>
	/// <returns>The title of the Web Part.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected System.Web.UI.MobileControls.Label CreateWebPartLabel()
	{
		System.Web.UI.MobileControls.Label label = new System.Web.UI.MobileControls.Label();
		label.Text = WebPartTitle;
		label.StyleReference = "MobileWebPartTitleLabelStyle";
		return label;
	}

	/// <summary>Gets an icon for the Web Part which, in some contexts, works as a link to another view of the Web Part or as an expand/collapse button.</summary>
	/// <returns>An icon that renders beside the Web Part title.</returns>
	/// <param name="linkType">A value that specifies whether the icon will be just an image or a clickable control.</param>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	protected System.Web.UI.MobileControls.Image CreateWebPartIcon(WebPartIconLink linkType)
	{
		if (MobilePage.SupportsExpandCollapse)
		{
			return CreateWebPartIconForFullBrowser(linkType);
		}
		return CreateWebPartIconForMobile(linkType);
	}

	/// <summary>Calls the base <see cref="M:System.Web.UI.Adapters.ControlAdapter.Render(System.Web.UI.HtmlTextWriter)" /> method when the control that is being adapted is on a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePage" />.</summary>
	/// <param name="writer">The object that writes the HTML of the control.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override void Render(HtmlTextWriter writer)
	{
		if (MobilePage == null && MobileWebPage == null)
		{
			base.Render(writer);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override void CreateChildControls()
	{
		if (MobilePage == null && MobileWebPage == null)
		{
			base.CreateChildControls();
		}
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	private System.Web.UI.MobileControls.Image CreateWebPartIconForFullBrowser(WebPartIconLink linkType)
	{
		System.Web.UI.MobileControls.Image image = new System.Web.UI.MobileControls.Image();
		switch (linkType)
		{
		case WebPartIconLink.LinkToSummaryView:
			if (m_currentContainerType == ControlContainerType.DetailViewForFullBrowser)
			{
				image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(DetailViewTitleIconUrl);
				image.NavigateUrl = ExpandCollapseFunctionUrl;
			}
			break;
		case WebPartIconLink.LinkToDetailView:
			if (m_currentContainerType == ControlContainerType.SummaryViewForFullBrowser)
			{
				image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(SummaryViewTitleIconUrl);
				image.NavigateUrl = ExpandCollapseFunctionUrl;
			}
			break;
		case WebPartIconLink.NoLink:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(TitleIconUrl);
			break;
		}
		return image;
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	private System.Web.UI.MobileControls.Image CreateWebPartIconForMobile(WebPartIconLink linkType)
	{
		System.Web.UI.MobileControls.Image image = new System.Web.UI.MobileControls.Image();
		switch (linkType)
		{
		case WebPartIconLink.LinkToSummaryView:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(DetailViewTitleIconUrl);
			image.NavigateUrl = SummaryViewPageUrl;
			break;
		case WebPartIconLink.LinkToDetailView:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(SummaryViewTitleIconUrl);
			image.NavigateUrl = DetailViewPageUrl;
			break;
		case WebPartIconLink.NoLink:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(TitleIconUrl);
			break;
		}
		return image;
	}

	private void CreateChildControlsForMobile()
	{
		if (WebPartContentPanel == null)
		{
			return;
		}
		bool flag = !string.IsNullOrEmpty(MobilePage.SelectedWebPartId);
		if (IsSafeControlAdapter && flag)
		{
			SetCurrentControlContainer(ControlContainerType.DetailView);
			try
			{
				CreateControlsForDetailView();
			}
			catch (Exception ex)
			{
				CreateControlsForError(ex);
			}
			if (m_detailViewContainer != null)
			{
				WebPartContentPanel.Controls.Add(m_detailViewContainer);
			}
			return;
		}
		SetCurrentControlContainer(ControlContainerType.SummaryView);
		if (!IsSafeControlAdapter)
		{
			CreateSafeControlErrorLabel();
		}
		else if (!flag)
		{
			try
			{
				CreateControlsForSummaryView();
			}
			catch (Exception ex2)
			{
				CreateControlsForError(ex2);
			}
		}
		if (m_summaryViewContainer != null)
		{
			WebPartContentPanel.Controls.Add(m_summaryViewContainer);
			WebPartContentPanel.Controls.Add(new Microsoft.SharePoint.MobileControls.SPMobileLabel
			{
				Text = string.Empty
			});
		}
	}

	private void CreateChildControlsForFullBrowser()
	{
		if (WebPartContentPanel == null)
		{
			return;
		}
		if (WebPartContentPanel.Controls.Count > 0)
		{
			WebPartContentPanel.Controls.Add(new Literal
			{
				Text = "<br />"
			});
		}
		SetCurrentControlContainer(ControlContainerType.SummaryViewForFullBrowser);
		if (!IsSafeControlAdapter)
		{
			CreateSafeControlErrorLabel();
			WebPartContentPanel.Controls.Add(m_summaryViewContainerForFullBrowser);
			return;
		}
		try
		{
			CreateControlsForSummaryView();
		}
		catch (Exception ex)
		{
			CreateControlsForError(ex);
		}
		if (m_summaryViewContainerForFullBrowser != null)
		{
			WebPartContentPanel.Controls.Add(m_summaryViewContainerForFullBrowser);
		}
		SetCurrentControlContainer(ControlContainerType.DetailViewForFullBrowser);
		try
		{
			CreateControlsForDetailView();
		}
		catch (Exception ex2)
		{
			CreateControlsForError(ex2);
		}
		if (m_detailViewContainerForFullBrowser != null)
		{
			WebPartContentPanel.Controls.Add(m_detailViewContainerForFullBrowser);
		}
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	private void CreateControlsForError(Exception ex)
	{
		if (ex == null)
		{
			throw new ArgumentNullException("ex");
		}
		Controls.Clear();
		System.Web.UI.MobileControls.Image image = CreateWebPartIcon(WebPartIconLink.NoLink);
		image.BreakAfter = false;
		Controls.Add(image);
		Controls.Add(CreateWebPartLabel());
		System.Web.UI.MobileControls.Label label = new System.Web.UI.MobileControls.Label();
		label.Text = ex.Message;
		label.ForeColor = Color.Red;
		System.Web.UI.MobileControls.Label child = label;
		Controls.Add(child);
	}

	private void CreateSafeControlErrorLabel()
	{
		if (null != GetType())
		{
			string text = GetType().ToString();
			string text2 = WebPartPageResource.GetString("UnsafeMobileRenderingAdapter", text);
			System.Web.UI.MobileControls.Label label = new System.Web.UI.MobileControls.Label();
			label.Text = text2;
			label.ForeColor = Color.Red;
			Controls.Add(label);
		}
	}

	private WebPartMobileContentPanel RetrieveWebPartPanel()
	{
		if (MobilePage.ActiveForm == null)
		{
			return null;
		}
		Control control = SPMobileUtility.FindControl(ContentPanelId, MobilePage.ActiveForm);
		return control as WebPartMobileContentPanel;
	}

	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	private System.Web.UI.MobileControls.Panel RetrieveWikiWebPartPanel()
	{
		string id = Control.ID.Replace("g_", "div_");
		Control parent = RetrieveWebPartPanel();
		Control control = SPMobileUtility.FindControl(id, parent);
		return control as System.Web.UI.MobileControls.Panel;
	}

	/// <summary>Releases all resources used by the adapter control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		Dispose(isDisposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool isDisposing)
	{
		if (!hasBeenDisposed && isDisposing)
		{
			if (m_summaryViewContainer != null)
			{
				m_summaryViewContainer.Dispose();
			}
			if (m_detailViewContainer != null)
			{
				m_detailViewContainer.Dispose();
			}
			if (m_summaryViewContainerForFullBrowser != null)
			{
				m_summaryViewContainerForFullBrowser.Dispose();
			}
			if (m_detailViewContainerForFullBrowser != null)
			{
				m_detailViewContainerForFullBrowser.Dispose();
			}
		}
		hasBeenDisposed = true;
	}

	protected virtual void CreateControlsForDetailViewAdv()
	{
		System.Web.UI.WebControls.Label child = CreateWebPartLabelAdv();
		System.Web.UI.WebControls.Label label = new System.Web.UI.WebControls.Label();
		label.Text = WebPartPageResource.GetString("MobileDetailViewNotImplemented");
		Controls.Add(child);
		Controls.Add(new Literal
		{
			Text = "<br />"
		});
		Controls.Add(label);
	}

	protected virtual void CreateControlsForSummaryViewAdv()
	{
		System.Web.UI.WebControls.Label child = CreateWebPartLabelAdv();
		Controls.Add(child);
		Controls.Add(new Literal
		{
			Text = "<br />"
		});
	}

	protected System.Web.UI.WebControls.Label CreateWebPartLabelAdv()
	{
		System.Web.UI.WebControls.Label label = new System.Web.UI.WebControls.Label();
		label.Text = WebPartTitle;
		label.CssClass = "mb-wp-title-text";
		return label;
	}

	protected System.Web.UI.WebControls.Image CreateWebPartIconAdv(WebPartIconLink linkType)
	{
		if (MobileWebPage.SupportsExpandCollapse)
		{
			return CreateWebPartIconForFullBrowserAdv(linkType);
		}
		return CreateWebPartIconForMobileAdv(linkType);
	}

	private System.Web.UI.WebControls.Image CreateWebPartIconForFullBrowserAdv(WebPartIconLink linkType)
	{
		System.Web.UI.WebControls.Image image = new System.Web.UI.WebControls.Image();
		switch (linkType)
		{
		case WebPartIconLink.LinkToSummaryView:
			if (m_currentContainerType == ControlContainerType.DetailViewForFullBrowser)
			{
				image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(DetailViewTitleIconUrl);
			}
			break;
		case WebPartIconLink.LinkToDetailView:
			if (m_currentContainerType == ControlContainerType.SummaryViewForFullBrowser)
			{
				image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(SummaryViewTitleIconUrl);
			}
			break;
		case WebPartIconLink.NoLink:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(TitleIconUrl);
			break;
		}
		return image;
	}

	private System.Web.UI.WebControls.Image CreateWebPartIconForMobileAdv(WebPartIconLink linkType)
	{
		System.Web.UI.WebControls.Image image = new System.Web.UI.WebControls.Image();
		switch (linkType)
		{
		case WebPartIconLink.LinkToSummaryView:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(DetailViewTitleIconUrl);
			break;
		case WebPartIconLink.LinkToDetailView:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(SummaryViewTitleIconUrl);
			break;
		case WebPartIconLink.NoLink:
			image.ImageUrl = SPHttpUtility.HtmlUrlAttributeEncode(TitleIconUrl);
			break;
		}
		return image;
	}

	private void CreateChildControlsForMobileAdv()
	{
		if (WebPartPagePanel == null)
		{
			return;
		}
		bool flag = !string.IsNullOrEmpty(MobileWebPage.SelectedWebPartId);
		if (IsSafeControlAdapter && flag)
		{
			SetCurrentControlContainer(ControlContainerType.DetailView);
			try
			{
				CreateControlsForDetailView();
			}
			catch (Exception ex)
			{
				CreateControlsForErrorAdv(ex);
			}
			if (m_detailViewContainer != null)
			{
				WebPartPagePanel.Controls.Add(m_detailViewContainer);
			}
			return;
		}
		SetCurrentControlContainer(ControlContainerType.SummaryView);
		if (!IsSafeControlAdapter)
		{
			CreateSafeControlErrorLabelAdv();
		}
		else if (!flag)
		{
			try
			{
				CreateControlsForSummaryViewAdv();
			}
			catch (Exception ex2)
			{
				CreateControlsForErrorAdv(ex2);
			}
		}
		if (m_summaryViewContainer != null)
		{
			WebPartPagePanel.Controls.Add(m_summaryViewContainer);
			WebPartPagePanel.Controls.Add(new Microsoft.SharePoint.Mobile.WebControls.SPMobileLabel
			{
				Text = string.Empty
			});
		}
	}

	private void CreateChildControlsForFullBrowserAdv()
	{
		if (WebPartPagePanel == null)
		{
			return;
		}
		SetCurrentControlContainer(ControlContainerType.SummaryViewForFullBrowser);
		if (!IsSafeControlAdapter)
		{
			CreateSafeControlErrorLabelAdv();
			WebPartPagePanel.Controls.Add(m_summaryViewContainerForFullBrowser);
			return;
		}
		try
		{
			CreateControlsForSummaryViewAdv();
		}
		catch (Exception ex)
		{
			CreateControlsForErrorAdv(ex);
		}
		if (m_summaryViewContainerForFullBrowser != null && string.Compare(m_summaryViewContainerForFullBrowser.Style["display"], "none", StringComparison.Ordinal) != 0)
		{
			WebPartPagePanel.Controls.Add(m_summaryViewContainerForFullBrowser);
			WebPartPagePanel.Controls.Add(new Literal
			{
				Text = "<br />"
			});
		}
		SetCurrentControlContainer(ControlContainerType.DetailViewForFullBrowser);
		try
		{
			CreateControlsForDetailViewAdv();
		}
		catch (Exception ex2)
		{
			CreateControlsForErrorAdv(ex2);
		}
		if (m_detailViewContainerForFullBrowser != null && string.Compare(m_detailViewContainerForFullBrowser.Style["display"], "none", StringComparison.Ordinal) != 0)
		{
			WebPartPagePanel.Controls.Add(m_detailViewContainerForFullBrowser);
			WebPartPagePanel.Controls.Add(new Literal
			{
				Text = "<br />"
			});
		}
	}

	private WebPartMobileWebPagePanel RetrieveWebPartPanelAdv()
	{
		if (MobileWebPage.Form == null)
		{
			return null;
		}
		Control control = SPMobileUtility.FindControl(ContentPanelId, MobileWebPage.Form);
		return control as WebPartMobileWebPagePanel;
	}

	private System.Web.UI.WebControls.Panel RetrieveWikiWebPartPanelAdv()
	{
		string id = Control.ID.Replace("g_", "div_");
		Control parent = RetrieveWebPartPanelAdv();
		Control control = SPMobileUtility.FindControl(id, parent);
		return control as System.Web.UI.WebControls.Panel;
	}

	private void CreateControlsForErrorAdv(Exception ex)
	{
		if (ex == null)
		{
			throw new ArgumentNullException("ex");
		}
		Controls.Clear();
		Controls.Add(CreateWebPartLabelAdv());
		Controls.Add(new Literal
		{
			Text = "<br />"
		});
		System.Web.UI.WebControls.Label label = new System.Web.UI.WebControls.Label();
		label.Text = ex.Message;
		label.ForeColor = Color.Red;
		System.Web.UI.WebControls.Label child = label;
		Controls.Add(child);
	}

	private void CreateSafeControlErrorLabelAdv()
	{
		if (null != GetType())
		{
			string text = GetType().ToString();
			string text2 = WebPartPageResource.GetString("UnsafeMobileRenderingAdapter", text);
			System.Web.UI.WebControls.Label label = new System.Web.UI.WebControls.Label();
			label.Text = text2;
			label.ForeColor = Color.Red;
			Controls.Add(label);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobileAdapter" /> class.</summary>
	public WebPartMobileAdapter()
	{
	}
}
