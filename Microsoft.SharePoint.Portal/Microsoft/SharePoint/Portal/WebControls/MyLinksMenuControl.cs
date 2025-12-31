using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MyLinksMenuControl : ToolBarMenuButton, IPreRenderOverride, IDesignTimeHtmlProvider
{
	private bool? m_isV4Mode = null;

	private SocialItemType m_availableSocialItem;

	private bool IsV4Mode
	{
		get
		{
			if (!m_isV4Mode.HasValue)
			{
				m_isV4Mode = SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.UIVersion >= 4;
			}
			return m_isV4Mode.Value;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		SetControl();
		ScriptLink.RegisterOnDemand(Page, "SP.UI.SocialRibbon.js", localizable: false);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void OnPreRenderOverride(EventArgs arguments)
	{
		OnPreRender(arguments);
	}

	public void SetControl()
	{
		if (Page.IsCallback)
		{
			return;
		}
		try
		{
			if (SPServiceContext.Current == null || !UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
			{
				Visible = false;
				return;
			}
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
			if (!proxy.CheckUserAccess(SPServiceContext.Current, UserProfileApplicationUserRights.UsePersonalFeatures))
			{
				Visible = false;
				return;
			}
			base.MenuControl.MenuFormat = MenuFormat.ArrowAlwaysVisible;
			base.MenuTemplateControl.LargeIconMode = true;
		}
		catch (UserProfileException ex)
		{
			ULS.SendTraceTag(1668101941u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Failed to check user access from user profile application: {0}", ex);
			Visible = false;
			return;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(930642544u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MyLinksMenuControl: Error initializing data: {0}.", ex2);
			Visible = false;
			return;
		}
		base.MenuControl.Text = StringResourceManager.GetString(LocStringId.MyLinks_MembershipsMenu_Text);
		base.MenuControl.HoverCellActiveCssClass = "ms-SpLinkButtonActive ms-welcomeMenu s4-mySiteMenu";
		base.MenuControl.HoverCellInActiveCssClass = "ms-SpLinkButtonInActive ms-welcomeMenu s4-mySiteMenu";
		if (IsV4Mode)
		{
			base.MenuControl.MenuFormat = MenuFormat.ArrowAlwaysVisibleWithAlternateHover;
			base.MenuControl.UseDivForMenu = false;
			base.MenuControl.ArrowImageUrl = "/_layouts/15/images/mossfgimg.png?rev=40";
			base.MenuControl.ArrowImageWidth = 5;
			base.MenuControl.ArrowImageHeight = 3;
			base.MenuControl.ArrowImageOffsetX = 0;
			base.MenuControl.ArrowImageOffsetY = 372;
			base.MenuControl.HoverArrowImageUrl = "/_layouts/15/images/mossfgimg.png?rev=40";
			base.MenuControl.HoverArrowImageWidth = 5;
			base.MenuControl.HoverArrowImageHeight = 3;
			base.MenuControl.HoverArrowImageOffsetX = 0;
			base.MenuControl.HoverArrowImageOffsetY = 375;
		}
	}

	public override string GetDesignTimeHtml()
	{
		SetControl();
		EnsureChildControls();
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		Render(htmlTextWriter);
		htmlTextWriter.Close();
		return stringWriter.ToString();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		using (new SPMonitoredScope("MyLinksMenuControl.CreateChildControls"))
		{
			try
			{
				base.CreateChildControls();
				if (!MyLinksUserControlHelpers.VisibleMySiteLink())
				{
					Visible = false;
					return;
				}
				ControlCollection controls = base.MenuTemplateControl.Controls;
				AddMySiteLinkToMenu(controls);
				controls.Add(new MenuSeparatorTemplate());
				m_availableSocialItem = SocialDataGlobal.GetAvailableSocialItemType(Context);
				Uri thoughtsUrl = SocialDataGlobal.GetThoughtsUrl(Context);
				if (m_availableSocialItem != SocialItemType.None && null != thoughtsUrl)
				{
					MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
					menuItemTemplate.Text = StringResourceManager.GetString(LocStringId.MyLinks_SocialTagsNoteMenu_Text);
					menuItemTemplate.Description = StringResourceManager.GetString(LocStringId.MyLinks_SocialTagsNoteMenu_Description);
					menuItemTemplate.ClientOnClickNavigateUrl = thoughtsUrl.AbsoluteUri;
					controls.Add(menuItemTemplate);
				}
				if (m_availableSocialItem != SocialItemType.None)
				{
					MenuItemTemplate menuItemTemplate2 = new MenuItemTemplate();
					menuItemTemplate2.Text = StringResourceManager.GetString(LocStringId.MyLinks_SocialActivity_Text);
					menuItemTemplate2.Description = StringResourceManager.GetString(LocStringId.MyLinks_SocialActivity_Description);
					Uri pageUri = SocialItemUrlNormalizer.GetPageUri(Context);
					SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
					if (contextWeb != null && contextWeb.UIVersion < 4)
					{
						string v4BookmarkletUrl = SocialUIHelper.GetV4BookmarkletUrl();
						menuItemTemplate2.ClientOnClickNavigateUrl = "javascript:var%20d=document,l=d.location,e=encodeURIComponent,n=(typeof(GetPageNormalizedUrl)=='function'?GetPageNormalizedUrl():l.href),u='" + SPHttpUtility.EcmaScriptStringLiteralEncode(v4BookmarkletUrl) + "?DisplayUrl='+e(l.href)+'&Url='+e(n)+'&Title='+e(d.title);OpenSocialDialog=function(){if(!window.open(u,null,'toolbar=0,status=0,resizable=0,scrollbars=1,width=650,height=400'))l.href=u};OpenSocialDialog();void(0)";
					}
					else
					{
						menuItemTemplate2.ClientOnClickScript = BuildOpenTRCScript(pageUri, 0.ToString(CultureInfo.InvariantCulture));
					}
					controls.Add(menuItemTemplate2);
				}
				if (thoughtsUrl != null)
				{
					MenuItemTemplate menuItemTemplate3 = new MenuItemTemplate();
					menuItemTemplate3.Text = StringResourceManager.GetString(LocStringId.MyLinks_Bookmark_Text);
					menuItemTemplate3.Description = StringResourceManager.GetString(LocStringId.MyLinks_Bookmark_Description);
					menuItemTemplate3.ClientOnClickNavigateUrl = thoughtsUrl.AbsoluteUri;
					controls.Add(menuItemTemplate3);
				}
				controls.Add(new MenuSeparatorTemplate());
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1718903607u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MyLinksMenuControl: Error creating child controls: {0}.", ex);
				Visible = false;
			}
		}
	}

	private string BuildOpenTRCScript(Uri uri, string mode)
	{
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(uri.AbsoluteUri);
		string function = "function(){OpenTRC('" + text + "', document.title, " + mode + ");}";
		string scriptFile = "SocialData.js";
		string type = "OpenTRC";
		string result = SocialScriptSafeFunctionRunnerRegister.BuildClientFunctionScript(function, scriptFile, type);
		SocialScriptSafeFunctionRunnerRegister.RegisterSafeFunctionRunner(Page);
		return result;
	}

	protected override void Render(HtmlTextWriter writer)
	{
		try
		{
			base.Render(writer);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930642545u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Exception occurred while rendering MyLinksMenuControl: {0}.", ex);
		}
	}

	private bool AddMySiteLinkToMenu(ControlCollection menuItems)
	{
		if (!MyLinksUserControlHelpers.VisibleMySiteLink())
		{
			return false;
		}
		string text = null;
		string text2 = null;
		string text3 = null;
		if (Page is IPersonalPage personalPage && HttpContext.Current.Request.FilePath.EndsWith("/default.aspx", StringComparison.OrdinalIgnoreCase))
		{
			text = (string)personalPage.MyProfile["SPS-OWAUrl"].Value;
		}
		if (string.IsNullOrEmpty(text))
		{
			text2 = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(StringResourceManager.GetString(LocStringId.MultPages_MySite_Label));
			text3 = PersonalSpaceGlobal.EnsureTrailingSlash(new UserProfileManager().MySiteHostUrl) + "default.aspx";
		}
		else
		{
			text2 = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(StringResourceManager.GetString(LocStringId.OWA_MyOWA_LinkText));
			text3 = text;
		}
		MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
		menuItemTemplate.Text = text2;
		menuItemTemplate.ClientOnClickNavigateUrl = text3;
		menuItemTemplate.Description = StringResourceManager.GetString(LocStringId.MultPages_MySite_Description);
		menuItems.Add(menuItemTemplate);
		return true;
	}

	internal static bool AddMembershipsToMenu(ICollection<Control> menuItems, MembershipManager memberships)
	{
		bool flag = false;
		string imageUrl = "/_layouts/images/myshrpts.gif";
		try
		{
			Membership[] items = memberships.GetItems();
			if (items.Length > 0)
			{
				SubMenuTemplate subMenuTemplate = null;
				Membership[] array = items;
				foreach (Membership membership in array)
				{
					if (membership.MembershipGroup.Source == MembershipSource.SharePointSite)
					{
						if (!flag)
						{
							subMenuTemplate = new SubMenuTemplate();
							subMenuTemplate.ImageUrl = imageUrl;
							subMenuTemplate.Text = StringResourceManager.GetString(LocStringId.MyLinks_MembershipsMenu_Text);
							subMenuTemplate.Description = StringResourceManager.GetString(LocStringId.MyLinks_MembershipsMenu_Description);
							menuItems.Add(subMenuTemplate);
							flag = true;
						}
						MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
						menuItemTemplate.Text = membership.MembershipGroup.DisplayName;
						menuItemTemplate.ClientOnClickNavigateUrl = membership.MembershipGroup.Url;
						subMenuTemplate.Controls.Add(menuItemTemplate);
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929593959u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error adding memberships to menu, ignoring: {0}.", ex);
		}
		return flag;
	}
}
