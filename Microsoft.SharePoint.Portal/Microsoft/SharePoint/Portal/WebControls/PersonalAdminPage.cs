using System;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class PersonalAdminPage : LayoutsPageBase, IPersonalPage
{
	private PersonalPageCommon m_objCommon;

	public bool IsPersonal => m_objCommon.IsPersonal;

	public SPSite PersonalSite => m_objCommon.PersonalSite;

	public SPWeb PersonalWeb => m_objCommon.PersonalWeb;

	public UserProfile Profile => m_objCommon.Profile;

	public UserProfile MyProfile => m_objCommon.MyProfile;

	public bool IsProfileError => m_objCommon.IsProfileError;

	public string PersonalSiteUrl => m_objCommon.PersonalSiteUrl;

	public string PersonalSiteLayoutsUrl => m_objCommon.PersonalSiteLayoutsUrl;

	public ProfilePropertyLoader ProfilePropertyLoader => m_objCommon.ProfilePropertyLoader;

	public SPSite HostSite => m_objCommon.HostSite;

	public SPWeb HostWeb => m_objCommon.HostWeb;

	public PersonalAdminPage()
	{
		m_objCommon = new PersonalPageCommon();
	}

	protected override void OnInit(EventArgs e)
	{
		m_objCommon.OnInit(this);
		if (MyProfile != null && SPContext.Current.Web.WebTemplate.Equals("SPSPERS", StringComparison.OrdinalIgnoreCase))
		{
			string text = PersonalSpaceGlobal.EnsureTrailingSlash(SPContext.Current.Site.ServerRelativeUrl);
			string text2 = (string)MyProfile["PersonalSpace"].Value;
			if (text2 == null || text.IndexOf(text2, StringComparison.OrdinalIgnoreCase) < 0)
			{
				ULS.SendTraceTag(2474891u, ULSCat.msoulscat_personalpages_cs, ULSTraceLevel.High, "UnauthorizedAccessException occurred in PersonalAdminPage.OnInit ({0})", SPAlternateUrl.ContextUri.PathAndQuery);
				SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
			}
		}
		base.OnInit(e);
		ContentPlaceHolder contentPlaceHolder = (ContentPlaceHolder)base.Master.FindControl("PlaceHolderLeftNavBar");
		if (contentPlaceHolder != null)
		{
			SPLinkButton sPLinkButton = (SPLinkButton)contentPlaceHolder.FindControl("idNavLinkViewAll");
			if (sPLinkButton != null && PersonalWeb != null)
			{
				sPLinkButton.NavigateUrl = PersonalWeb.Url + "/_layouts/viewlsts.aspx";
			}
			SPLinkButton sPLinkButton2 = (SPLinkButton)contentPlaceHolder.FindControl("idNavLinkRecycleBin");
			if (sPLinkButton2 != null && PersonalWeb != null)
			{
				sPLinkButton2.NavigateUrl = PersonalWeb.Url + "/_layouts/recyclebin.aspx";
			}
			SPLinkButton sPLinkButton3 = (SPLinkButton)contentPlaceHolder.FindControl("idNavLinkSiteHierarchy");
			if (sPLinkButton3 != null && PersonalWeb != null)
			{
				sPLinkButton3.NavigateUrl = PersonalWeb.Url + "/_layouts/viewlsts.aspx";
			}
			SPHierarchyDataSourceControl sPHierarchyDataSourceControl = (SPHierarchyDataSourceControl)contentPlaceHolder.FindControl("TreeViewDataSource");
			if (sPHierarchyDataSourceControl != null && PersonalWeb != null)
			{
				sPHierarchyDataSourceControl.Web = PersonalWeb;
				sPHierarchyDataSourceControl.RootWebId = PersonalWeb.ID.ToString();
				sPHierarchyDataSourceControl.RootContextObject = null;
			}
			SiteMapDataSource siteMapDataSource = (SiteMapDataSource)contentPlaceHolder.FindControl("QuickLaunchSiteMap");
			if (siteMapDataSource != null && PersonalWeb != null)
			{
				siteMapDataSource.ShowStartingNode = false;
			}
			if (sPLinkButton != null && PersonalWeb == null)
			{
				sPLinkButton.Visible = false;
			}
		}
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		m_objCommon.Dispose();
	}

	protected override void OnUnload(EventArgs e)
	{
		base.OnUnload(e);
		m_objCommon.Dispose();
	}
}
