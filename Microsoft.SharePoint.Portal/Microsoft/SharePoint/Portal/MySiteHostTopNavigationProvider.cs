using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MySiteHostTopNavigationProvider : SPNavigationProvider
{
	private const string SELFPROFILE = "MySiteHostTopNavigationProvider_SelfProfile";

	private const string OWNERPROFILE = "MySiteHostTopNavigationProvider_OwnerProfile";

	private const string MYSITEURL = "MySiteHostTopNavigationProvider_MySiteUrl";

	private const string ROOTNODE = "MySiteHostTopNavigationProvider_RootNode";

	private const string HOSTWEB = "MySiteHostTopNavigationProvider_Web";

	private const string PERSONALWEB = "MySiteHostTopNavigationProvider_PersonalWeb";

	private const string PERSONALNODES = "MySiteHostTopNavigationProvider_PersonalNodes";

	private const string PERSONALNODEKEY = "MySiteHostTopNavigationProvider_PersonalNodeKey";

	private const string PERSONALIZATIONNODEKEY = "MySiteHostTopNavigationProvider_PersonalizationNodeKey";

	private const string HOSTWEBINITIALIZED = "MySiteHostTopNavigationProvider_Initialized";

	private static UserProfile SelfProfile
	{
		get
		{
			return GetContext<UserProfile>("MySiteHostTopNavigationProvider_SelfProfile");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_SelfProfile"] = value;
			}
		}
	}

	private static UserProfile OwnerProfile
	{
		get
		{
			return GetContext<UserProfile>("MySiteHostTopNavigationProvider_OwnerProfile");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_OwnerProfile"] = value;
			}
		}
	}

	private static string MySiteUrl
	{
		get
		{
			return GetContext<string>("MySiteHostTopNavigationProvider_MySiteUrl");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_MySiteUrl"] = value;
			}
		}
	}

	private static SiteMapNode Root
	{
		get
		{
			return GetContext<SiteMapNode>("MySiteHostTopNavigationProvider_RootNode");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_RootNode"] = value;
			}
		}
	}

	private static SPWeb HostWeb
	{
		get
		{
			if (HttpContext.Current.Handler is IPersonalPage personalPage)
			{
				return personalPage.HostWeb;
			}
			return GetContext<SPWeb>("MySiteHostTopNavigationProvider_Web");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_Web"] = value;
			}
		}
	}

	private static SPWeb PersonalWeb
	{
		get
		{
			if (HttpContext.Current.Handler is IPersonalPage personalPage)
			{
				return personalPage.PersonalWeb;
			}
			return GetContext<SPWeb>("MySiteHostTopNavigationProvider_PersonalWeb");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_PersonalWeb"] = value;
			}
		}
	}

	private static SPNavigationNodeCollection PersonalNodes
	{
		get
		{
			return GetContext<SPNavigationNodeCollection>("MySiteHostTopNavigationProvider_PersonalNodes");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_PersonalNodes"] = value;
			}
		}
	}

	private static string PersonalNodeKey
	{
		get
		{
			return GetContext<string>("MySiteHostTopNavigationProvider_PersonalNodeKey");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_PersonalNodeKey"] = value;
			}
		}
	}

	private static string PersonalizationNodeKey
	{
		get
		{
			return GetContext<string>("MySiteHostTopNavigationProvider_PersonalizationNodeKey");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteHostTopNavigationProvider_PersonalizationNodeKey"] = value;
			}
		}
	}

	protected override SPWeb Web
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			Initialize();
			if (HostWeb == null)
			{
				return base.Web;
			}
			return HostWeb;
		}
	}

	private static T GetContext<T>(string key)
	{
		if (HttpContext.Current == null)
		{
			return default(T);
		}
		object obj = HttpContext.Current.Items[key];
		if (obj != null)
		{
			return (T)obj;
		}
		return default(T);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override SiteMapNode GetRootNodeCore()
	{
		if (Root == null)
		{
			Root = FindSiteMapNode("sid:1002");
		}
		return Root;
	}

	private static void Initialize()
	{
		object obj = HttpContext.Current.Items["MySiteHostTopNavigationProvider_Initialized"];
		if (obj != null)
		{
			return;
		}
		MySiteUrl = null;
		HostWeb = null;
		PersonalWeb = null;
		PersonalNodes = null;
		PersonalNodeKey = Guid.NewGuid().ToString("N");
		PersonalizationNodeKey = Guid.NewGuid().ToString("N");
		SelfProfile = ProfileLoader.GetProfileLoader().GetUserProfile();
		OwnerProfile = IdentityControl.GetOwnerProfile(HttpContext.Current.Handler as Page, SPControl.GetContextWeb(HttpContext.Current));
		if (OwnerProfile != null && OwnerProfile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social))
		{
			if (!(HttpContext.Current.Handler is IPersonalPage personalPage))
			{
				SPSite personalSite = OwnerProfile.PersonalSite;
				if (personalSite != null)
				{
					PersonalWeb = personalSite.OpenWeb();
				}
				SPSite sPSite = new SPSite(OwnerProfile.UserProfileManager.MySiteHostUrl);
				if (sPSite != null)
				{
					SPSite contextSite = SPControl.GetContextSite(HttpContext.Current);
					HostWeb = ((contextSite != null && contextSite.ID == sPSite.ID) ? contextSite.RootWeb : sPSite.RootWeb);
					MySiteUrl = UrlUtility.EnsureTrailingSlash(sPSite.ServerRelativeUrl) + "default.aspx";
				}
			}
			else
			{
				MySiteUrl = UrlUtility.EnsureTrailingSlash(personalPage.HostSite.ServerRelativeUrl) + "default.aspx";
			}
			if (PersonalWeb != null && PersonalWeb.Navigation != null)
			{
				PersonalNodes = PersonalWeb.Navigation.TopNavigationBar;
			}
		}
		HttpContext.Current.Items["MySiteHostTopNavigationProvider_Initialized"] = true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNodeCollection GetChildNodes(SiteMapNode parent)
	{
		if (parent == null)
		{
			return null;
		}
		if (HostWeb == null || OwnerProfile == null || MySiteUrl == null)
		{
			return base.GetChildNodes(parent);
		}
		SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection();
		if (parent.Key == GetRootNodeCore().Key)
		{
			AddPersonalizationSiteNodes(parent, siteMapNodeCollection);
		}
		else if (parent.Key.StartsWith(PersonalNodeKey, StringComparison.OrdinalIgnoreCase))
		{
			if (PersonalNodes != null)
			{
				foreach (SPNavigationNode personalNode in PersonalNodes)
				{
					if (!parent.Key.EndsWith(personalNode.Id.ToString(CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase))
					{
						continue;
					}
					foreach (SPNavigationNode child in personalNode.Children)
					{
						SiteMapNode value = CreatePersonaSiteNode(child);
						siteMapNodeCollection.Add(value);
					}
					break;
				}
			}
		}
		else if (!parent.Key.StartsWith(PersonalizationNodeKey, StringComparison.OrdinalIgnoreCase))
		{
			return base.GetChildNodes(parent);
		}
		return siteMapNodeCollection;
	}

	private void AddPersonalizationSiteNodes(SiteMapNode parent, SiteMapNodeCollection children)
	{
		foreach (SiteMapNode childNode in base.GetChildNodes(parent))
		{
			if (childNode.Url.IndexOf(MySiteUrl, StringComparison.OrdinalIgnoreCase) >= 0)
			{
				AddUserInfoToChildNode(childNode);
				children.Add(childNode);
			}
			else
			{
				children.Add(childNode);
			}
		}
		if (!SPUtility.IsCompatibilityLevel15Up && SPServiceContext.Current != null && UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			try
			{
				PersonalizationLinksSyncedListLoader personalizationLinksSyncedListLoader = PersonalizationLinksSyncedListLoader.Get(SPServiceContext.Current);
				foreach (ServerLink targetedItem in personalizationLinksSyncedListLoader.GetTargetedItems())
				{
					SiteMapNode value = CreatePersonalizationSiteNode(targetedItem);
					children.Add(value);
				}
			}
			catch (UserProfileException ex)
			{
				ULS.SendTraceTag(1648398u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Failed to get personalization site links for MySiteUnifiedTopNavigation: {0}", ex);
			}
		}
		if (PersonalNodes == null)
		{
			return;
		}
		foreach (SPNavigationNode personalNode in PersonalNodes)
		{
			SiteMapNode value2 = CreatePersonaSiteNode(personalNode);
			children.Add(value2);
		}
	}

	internal static void AddUserInfoToChildNode(SiteMapNode node)
	{
		bool readOnly = node.ReadOnly;
		node.ReadOnly = false;
		if (!OwnerProfile.IsSelf)
		{
			node.Title = (string)OwnerProfile["PreferredName"].Value;
			node.Url = UrlUtility.SafeAppendQueryStringParameter(UserProfileGlobal.GetMySitePortalUrl(OwnerProfile, "Person.aspx", layouts: false), "AccountName", (string)OwnerProfile["AccountName"].Value);
		}
		else
		{
			node.Title = (string)SelfProfile["PreferredName"].Value;
		}
		node.ReadOnly = readOnly;
	}

	internal SiteMapNode CreatePersonalizationSiteNode(ServerLink link)
	{
		return CreateSiteMapNode(PersonalizationNodeKey + "-" + link.Url, link.Url, link.Title);
	}

	internal SiteMapNode CreatePersonaSiteNode(SPNavigationNode node)
	{
		return CreateSiteMapNode(PersonalNodeKey + "-" + node.Id.ToString(CultureInfo.InvariantCulture), node.Url, node.Title);
	}

	internal SiteMapNode CreateSiteMapNode(string key, string url, string title)
	{
		string serializedUrl = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(url);
		serializedUrl = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(serializedUrl, ServerApplication.CurrentUrlZone);
		return new SiteMapNode(this, key, serializedUrl, title, title);
	}
}
