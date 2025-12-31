using System;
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
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MySiteMapProvider : SPNavigationProvider
{
	private const string PINNEDSTATE = "PinnedState";

	private const string PINNED = "Pinned";

	private const string UNPINNED = "Unpinned";

	private const string CURRENTNODE = "MySiteMapProvider_CurrentNode";

	private const string ROOTNODE = "MySiteMapProvider_RootNode";

	private static SiteMapNode Current
	{
		get
		{
			return (SiteMapNode)_GetContextValue("MySiteMapProvider_CurrentNode");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteMapProvider_CurrentNode"] = value;
			}
		}
	}

	private static SiteMapNode Root
	{
		get
		{
			return (SiteMapNode)_GetContextValue("MySiteMapProvider_RootNode");
		}
		set
		{
			if (HttpContext.Current != null)
			{
				HttpContext.Current.Items["MySiteMapProvider_RootNode"] = value;
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override SiteMapNode CurrentNode
	{
		get
		{
			if (Current == null)
			{
				GetRootNodeCore();
			}
			return Current;
		}
	}

	private static object _GetContextValue(string key)
	{
		if (HttpContext.Current == null)
		{
			return null;
		}
		return HttpContext.Current.Items[key];
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MySiteMapProvider()
	{
		ULS.SendTraceTag(913388650u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Constructing MySiteMapProvider");
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="node"></param>
	public override SiteMapNodeCollection GetChildNodes(SiteMapNode node)
	{
		using (new SPMonitoredScope("MySiteMapProvider.GetChildNodes"))
		{
			if (node == null)
			{
				return null;
			}
			ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
			UserProfile userProfile = profileLoader.GetUserProfile();
			if (node.Key == GetRootNodeCore().Key)
			{
				return PopulateChildNodes(userProfile, node);
			}
			SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection();
			try
			{
				if (userProfile.PersonalizationLinks.DefaultPolicy.PrivacyPolicy == PrivacyPolicy.Disabled)
				{
					return siteMapNodeCollection;
				}
				string text = node["PinnedState"];
				if (text != null)
				{
					if (text.Equals("Pinned", StringComparison.Ordinal))
					{
						string url = "javascript:" + MySiteDataSource.GetUnpinCallback(node.Url);
						string text2 = StringResourceManager.GetString(LocStringId.MySiteNav_Unpin);
						SiteMapNode siteMapNode = new SiteMapNode(this, "UNPIN_" + node.Key, url, text2, "MySite-" + text2);
						siteMapNode["AllowScriptUrl"] = true.ToString();
						siteMapNodeCollection.Add(siteMapNode);
					}
					else if (text.Equals("Unpinned", StringComparison.Ordinal))
					{
						string url2 = "javascript:" + MySiteDataSource.GetPinCallback();
						string text3 = StringResourceManager.GetString(LocStringId.MySiteNav_Pin);
						SiteMapNode siteMapNode2 = new SiteMapNode(this, "PIN_" + node.Key, url2, text3, "MySite-" + text3);
						siteMapNode2["AllowScriptUrl"] = true.ToString();
						siteMapNodeCollection.Add(siteMapNode2);
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1701131577u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteMapProvider: Exception while creating pinning links: {0}.", ex);
			}
			return siteMapNodeCollection;
		}
	}

	protected override SiteMapNode GetRootNodeCore()
	{
		if (Root == null)
		{
			Root = FindSiteMapNode("sid:1002");
		}
		return Root;
	}

	private SiteMapNodeCollection PopulateChildNodes(UserProfile profile, SiteMapNode parent)
	{
		Current = null;
		SiteMapNodeCollection siteMapNodeCollection = null;
		SiteMapNode siteMapNode = null;
		if (Web.WebTemplate.Equals("SPSMSITEHOST", StringComparison.OrdinalIgnoreCase) || Web.WebTemplate.Equals("SPSMSITE", StringComparison.OrdinalIgnoreCase))
		{
			siteMapNodeCollection = base.GetChildNodes(parent);
			SiteMapNode siteMapNode2 = null;
			foreach (SiteMapNode item in siteMapNodeCollection)
			{
				if (item.Url.IndexOf("Person.aspx", StringComparison.OrdinalIgnoreCase) > 0)
				{
					siteMapNode = item;
				}
				else if (item.Url.IndexOf("MySite.aspx", StringComparison.OrdinalIgnoreCase) > 0 && !profile.CanCreatePersonalSite)
				{
					siteMapNode2 = item;
				}
			}
			if (siteMapNode2 != null)
			{
				siteMapNodeCollection.Remove(siteMapNode2);
			}
		}
		else if (profile != null)
		{
			siteMapNodeCollection = new SiteMapNodeCollection();
			string value = UrlUtility.EnsureNoTrailingSlash(UserProfileGlobal.GetBaseMySiteUrl(profile).ToUpperInvariant());
			using SPSite sPSite = new SPSite(profile.UserProfileManager.MySiteHostUrl);
			using SPWeb sPWeb = sPSite.RootWeb;
			Uri contextUri = SPAlternateUrl.ContextUri;
			foreach (SPNavigationNode item2 in sPWeb.Navigation.TopNavigationBar)
			{
				string serializedUrl = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(item2.Url);
				serializedUrl = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(serializedUrl, ServerApplication.CurrentUrlZone);
				SiteMapNode siteMapNode4 = new SiteMapNode(this, serializedUrl, serializedUrl, item2.Title, item2.Title);
				siteMapNodeCollection.Add(siteMapNode4);
				if (serializedUrl.IndexOf("MySite.aspx", StringComparison.OrdinalIgnoreCase) > 0 && contextUri.AbsoluteUri.StartsWith(value, StringComparison.OrdinalIgnoreCase))
				{
					Current = siteMapNode4;
				}
			}
		}
		Page page = HttpContext.Current.Handler as Page;
		if (IsProfileUrl(SPAlternateUrl.ContextUri.AbsoluteUri))
		{
			UserProfile pageProfile = ProfilePropertyLoader.GetPageProfile(page);
			if (pageProfile != null && !pageProfile.IsSelf)
			{
				string text = StringResourceManager.GetString(LocStringId.MultPages_Profile_Label) + StringResourceManager.GetString(LocStringId.MultiPage_NavSeparatorText) + (string)pageProfile["PreferredName"].Value;
				string absoluteUri = pageProfile.PublicUrl.AbsoluteUri;
				SiteMapNode siteMapNode5 = new SiteMapNode(this, absoluteUri, absoluteUri, text, text);
				siteMapNodeCollection.Add(siteMapNode5);
				Current = siteMapNode5;
			}
			else if (siteMapNode != null)
			{
				Current = siteMapNode;
			}
		}
		if (SPAlternateUrl.ContextUri.AbsolutePath.IndexOf("tagprofile.aspx", StringComparison.OrdinalIgnoreCase) > 0)
		{
			string text2;
			string url;
			try
			{
				Guid guid = new Guid(page.Request[SocialTagUtility.TermIDQueryString]);
				Term term = SocialTagUtility.GetTerm(guid);
				text2 = term.Name;
				url = SocialUIHelper.CreateTagProfileUrl(SPAlternateUrl.ContextUri.AbsolutePath, guid);
			}
			catch (ArgumentNullException)
			{
				text2 = string.Empty;
				url = string.Empty;
			}
			catch (FormatException)
			{
				text2 = string.Empty;
				url = string.Empty;
			}
			string text3 = StringResourceManager.GetString(LocStringId.TagProfilePage_Title) + StringResourceManager.GetString(LocStringId.MultiPage_NavSeparatorText) + text2;
			string absolutePath = SPAlternateUrl.ContextUri.AbsolutePath;
			SiteMapNode siteMapNode6 = new SiteMapNode(this, absolutePath, url, text3, text3);
			siteMapNodeCollection.Add(siteMapNode6);
			Current = siteMapNode6;
		}
		if (SPServiceContext.Current != null && UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			try
			{
				PersonalizationLinksSyncedListLoader personalizationLinksSyncedListLoader = PersonalizationLinksSyncedListLoader.Get(SPServiceContext.Current);
				foreach (ServerLink targetedItem in personalizationLinksSyncedListLoader.GetTargetedItems())
				{
					SiteMapNode siteMapNode7 = new SiteMapNode(this, targetedItem.Url, targetedItem.Url, targetedItem.Title, targetedItem.Title);
					siteMapNodeCollection.Add(siteMapNode7);
					if (IsUrlInCurrentWeb(siteMapNode7.Url))
					{
						Current = siteMapNode7;
					}
				}
				Privacy effectivePrivacy = AsSeenBy.GetEffectivePrivacy(page);
				PersonalizationLink[] items = profile.PersonalizationLinks.GetItems(effectivePrivacy);
				foreach (PersonalizationLink personalizationLink in items)
				{
					SiteMapNode siteMapNode8 = new SiteMapNode(this, personalizationLink.Url, personalizationLink.Url, personalizationLink.Title, personalizationLink.Title);
					siteMapNodeCollection.Add(siteMapNode8);
					siteMapNode8["PinnedState"] = "Pinned";
					if (IsUrlInCurrentWeb(siteMapNode8.Url))
					{
						Current = siteMapNode8;
					}
				}
			}
			catch (UserProfileException ex3)
			{
				ULS.SendTraceTag(1701131617u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Failed to get personalization links: {0}", ex3);
			}
		}
		if (Current == null && Web.WebTemplate.Equals("SPSMSITE", StringComparison.OrdinalIgnoreCase))
		{
			SPWeb web = SPContext.Current.Web;
			SiteMapNode siteMapNode9 = new SiteMapNode(this, web.Url, web.Url, web.Title, web.Title);
			siteMapNodeCollection.Add(siteMapNode9);
			siteMapNode9["PinnedState"] = "Unpinned";
			Current = siteMapNode9;
		}
		return siteMapNodeCollection;
	}

	private static bool IsProfileUrl(string url)
	{
		string[] array = new string[7] { "Person.aspx", "OrganizationView.aspx", "personcontent.aspx", "thoughts.aspx", "MyContactLinks.aspx", "MyMemberships.aspx", "MyPeople.aspx" };
		string[] array2 = array;
		foreach (string value in array2)
		{
			if (url.IndexOf(value, StringComparison.OrdinalIgnoreCase) > 0)
			{
				return true;
			}
		}
		return false;
	}

	private static bool IsUrlInCurrentWeb(string compareUrl)
	{
		string url = SPContext.Current.Web.Url;
		if (compareUrl.ToUpperInvariant().Contains(url.ToUpperInvariant()))
		{
			return true;
		}
		string text = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(url);
		string text2 = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(compareUrl);
		return text2.ToUpperInvariant().Contains(text.ToUpperInvariant());
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="node"></param>
	public override SiteMapNode GetParentNode(SiteMapNode node)
	{
		return GetRootNodeCore();
	}
}
