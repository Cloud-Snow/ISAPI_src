using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Navigation;

/// <summary>Provides the <see cref="T:System.Web.SiteMapNode" /> objects that constitute the global content breadcrumb, which represents objects in the site hierarchy above the current site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSiteMapProvider : SiteMapProvider
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Navigation.SPSiteMapProvider" /> class.</summary>
	public SPSiteMapProvider()
	{
	}

	/// <summary>Initializes the <see cref="T:Microsoft.SharePoint.Navigation.SPSiteMapProvider" /> implementation and provides resources that are needed to load site-map data from persistent storage.</summary>
	/// <param name="name">The name of the site-map provider to initialize.</param>
	/// <param name="attributes">A <see cref="T:System.Collections.Specialized.NameValueCollection" /> object that contains attributes to help initialize the provider. These attributes are read from the site-map provider configuration in the Web.config file.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Initialize(string name, NameValueCollection attributes)
	{
		base.Initialize(name, attributes);
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object that represents the Web page at the specified URL, which is typically the URL of the site's root folder.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object that represents the page identified by the <paramref name="rawUrl" /> parameter; otherwise, a null reference.</returns>
	/// <param name="rawUrl">A URL that identifies the Web page for which to retrieve a <see cref="T:System.Web.SiteMapNode" /> object.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNode(string rawUrl)
	{
		SiteMapNode result = null;
		if (rawUrl == null)
		{
			throw new ArgumentNullException();
		}
		SPWeb currentContextWeb = GetCurrentContextWeb();
		if (currentContextWeb != null)
		{
			result = ((!(currentContextWeb.Url == rawUrl)) ? currentContextWeb.GetWebAncestorByUrl(this, rawUrl) : SPContentMapProvider.CreateWebNode(this, currentContextWeb, SPSiteMapNodeType.WebAncestor));
		}
		return result;
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object that represents the currently requested Web page by using the specified <see cref="T:System.Web.HttpContext" /> object.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object.</returns>
	/// <param name="context">
	///   <see cref="T:System.Web.HttpContext" /> object used to specify the requested Web page.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNode(HttpContext context)
	{
		SiteMapNode result = null;
		if (context == null)
		{
			throw new ArgumentNullException();
		}
		SPWeb contextWeb = SPControl.GetContextWeb(context);
		if (contextWeb != null)
		{
			result = contextWeb.GetFirstUniqueNavWebNode(this);
		}
		return result;
	}

	/// <summary>Returns a <see cref="T:System.Web.SiteMapNode" /> object based on a specified key.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> instance that represents the Web page identified by <paramref name="key" />.</returns>
	/// <param name="key">A lookup key that is used to create a <see cref="T:System.Web.SiteMapNode" /> instance.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNodeFromKey(string key)
	{
		SiteMapNode result = null;
		if (key == null)
		{
			throw new ArgumentNullException();
		}
		SPWeb currentContextWeb = GetCurrentContextWeb();
		if (currentContextWeb != null)
		{
			result = ((!(key == currentContextWeb.ID.ToString())) ? currentContextWeb.GetWebAncestorById(this, key) : SPContentMapProvider.CreateWebNode(this, currentContextWeb, SPSiteMapNodeType.WebAncestor));
		}
		return result;
	}

	/// <summary>Retrieves the parent node of a specified <see cref="T:System.Web.SiteMapNode" /> object.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> instance that represents the parent of node; otherwise returns a null reference if the object has no parent or if security trimming is enabled and the parent node is not accessible to the current user.</returns>
	/// <param name="node">The <see cref="T:System.Web.SiteMapNode" /> instance for which to retrieve the parent node.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode GetParentNode(SiteMapNode node)
	{
		SiteMapNode siteMapNode = null;
		SPWeb sPWeb = null;
		if (node == null)
		{
			throw new ArgumentNullException();
		}
		sPWeb = GetCurrentContextWeb();
		if (sPWeb == null)
		{
			return null;
		}
		bool bInContextWeb = true;
		siteMapNode = sPWeb.GetWebAncestorParent(this, node, ref bInContextWeb);
		if (siteMapNode == null && !bInContextWeb)
		{
			SPWeb sPWeb2 = OpenWebById(sPWeb, node.Key);
			if (sPWeb2 != null)
			{
				if (sPWeb2.ParentWeb != null)
				{
					siteMapNode = SPContentMapProvider.CreateWebNode(this, sPWeb2.ParentWeb, SPSiteMapNodeType.WebAncestor);
				}
				sPWeb2.Close();
			}
		}
		return siteMapNode;
	}

	/// <summary>Retrieves the child nodes of a specified <see cref="T:System.Web.SiteMapNode" /> as a site-map node collection (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" />).</summary>
	/// <returns>Returns a read-only <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> that contains the child nodes of the specified <see cref="T:System.Web.SiteMapNode" /> object; otherwise returns a null reference, or an empty collection if no child nodes exist.</returns>
	/// <param name="node">The <see cref="T:System.Web.SiteMapNode" /> instance for which to retrieve all child nodes.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNodeCollection GetChildNodes(SiteMapNode node)
	{
		if (node == null)
		{
			throw new ArgumentNullException();
		}
		SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection();
		SPWeb currentContextWeb = GetCurrentContextWeb();
		if (currentContextWeb != null)
		{
			SPWeb sPWeb = null;
			SPWebCollection sPWebCollection = null;
			if (node.Key == currentContextWeb.ID.ToString())
			{
				sPWebCollection = currentContextWeb.GetSubwebsForCurrentUser();
			}
			else
			{
				sPWeb = OpenWebById(currentContextWeb, node.Key);
				if (sPWeb != null)
				{
					sPWebCollection = sPWeb.GetSubwebsForCurrentUser();
				}
			}
			foreach (SPWeb item in sPWebCollection)
			{
				SiteMapNode value = SPContentMapProvider.CreateWebNode(this, item, SPSiteMapNodeType.WebAncestor);
				siteMapNodeCollection.Add(value);
			}
			sPWeb?.Close();
		}
		return siteMapNodeCollection;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override SiteMapNode GetRootNodeCore()
	{
		SiteMapNode result = null;
		SPWeb currentContextWeb = GetCurrentContextWeb();
		if (currentContextWeb != null)
		{
			result = ((!currentContextWeb.IsRootWeb) ? SPContentMapProvider.CreateWebNode(this, currentContextWeb.Site.RootWeb, SPSiteMapNodeType.WebAncestor) : SPContentMapProvider.CreateWebNode(this, currentContextWeb, SPSiteMapNodeType.WebAncestor));
		}
		return result;
	}

	private static SPWeb GetCurrentContextWeb()
	{
		return SPControl.GetContextWeb(HttpContext.Current);
	}

	private static SPWeb OpenWebById(SPWeb webContext, string strId)
	{
		return webContext.Site.OpenWeb(new Guid(strId));
	}
}
