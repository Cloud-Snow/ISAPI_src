using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Provides PortalSiteMapNode objects that represent a merging of the Microsoft SharePoint Foundation 2010<see cref="T:Microsoft.SharePoint.SPNavigation" /> store and dynamic site structure, including sites and pages. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalSiteMapProvider : SiteMapProvider, IEditableSiteMapProvider
{
	/// <summary>Types that specify the site map provider's inclusion behavior for Web sites and Web pages.</summary>
	public enum IncludeOption
	{
		/// <summary>Always include a particular type.</summary>
		Always,
		/// <summary>Include or exclude a type on a per-Web site basis.</summary>
		PerWeb,
		/// <summary>Always exclude a particular type.</summary>
		Never
	}

	private const int DefaultDynamicChildLimitO12 = 50;

	private const string PermissionCacheKey = "PermissionCache";

	private PortalNavigationType navigationType = PortalNavigationType.Current;

	/// <summary>Specifies the field that contains a read-only empty <see cref="T:Microsoft.SharePoint.Publishing.SiteMapNodeCollection" /> object.</summary>
	public static readonly SiteMapNodeCollection EmptyCollection = new SiteMapNodeCollection();

	private static PortalSiteMapProvider webSiteMapProvider;

	private IncludeOption includeSubSites = IncludeOption.PerWeb;

	private IncludeOption includePages = IncludeOption.PerWeb;

	private bool includeHeadings = true;

	private bool flattenHeadings;

	private bool includeAuthoredLinks = true;

	private int? dynamicChildLimit;

	private bool enableAudienceTargeting = true;

	private bool? requireUniqueKeys;

	private bool encodeOutput;

	private int version;

	/// <summary>Specifies the field that contains a <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the current site.</summary>
	protected SPSite currentSite;

	/// <summary>Specifies the field that contains an <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the current Web site.</summary>
	protected SPWeb currentWeb;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object that is attached by default to the current navigation or Quick Launch.</summary>
	/// <returns>A reference to the PortalSiteMapProvider object.</returns>
	public static PortalSiteMapProvider CurrentNavSiteMapProvider => (PortalSiteMapProvider)SiteMap.Providers["CurrentNavSiteMapProvider"];

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object that is attached to the breadcrumb navigation by default.</summary>
	/// <returns>A reference to the PortalSiteMapProvider object.</returns>
	public static PortalSiteMapProvider CurrentNavSiteMapProviderNoEncode => (PortalSiteMapProvider)SiteMap.Providers["CurrentNavSiteMapProviderNoEncode"];

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object that is attached to the global navigation or top navigation menu by default.</summary>
	/// <returns>A reference to the PortalSiteMapProvider object.</returns>
	public static PortalSiteMapProvider CombinedNavSiteMapProvider => (PortalSiteMapProvider)SiteMap.Providers["CombinedNavSiteMapProvider"];

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object that has the <see cref="P:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider.NavigationType" /> value equal to "Global".</summary>
	/// <returns>A reference to the PortalSiteMapProvider object.</returns>
	public static PortalSiteMapProvider GlobalNavSiteMapProvider => (PortalSiteMapProvider)SiteMap.Providers["GlobalNavSiteMapProvider"];

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object used to enumerate the Web sites in this collection.</summary>
	/// <returns>A reference to the PortalSiteMapProvider object.</returns>
	public static PortalSiteMapProvider WebSiteMapProvider
	{
		get
		{
			if (webSiteMapProvider == null)
			{
				webSiteMapProvider = new PortalSiteMapProvider();
				webSiteMapProvider.DynamicChildLimit = 0;
				webSiteMapProvider.IncludePages = IncludeOption.Never;
				webSiteMapProvider.IncludeAuthoredLinks = false;
				webSiteMapProvider.FlattenHeadings = true;
			}
			return webSiteMapProvider;
		}
	}

	public int Version
	{
		get
		{
			return version;
		}
		set
		{
			version = value;
		}
	}

	/// <summary>Gets or sets the type of navigation of this navigation provider.</summary>
	/// <returns>A PortalNavigationType enumeration that represents one of several navigation types.</returns>
	public PortalNavigationType NavigationType
	{
		get
		{
			return navigationType;
		}
		set
		{
			navigationType = value;
		}
	}

	/// <summary>Gets or sets the maximum number of dynamic child items to show at each level. Dynamic child items are subsites (that is, any SPWeb objects) and pages.</summary>
	/// <returns>An integer that represents the maximum number of dynamic child items to return.This value defaults to 50. Setting the value to 0 removes the limit.</returns>
	public int DynamicChildLimit
	{
		get
		{
			int? num = dynamicChildLimit;
			if (!num.HasValue)
			{
				if (Version < 14)
				{
					return 50;
				}
				return 0;
			}
			return num.GetValueOrDefault();
		}
		set
		{
			dynamicChildLimit = value;
		}
	}

	/// <summary>Gets or sets whether to respect audience targeting settings when returning navigation nodes.</summary>
	/// <returns>true to respect audience targeting settings when returning navigation nodes; otherwise, false.</returns>
	public bool EnableAudienceTargeting
	{
		get
		{
			return enableAudienceTargeting;
		}
		set
		{
			enableAudienceTargeting = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if nodes require unique keys.</summary>
	/// <returns>true if keys are required; otherwise, false.</returns>
	public bool RequireUniqueKeysForNodes
	{
		get
		{
			if (Version >= 14)
			{
				return requireUniqueKeys ?? true;
			}
			return requireUniqueKeys ?? false;
		}
		set
		{
			requireUniqueKeys = value;
		}
	}

	/// <summary>Gets or sets whether to HTML-encode the Title property of each <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>true to encode; otherwise, false.This property value defaults to false.</returns>
	public bool EncodeOutput
	{
		get
		{
			return encodeOutput;
		}
		set
		{
			encodeOutput = value;
		}
	}

	/// <summary>Gets or sets the method used to determine whether this provider returns subsites.</summary>
	/// <returns>An IncludeOption property that represents a particular inclusion scheme.</returns>
	public IncludeOption IncludeSubSites
	{
		get
		{
			return includeSubSites;
		}
		set
		{
			includeSubSites = value;
		}
	}

	/// <summary>Gets or sets the method used to determine whether pages are returned by this provider.</summary>
	/// <returns>An IncludeOption property that represents a particular inclusion scheme.</returns>
	public IncludeOption IncludePages
	{
		get
		{
			return includePages;
		}
		set
		{
			includePages = value;
		}
	}

	/// <summary>Gets a boolean value that represents whether to return heading nodes.</summary>
	/// <returns>true for the provider to return heading nodes; false to remove heading nodes from the hierarchy.</returns>
	public bool IncludeHeadings
	{
		get
		{
			return includeHeadings;
		}
		set
		{
			includeHeadings = value;
		}
	}

	/// <summary>Gets a Boolean value that represents whether to flatten heading nodes.</summary>
	/// <returns>true to have the provider remove heading nodes from the hierarchy but still return their child objects.</returns>
	public bool FlattenHeadings
	{
		get
		{
			return flattenHeadings;
		}
		set
		{
			flattenHeadings = value;
		}
	}

	/// <summary>Gets a Boolean value that represents whether to return link nodes.</summary>
	/// <returns>true for the provider to return authored link nodes; false to remove the link nodes from the hierarchy.</returns>
	public bool IncludeAuthoredLinks
	{
		get
		{
			return includeAuthoredLinks;
		}
		set
		{
			includeAuthoredLinks = value;
		}
	}

	/// <summary>Gets the root node only if it is cached.</summary>
	/// <returns>A reference to the root <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> portal. Returns null if the root Web site is not cached.</returns>
	public PortalSiteMapNode TryGetRootNode
	{
		get
		{
			PortalSiteMapNode result = null;
			try
			{
				ICachedObjectFactory objectFactoryIfCached = GetObjectFactoryIfCached();
				if (objectFactoryIfCached != null)
				{
					ICachedArea tryGetRootArea = ObjectFactory.TryGetRootArea;
					if (tryGetRootArea != null)
					{
						result = tryGetRootArea.GetNavigationNode(this);
					}
				}
			}
			catch (Exception ex)
			{
				bool flag = HttpContext.Current != null;
				ULS.SendTraceTag(947288676u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch root node, request URL: {0}, message: {1},\nstack trace: {2}", flag ? HttpContext.Current.Request.Path : "HttpContext not available", ex.Message, ex.StackTrace);
				result = CreateErrorPortalSiteMapNode(ex, flag ? HttpContext.Current.Request.Path : string.Empty);
			}
			return result;
		}
	}

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object that represents the item a site user is currently visiting.</summary>
	/// <returns>A PortalSiteMapNode object that represents the item a user is currently visiting.</returns>
	public override SiteMapNode CurrentNode
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			PortalSiteMapNode portalSiteMapNode = null;
			try
			{
				portalSiteMapNode = (PortalSiteMapNode)HttpContext.Current.Items[this];
				if (portalSiteMapNode == null)
				{
					ICachedObjectFactory objectFactory = ObjectFactory;
					ICachedArea cachedArea = objectFactory.CreateObject(PublishingWeb.GetPublishingWeb(SPContext.Current.Web));
					portalSiteMapNode = GetCurrentNode(objectFactory, cachedArea);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947288680u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch current node, request URL: {0}, message: {1},\nstack trace: {2}", HttpContext.Current.Request.Path, ex.Message, ex.StackTrace);
				portalSiteMapNode = CreateErrorPortalSiteMapNode(ex, HttpContext.Current.Request.Path);
			}
			return portalSiteMapNode;
		}
	}

	public SiteMapNode TryGetCurrentNode
	{
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			PortalSiteMapNode portalSiteMapNode = null;
			try
			{
				portalSiteMapNode = (PortalSiteMapNode)HttpContext.Current.Items[this];
				if (portalSiteMapNode == null)
				{
					ICachedObjectFactory cachedObjectFactory = TryGetObjectFactory();
					if (cachedObjectFactory != null)
					{
						ICachedArea cachedArea = cachedObjectFactory.TryGetObject<ICachedArea>(SPContext.Current.Web.ServerRelativeUrl);
						if (cachedArea != null)
						{
							portalSiteMapNode = GetCurrentNode(cachedObjectFactory, cachedArea);
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1910288u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch current node, request URL: {0}, message: {1},\nstack trace: {2}", HttpContext.Current.Request.Path, ex.Message, ex.StackTrace);
				portalSiteMapNode = CreateErrorPortalSiteMapNode(ex, HttpContext.Current.Request.Path);
			}
			return portalSiteMapNode;
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.SPSite" /> object that is used by the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object.</summary>
	/// <returns>An SPSite object that is used by the provider.</returns>
	public SPSite CurrentSite
	{
		get
		{
			SPContext current = SPContext.Current;
			if (current != null)
			{
				return current.Site;
			}
			return currentSite;
		}
		set
		{
			if (SPContext.Current == null)
			{
				currentSite = value;
			}
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.SPWeb" /> object that the PortalSiteMapProvider object uses as a security context.</summary>
	/// <returns>An SPWeb object that the provider uses as a security context.</returns>
	public SPWeb CurrentWeb
	{
		get
		{
			SPContext current = SPContext.Current;
			if (current != null)
			{
				return current.Web;
			}
			return currentWeb;
		}
		set
		{
			if (SPContext.Current == null)
			{
				currentWeb = value;
			}
		}
	}

	private ICachedObjectFactory ObjectFactory => CacheManagerFactory.GetManager(CurrentSite).ObjectFactory;

	internal static bool EditableSiteMapProviderEditMode
	{
		get
		{
			HttpContext current = HttpContext.Current;
			if (current == null)
			{
				return false;
			}
			return current.Items["IEditableSiteMapProvider_IsRendering"] as bool? == true;
		}
	}

	bool IEditableSiteMapProvider.IsEditable => IsEditable;

	protected bool IsEditable
	{
		get
		{
			if (CurrentSite.CompatibilityLevel >= 15 && SPNavigationProvider.IsWebSupportedForInlineEdit(CurrentWeb) && CurrentWeb.DoesUserHavePermissions(SPBasePermissions.ManageWeb) && CurrentNode is PortalSiteMapNode portalSiteMapNode && !portalSiteMapNode.WebNode.InheritNavigation)
			{
				return true;
			}
			return false;
		}
	}

	string IEditableSiteMapProvider.EditLinksAlternateAction => EditLinksAlternateAction;

	protected static string EditLinksAlternateAction => null;

	int IEditableSiteMapProvider.MaximumSupportedNodeDepth => MaximumSupportedNodeDepth;

	protected static int MaximumSupportedNodeDepth => 0;

	/// <summary>Specifies the default constructor for the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> class.</summary>
	public PortalSiteMapProvider()
	{
		ULS.SendTraceTag(913323314u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Constructing PortalSiteMapProvider");
	}

	/// <summary>Initializes the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapProvider" /> object using the specified setting.</summary>
	/// <param name="name">The name of the provider.</param>
	/// <param name="config">The name value collection of initialization properties.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void Initialize(string name, NameValueCollection config)
	{
		ULS.SendTraceTag(913323315u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Initializing PortalSiteMapProvider");
		if (config == null)
		{
			throw new ArgumentNullException("config");
		}
		if (config["securityTrimmingEnabled"] == null)
		{
			config["securityTrimmingEnabled"] = "true";
		}
		base.Initialize(name, config);
		NavigationType = (PortalNavigationType)Enum.Parse(typeof(PortalNavigationType), config["NavigationType"], ignoreCase: true);
		if (config["Version"] != null)
		{
			Version = int.Parse(config["Version"]);
		}
		if (config["EnableAudienceTargeting"] != null)
		{
			EnableAudienceTargeting = bool.Parse(config["EnableAudienceTargeting"]);
		}
		if (config["RequireUniqueKeysForNodes"] != null)
		{
			RequireUniqueKeysForNodes = bool.Parse(config["RequireUniqueKeysForNodes"]);
		}
		if (config["EncodeOutput"] != null)
		{
			EncodeOutput = bool.Parse(config["EncodeOutput"]);
		}
		if (config["IncludeSubSites"] != null)
		{
			IncludeSubSites = (IncludeOption)Enum.Parse(typeof(IncludeOption), config["IncludeSubSites"], ignoreCase: true);
		}
		if (config["IncludePages"] != null)
		{
			IncludePages = (IncludeOption)Enum.Parse(typeof(IncludeOption), config["IncludePages"], ignoreCase: true);
		}
		if (config["IncludeHeadings"] != null)
		{
			IncludeHeadings = bool.Parse(config["IncludeHeadings"]);
		}
		if (config["FlattenHeadings"] != null)
		{
			FlattenHeadings = bool.Parse(config["FlattenHeadings"]);
		}
		if (config["IncludeAuthoredLinks"] != null)
		{
			IncludeAuthoredLinks = bool.Parse(config["IncludeAuthoredLinks"]);
		}
		if (config["DynamicChildLimit"] != null)
		{
			DynamicChildLimit = int.Parse(config["DynamicChildLimit"]);
		}
		ULS.SendTraceTag(913846387u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "PortalSiteMapProvider initialized as {0}, {1}, {2}, {3}, {4}", navigationType.ToString(), IncludeSubSites.ToString(), IncludePages.ToString(), IncludeHeadings.ToString(), IncludeAuthoredLinks.ToString());
	}

	/// <summary>Represents an override of the method on the <see cref="T:Microsoft.SharePoint.Publishing.SiteMapProvider" /> class.</summary>
	/// <returns>The PortalSiteMapNode object at the root of the hierarchy.</returns>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override SiteMapNode GetRootNodeCore()
	{
		PortalSiteMapNode portalSiteMapNode = null;
		try
		{
			ICachedArea rootArea = ObjectFactory.RootArea;
			return rootArea.GetNavigationNode(this);
		}
		catch (Exception ex)
		{
			bool flag = HttpContext.Current != null;
			ULS.SendTraceTag(947288675u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch root node, request URL: {0}, message: {1},\nstack trace: {2}", flag ? HttpContext.Current.Request.Path : "HttpContext not available", ex.Message, ex.StackTrace);
			return CreateErrorPortalSiteMapNode(ex, flag ? HttpContext.Current.Request.Path : string.Empty);
		}
	}

	/// <summary>Returns the parent of a specified <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</summary>
	/// <returns>The parent of a specified <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> object.</returns>
	/// <param name="node">The PortalSiteMapNode object to get the parent object from.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override SiteMapNode GetParentNode(SiteMapNode node)
	{
		PortalSiteMapNode portalSiteMapNode = (PortalSiteMapNode)node;
		CommonUtilities.ConfirmNotNull(portalSiteMapNode, "portalNode");
		PortalSiteMapNode portalSiteMapNode2 = null;
		try
		{
			return portalSiteMapNode.GetNavigationParent();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947288677u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch parent for node at: {0}, message: {1},\nstack trace: {2}", portalSiteMapNode.InternalUrl, ex.Message, ex.StackTrace);
			return CreateErrorPortalSiteMapNode(ex, portalSiteMapNode.InternalUrl);
		}
	}

	/// <summary>Returns a security-trimmed collection of child nodes from a specified parent node.</summary>
	/// <returns>A security-trimmed SiteMapNodeCollection object of child nodes.</returns>
	/// <param name="node">The node whose children are returned.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override SiteMapNodeCollection GetChildNodes(SiteMapNode node)
	{
		PortalSiteMapNode portalSiteMapNode = (PortalSiteMapNode)node;
		CommonUtilities.ConfirmNotNull(portalSiteMapNode, "portalNode");
		return GetChildNodes(portalSiteMapNode, NodeTypes.None);
	}

	/// <summary>Returns a security-trimmed collection of child nodes of a specified node type from a specified parent.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SiteMapNodeCollection" /> object of child nodes security-trimmed for the current user.</returns>
	/// <param name="node">The node whose children are returned.</param>
	/// <param name="includedHiddenTypes">The types to return even if hidden.</param>
	public virtual SiteMapNodeCollection GetChildNodes(PortalSiteMapNode node, NodeTypes includedHiddenTypes)
	{
		CommonUtilities.ConfirmNotNull(node, "node");
		SiteMapNodeCollection siteMapNodeCollection = null;
		try
		{
			return node.GetNavigationChildren(includedHiddenTypes);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947288678u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch children for node at URL: {0}, message: {1},\nstack trace: {2}", node.InternalUrl, ex.Message, ex.StackTrace);
			return CreateErrorSiteMapNodeCollection(ex, node.InternalUrl);
		}
	}

	/// <summary>Returns a security-trimmed collection of child nodes for a specified parent node, specified node types to include, and specified node types to include if hidden.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.SiteMapNodeCollection" /> object of child nodes security-trimmed for the current user.</returns>
	/// <param name="node">The node whose child nodes are returned.</param>
	/// <param name="includedTypes">The types of child nodes to return.</param>
	/// <param name="includedHiddenTypes">The types to return even if hidden.</param>
	public virtual SiteMapNodeCollection GetChildNodes(PortalSiteMapNode node, NodeTypes includedTypes, NodeTypes includedHiddenTypes)
	{
		CommonUtilities.ConfirmNotNull(node, "node");
		return GetChildNodes(node, includedTypes, includedHiddenTypes, OrderingMethod.Manual, AutomaticSortingMethod.Title, ascending: true, -1);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="node"></param>
	/// <param name="includedTypes"></param>
	/// <param name="includedHiddenTypes"></param>
	/// <param name="ordering"></param>
	/// <param name="ascending"></param>
	public SiteMapNodeCollection GetChildNodes(PortalSiteMapNode node, NodeTypes includedTypes, NodeTypes includedHiddenTypes, NodeOrder ordering, bool ascending)
	{
		CommonUtilities.ConfirmNotNull(node, "node");
		CommonUtilities.ConfirmNotNull(node.WebNode, "node.WebNode");
		OrderingMethod ordering2 = OrderingMethod.Automatic;
		AutomaticSortingMethod method = AutomaticSortingMethod.Title;
		switch (ordering)
		{
		case NodeOrder.Title:
			method = AutomaticSortingMethod.Title;
			break;
		case NodeOrder.LastModifiedDate:
			method = AutomaticSortingMethod.LastModifiedDate;
			break;
		case NodeOrder.CreatedDate:
			method = AutomaticSortingMethod.CreatedDate;
			break;
		case NodeOrder.Manual:
			ordering2 = OrderingMethod.Manual;
			break;
		}
		return GetChildNodes(node, includedTypes, includedHiddenTypes, ordering2, method, ascending, node.WebNode.CollationLCID);
	}

	/// <summary>Returns a sorted, security-trimmed collection of child nodes for a specified parent node, types of nodes to include, types of hidden nodes to include, and sorting options.</summary>
	/// <returns>A collection of child nodes of types specified that are sorted as specified.</returns>
	/// <param name="node">The node whose child nodes are returned.</param>
	/// <param name="includedTypes">The types of child nodes to return.</param>
	/// <param name="includedHiddenTypes">The types to return even if hidden.</param>
	/// <param name="ordering">The type of ordering to use.</param>
	/// <param name="method">The method of sorting to use with automatic sorting.</param>
	/// <param name="ascending">Whether to use ascending or descending order.</param>
	/// <param name="lcid">The locale ID to use for culture sorting.</param>
	public virtual SiteMapNodeCollection GetChildNodes(PortalSiteMapNode node, NodeTypes includedTypes, NodeTypes includedHiddenTypes, OrderingMethod ordering, AutomaticSortingMethod method, bool ascending, int lcid)
	{
		CommonUtilities.ConfirmNotNull(node, "node");
		SiteMapNodeCollection siteMapNodeCollection = null;
		try
		{
			return node.GetNavigationChildren(includedTypes, includedHiddenTypes, ordering, method, ascending, lcid);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947288679u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "PortalSiteMapProvider was unable to fetch children for node at URL: {0}, message: {1},\nstack trace: {2}", node.InternalUrl, ex.Message, ex.StackTrace);
			return CreateErrorSiteMapNodeCollection(ex, node.InternalUrl);
		}
	}

	/// <summary>Enables custom handling of any SPNavigationNode objects marked as Custom.</summary>
	/// <returns>The PortalSiteMapNode object that represents the custom SPNavigationNode object.</returns>
	/// <param name="webNode">PortalWebSiteMapNode object that represents the Web site containing the SPNavigationNode object.</param>
	/// <param name="node">SPNavigationNode object marked as a custom node.</param>
	/// <param name="parentNode">PortalSiteMapNode object that is this node's parent in navigation.</param>
	public virtual PortalSiteMapNode CreateCustomSiteMapNode(PortalWebSiteMapNode webNode, SPNavigationNode node, PortalSiteMapNode parentNode)
	{
		return SPNavigationSiteMapNode.CreateSPNavigationSiteMapNode(webNode, node, parentNode);
	}

	/// <summary>Enables the addition of <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalSiteMapNode" /> objects under any PortalWebSiteMapNode object.</summary>
	/// <returns>A PortalSiteMapNodeCollection object that represents nodes to add beneath a passed Web node.</returns>
	/// <param name="webNode">A PortalWebSiteMapNode object that represents a particular Web in navigation.</param>
	public virtual SiteMapNodeCollection CreateAdditionalSiteMapNodes(PortalWebSiteMapNode webNode)
	{
		return null;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	/// <param name="url"></param>
	public PortalSiteMapNode CreateErrorPortalSiteMapNode(Exception e, string url)
	{
		CommonUtilities.ConfirmNotNull(e, "e");
		PortalSiteMapNode result = null;
		if (SPContext.Current == null || SPContext.Current.Web.UserIsSiteAdmin)
		{
			url = ((!string.IsNullOrEmpty(url)) ? url : ((HttpContext.Current != null) ? HttpContext.Current.Request.Path : "HttpContext not available"));
			result = new PortalSiteMapNode(this, null, url, NodeTypes.Error, url, Resources.GetString("NavigationErrorNodeTitle"), Resources.GetFormattedString("NavigationErrorNodeDescription", url, e.Message, e.StackTrace));
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e">Exception</param>
	/// <param name="url">Url</param>
	public SiteMapNodeCollection CreateErrorSiteMapNodeCollection(Exception e, string url)
	{
		SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection();
		PortalSiteMapNode portalSiteMapNode = CreateErrorPortalSiteMapNode(e, url);
		if (portalSiteMapNode != null)
		{
			siteMapNodeCollection.Add(portalSiteMapNode);
		}
		return siteMapNodeCollection;
	}

	private PortalSiteMapNode GetCurrentNode(ICachedObjectFactory factory, ICachedArea cachedArea)
	{
		PortalSiteMapNode portalSiteMapNode = null;
		if (cachedArea != null)
		{
			if (cachedArea.IsArea && SPContext.Current.ListId == cachedArea.PagesListId && SPContext.Current.ListItem != null && (Version >= 14 || IncludePages == IncludeOption.Always || (IncludePages == IncludeOption.PerWeb && NavigationType == PortalNavigationType.Current && cachedArea.CurrentNavigationIncludePages) || (NavigationType != PortalNavigationType.Current && cachedArea.GlobalNavigationIncludePages)))
			{
				ICachedPage cachedPage = factory.TryGetObject<ICachedPage>(SPContext.Current.ListItemServerRelativeUrl, SPContext.Current.Web);
				if (cachedPage != null && !cachedPage.IsDefaultPage)
				{
					portalSiteMapNode = cachedPage.GetNavigationNode(this);
				}
				else if (cachedPage != null)
				{
					if (!cachedPage.IsDefaultPage)
					{
						portalSiteMapNode = new PortalSiteMapNode(this, cachedArea.GetNavigationNode(this).WebNode, SPContext.Current.ListItemServerRelativeUrl, NodeTypes.Page, SPContext.Current.ListItemServerRelativeUrl, cachedPage.Title, null);
					}
				}
				else if (string.Compare(SPContext.Current.ListItem.Url, cachedArea.DefaultPageUrl, StringComparison.OrdinalIgnoreCase) != 0)
				{
					portalSiteMapNode = (string.IsNullOrEmpty(SPContext.Current.ListItem.Title) ? new PortalSiteMapNode(this, cachedArea.GetNavigationNode(this).WebNode, SPContext.Current.ListItemServerRelativeUrl, NodeTypes.Page, SPContext.Current.ListItemServerRelativeUrl, (!string.IsNullOrEmpty(SPContext.Current.ListItem.Title)) ? SPContext.Current.ListItem.Title : SPContext.Current.ListItem.DisplayName, null) : new PortalSiteMapNode(this, cachedArea.GetNavigationNode(this).WebNode, SPContext.Current.ListItemServerRelativeUrl, NodeTypes.Page, SPContext.Current.ListItemServerRelativeUrl, SPContext.Current.ListItem.Title, null));
				}
			}
			if (portalSiteMapNode == null)
			{
				portalSiteMapNode = cachedArea.GetNavigationNode(this);
			}
			HttpContext.Current.Items[this] = portalSiteMapNode;
		}
		return portalSiteMapNode;
	}

	/// <summary>Returns the PortalSiteMapNode for the given URL.
	/// </summary>
	/// <param name="rawUrl">A string that contains the URL of the requested node.</param>
	/// <param name="currentContext">An SPWeb object that represents the context of the current user for rights checking.</param>
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public SiteMapNode FindSiteMapNode(string rawUrl, SPWeb currentContext)
	{
		CommonUtilities.ConfirmNotNull(rawUrl, "rawUrl");
		PortalSiteMapNode portalSiteMapNode = null;
		try
		{
			rawUrl = HttpEncodingUtility.UrlPathDecode(rawUrl);
			if (rawUrl.Length > 0 && rawUrl.StartsWith("\\SiteCollection\\", StringComparison.Ordinal) && CurrentSite != null)
			{
				string serverRelativeUrl = CurrentSite.ServerRelativeUrl;
				serverRelativeUrl = StringUtility.AppendIfNotLastChar(serverRelativeUrl, '/');
				rawUrl = rawUrl.Replace("\\SiteCollection\\", serverRelativeUrl);
			}
			ULS.SendTraceTag(947288681u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "PortalSiteMapProvider was asked for specific node: {0}", rawUrl);
			string text = rawUrl;
			int num = text.IndexOf('#');
			if (num != -1)
			{
				text = text.Remove(num);
			}
			num = text.IndexOf('?');
			if (num != -1)
			{
				text = text.Remove(num);
			}
			ICachedArea cachedArea = ObjectFactory.CreateWebFromUrl(text);
			if (cachedArea != null)
			{
				PortalSiteMapNode webNode = cachedArea.GetNavigationNode(this).WebNode;
				if (string.Compare(rawUrl, webNode.Key, StringComparison.OrdinalIgnoreCase) != 0)
				{
					portalSiteMapNode = FindBeneathWebNodeByUrl(rawUrl, webNode);
				}
				if (portalSiteMapNode == null)
				{
					portalSiteMapNode = webNode;
				}
			}
			else
			{
				ICachedPage cachedPage = ObjectFactory.CreatePageFromUrl(text, currentContext);
				if (cachedPage != null)
				{
					portalSiteMapNode = cachedPage.GetNavigationNode(this);
					if (IncludePages == IncludeOption.Never || (IncludePages == IncludeOption.PerWeb && !portalSiteMapNode.WebNode.IncludePages))
					{
						portalSiteMapNode = portalSiteMapNode.WebNode;
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947288682u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "PortalSiteMapProvider was unable to fetch requested node at URL: {0}, message: {1},\nstack trace: {2}", rawUrl, ex.Message, ex.StackTrace);
			portalSiteMapNode = CreateErrorPortalSiteMapNode(ex, rawUrl);
		}
		return portalSiteMapNode;
	}

	private PortalSiteMapNode FindBeneathWebNodeByUrl(string rawUrl, PortalSiteMapNode node)
	{
		foreach (PortalSiteMapNode childNode in GetChildNodes(node))
		{
			if (string.Compare(rawUrl, childNode.Key, StringComparison.OrdinalIgnoreCase) == 0 || childNode.Type == NodeTypes.Error)
			{
				return childNode;
			}
			if (childNode.Type != NodeTypes.Area)
			{
				PortalSiteMapNode portalSiteMapNode2 = FindBeneathWebNodeByUrl(rawUrl, childNode);
				if (portalSiteMapNode2 != null)
				{
					return portalSiteMapNode2;
				}
			}
		}
		return null;
	}

	/// <summary>Returns the PortalSiteMapNode object for a specified URL and context.</summary>
	/// <returns>A PortalSiteMapNode object that represents the item at the requested URL.</returns>
	/// <param name="rawUrl">The URL of the requested node.</param>
	public override SiteMapNode FindSiteMapNode(string rawUrl)
	{
		return FindSiteMapNode(rawUrl, CurrentWeb);
	}

	/// <summary>Gets a collection of PortalListItemSiteMapNode objects that represent the list items returned by a specified query.</summary>
	/// <returns>A SiteMapNodeCollection object that contains PortalListItemSiteMapNode objects that represent the items returned by the query.</returns>
	/// <param name="webNode">The PortalWebSiteMapNode object that represents the Web site that contains the list of interest.</param>
	/// <param name="listName">The name of the list of interest.</param>
	/// <param name="query">The SPQuery object to run against the list.</param>
	/// <param name="contextWeb">The SPWeb object that exists within the context of a particular user. For example, this parameter can specify the SPContext.Current.Web object for the current user.</param>
	public SiteMapNodeCollection GetCachedListItemsByQuery(PortalWebSiteMapNode webNode, string listName, SPQuery query, SPWeb contextWeb)
	{
		CommonUtilities.ConfirmNotNull(webNode, "webNode");
		ICachedArea cachedArea = webNode.CachedArea;
		SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection();
		if (cachedArea != null)
		{
			List<ICachedObjectWrapper> itemsFetched = new List<ICachedObjectWrapper>();
			List<ICachedListItem> childForListByQuery = cachedArea.GetChildForListByQuery(listName, query, contextWeb, onlyPopulateCache: false, ref itemsFetched);
			PortalSiteMapNode portalSiteMapNode = null;
			foreach (ICachedListItem item in childForListByQuery)
			{
				portalSiteMapNode = item.GetNavigationNode(this, webNode);
				if (portalSiteMapNode.IsAccessibleToUser(contextWeb))
				{
					siteMapNodeCollection.Add(portalSiteMapNode);
				}
			}
		}
		return siteMapNodeCollection;
	}

	/// <summary>Returns the cached result of a SiteDataQuery object. </summary>
	/// <returns>The result returns only major or minor versions, not items that are checked out to the current user.</returns>
	/// <param name="webNode">PortalWebSiteMapNode object that represents the Web site that contains the data.</param>
	/// <param name="query">The SPSiteDataQuery to run.</param>
	/// <param name="contextWeb">The SPWeb object that exists within the context of a particular user. For example, this parameter can specify the SPContext.Current.Web object.</param>
	public DataTable GetCachedSiteDataQuery(PortalWebSiteMapNode webNode, SPSiteDataQuery query, SPWeb contextWeb)
	{
		CommonUtilities.ConfirmNotNull(webNode, "webNode");
		CommonUtilities.ConfirmNotNull(query, "query");
		CommonUtilities.ConfirmNotNull(contextWeb, "contextWeb");
		return webNode.CachedArea?.GetCrossListQuery(query, contextWeb, onlyPopulateCache: false, useSpQueryOnList: false);
	}

	/// <summary>Gets a PortalListSiteMapNode object that represents a specified <see cref="T:Microsoft.SharePoint.SPList" /> object.</summary>
	/// <param name="webNode">PortalWebSiteMapNode object that represents the Web site that contains the list of interest.</param>
	/// <param name="listName">The name of the list of interest.</param>
	/// <param name="contextWeb">The Web site that exists within the context of the current user. For example, this parameter can be set to SPContext.Current.Web.</param>
	public PortalListSiteMapNode GetCachedList(PortalWebSiteMapNode webNode, string listName, SPWeb contextWeb)
	{
		CommonUtilities.ConfirmNotNull(webNode, "webNode");
		ICachedArea cachedArea = webNode.CachedArea;
		PortalListSiteMapNode portalListSiteMapNode = null;
		if (cachedArea != null)
		{
			ICachedList childList = cachedArea.GetChildList(listName);
			if (childList != null)
			{
				portalListSiteMapNode = (PortalListSiteMapNode)childList.GetNavigationNode(this, webNode, useCache: false);
				if (!portalListSiteMapNode.IsAccessibleToUser(contextWeb))
				{
					portalListSiteMapNode = null;
				}
			}
		}
		return portalListSiteMapNode;
	}

	/// <summary>Returns a Dictionary of the permission GUIDs and associated permissions represented as a Boolean value.</summary>
	/// <param name="contextWeb">An SPWeb object representing the current HTTP context.</param>
	protected Dictionary<Guid, bool> GetPermissionCache(SPWeb contextWeb)
	{
		return NavigationHelpers.GetPermissionCache(contextWeb);
	}

	internal bool UserHasRightsToCachedObject(ICachedObject cachedObject, SPWeb currentContext)
	{
		return NavigationHelpers.UserHasRightsToCachedObject(cachedObject, currentContext);
	}

	private ICachedObjectFactory TryGetObjectFactory()
	{
		ICachedObjectFactory result = null;
		ICacheManager cacheManager = CacheManagerFactory.TryGetManager(CurrentSite);
		if (cacheManager != null)
		{
			result = cacheManager.ObjectFactory;
		}
		return result;
	}

	private ICachedObjectFactory GetObjectFactoryIfCached()
	{
		if (CurrentSite == null)
		{
			return null;
		}
		return CacheManagerFactory.TryGetManager(CurrentSite)?.ObjectFactory;
	}

	private SPNavigationNode GetSPNavigationNode(string key)
	{
		SPNavigationNode result = null;
		try
		{
			if (key != null)
			{
				int num = key.IndexOf("?SPNavigationNodeId=", StringComparison.OrdinalIgnoreCase);
				if (num != -1)
				{
					key = key.Substring(checked(num + "?SPNavigationNodeId=".Length));
				}
				int num2 = Convert.ToInt32(key, CultureInfo.InvariantCulture);
				if (num2 >= 0)
				{
					result = CurrentWeb.Navigation.GetNodeById(num2);
				}
			}
		}
		catch
		{
		}
		return result;
	}

	EditableAspMenuState IEditableSiteMapProvider.GetMenuState(string startingNodeKey, int maximumDepth, StringCollection customProperties)
	{
		return GetMenuState(maximumDepth);
	}

	protected EditableAspMenuState GetMenuState(int maximumDepth)
	{
		if (!(CurrentNode is PortalSiteMapNode { Key: var startingNodeKey } portalSiteMapNode))
		{
			return null;
		}
		if (NavigationType == PortalNavigationType.Current)
		{
			startingNodeKey = 1025.ToString(CultureInfo.InvariantCulture);
		}
		else if (NavigationType == PortalNavigationType.Global || (NavigationType == PortalNavigationType.Combined && !portalSiteMapNode.WebNode.InheritNavigation))
		{
			startingNodeKey = 1002.ToString(CultureInfo.InvariantCulture);
		}
		EditableAspMenuState editableAspMenuState = new EditableAspMenuState();
		editableAspMenuState.Version = XmlConvert.ToString(DateTime.UtcNow, XmlDateTimeSerializationMode.Utc);
		editableAspMenuState.StartingNodeKey = startingNodeKey;
		editableAspMenuState.StartingNodeTitle = portalSiteMapNode.Title;
		editableAspMenuState.SPSitePrefix = CurrentWeb.Site.ServerRelativeUrl;
		editableAspMenuState.SPWebPrefix = CurrentWeb.ServerRelativeUrl;
		editableAspMenuState.SimpleUrl = portalSiteMapNode.Url;
		BuildEditableMenuNodeList(editableAspMenuState.Nodes, portalSiteMapNode, maximumDepth);
		return editableAspMenuState;
	}

	private void BuildEditableMenuNodeList(List<EditableAspMenuNode> list, PortalSiteMapNode parentNode, int maxDepth = int.MaxValue, int depth = 0)
	{
		if (depth >= maxDepth)
		{
			return;
		}
		SiteMapNodeCollection navigationChildren = parentNode.GetNavigationChildren(NodeTypes.Default);
		foreach (PortalSiteMapNode item in navigationChildren)
		{
			EditableAspMenuNode editableAspMenuNode = new EditableAspMenuNode();
			editableAspMenuNode.Key = item.Key;
			editableAspMenuNode.Title = item.InternalTitle;
			editableAspMenuNode.SimpleUrl = item.InternalUrl;
			editableAspMenuNode.IsHidden = !item.IsVisible;
			editableAspMenuNode.NodeType = EditableAspMenuNodeType.SimpleLink;
			NodeTypes type = item.Type;
			if (type == NodeTypes.Area || type == NodeTypes.Page)
			{
				editableAspMenuNode.DisallowDelete = true;
				editableAspMenuNode.DisallowEdit = true;
				editableAspMenuNode.DisallowAddChildren = true;
				editableAspMenuNode.AllowHide = true;
			}
			if (type == NodeTypes.AuthoredLinkPlain)
			{
				editableAspMenuNode.DisallowAddChildren = true;
			}
			editableAspMenuNode.CustomProperties = new Dictionary<string, string>();
			editableAspMenuNode.CustomProperties.Add("NodeType", item.Type.ToString());
			editableAspMenuNode.CustomProperties.Add("Description", item.Description);
			editableAspMenuNode.CustomProperties.Add("Target", item.Target);
			editableAspMenuNode.CustomProperties.Add("Audience", item.Audience);
			editableAspMenuNode.CustomProperties.Add("QuickId", item.QuickId);
			if (item.Type == NodeTypes.Heading || item.Type == NodeTypes.AuthoredLinkPlain)
			{
				BuildEditableMenuNodeList(editableAspMenuNode.Nodes, item, maxDepth, checked(depth + 1));
			}
			list.Add(editableAspMenuNode);
		}
	}

	void IEditableSiteMapProvider.SaveUpdatedMenuState(EditableAspMenuState newState)
	{
		SaveUpdatedMenuState(newState);
	}

	protected void SaveUpdatedMenuState(EditableAspMenuState newState)
	{
		if (newState == null)
		{
			throw new ArgumentNullException("newState");
		}
		bool useGlobal = false;
		if (string.Equals(newState.StartingNodeKey, 1025.ToString(CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase))
		{
			useGlobal = false;
		}
		else if (string.Equals(newState.StartingNodeKey, 1002.ToString(CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase))
		{
			useGlobal = true;
		}
		ProcessUpdatedNavigationNodes(newState.Nodes, newState.StartingNodeKey, useGlobal, firstPass: true);
		ProcessUpdatedNavigationNodes(newState.Nodes, newState.StartingNodeKey, useGlobal, firstPass: false);
		CurrentWeb.Update();
		if (HttpContext.Current != null)
		{
			HttpContext.Current.Items["IEditableSiteMapProvider_RequiresDataRefresh"] = true;
		}
	}

	private void ProcessUpdatedNavigationNodes(List<EditableAspMenuNode> nodes, string parentNodeId, bool useGlobal, bool firstPass)
	{
		if (string.IsNullOrEmpty(parentNodeId))
		{
			return;
		}
		SPNavigationNodeCollection sPNavigationNodeCollection = null;
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(CurrentWeb);
		Dictionary<int, SPNavigationNode> dictionary = new Dictionary<int, SPNavigationNode>();
		SPNavigationNode sPNavigationNode = GetSPNavigationNode(parentNodeId);
		foreach (EditableAspMenuNode node in nodes)
		{
			NodeTypes nodeTypes = NodeTypes.None;
			Guid guid = Guid.Empty;
			string text = null;
			string text2 = null;
			string value = null;
			string value2 = null;
			string value3 = null;
			string value4 = null;
			string name = SPHttpUtility.HtmlDecode(node.Title);
			string text3 = node.SimpleUrl;
			if (string.IsNullOrEmpty(text3.Trim()))
			{
				text3 = string.Empty;
				nodeTypes = NodeTypes.Heading;
			}
			else if (!node.IsDeleted)
			{
				SPNavigationProvider.ValidateUrl(text3);
				nodeTypes = NodeTypes.AuthoredLinkPlain;
			}
			if (node.CustomProperties != null)
			{
				string value5 = null;
				node.CustomProperties.TryGetValue("NodeType", out value5);
				node.CustomProperties.TryGetValue("Description", out value2);
				node.CustomProperties.TryGetValue("Target", out value3);
				node.CustomProperties.TryGetValue("Audience", out value4);
				node.CustomProperties.TryGetValue("QuickId", out value);
				nodeTypes = (NodeTypes)Enum.Parse(typeof(NodeTypes), value5);
			}
			if (!string.IsNullOrEmpty(value))
			{
				string[] array = value.Split(',');
				if (array.Length == 2)
				{
					guid = new Guid(array[0]);
					text2 = array[1];
				}
			}
			SPNavigationNode sPNavigationNode2 = GetSPNavigationNode(string.IsNullOrEmpty(text2) ? node.Key : text2);
			if (!firstPass)
			{
				if (node.IsDeleted && sPNavigationNode2 != null)
				{
					sPNavigationNode2.Delete();
					sPNavigationNode2 = null;
				}
			}
			else if (!node.IsDeleted)
			{
				if (sPNavigationNode == null)
				{
					continue;
				}
				if (sPNavigationNode2 != null)
				{
					dictionary.Add(sPNavigationNode2.Id, sPNavigationNode2);
				}
				sPNavigationNodeCollection = sPNavigationNode.Children;
				sPNavigationNode2 = SPNavigationSiteMapNode.HandleJavaScriptNavigationNode(guid, string.IsNullOrEmpty(text2) ? (-1) : int.Parse(text2, CultureInfo.InvariantCulture), name, text3, value2, nodeTypes, value3, value4, sPNavigationNodeCollection, dictionary);
				if (sPNavigationNode2 != null)
				{
					text = (node.Key = sPNavigationNode2.Id.ToString(CultureInfo.InvariantCulture));
				}
				if (node.AllowHide && (nodeTypes & (NodeTypes.Area | NodeTypes.Page)) > NodeTypes.None)
				{
					if (node.IsHidden)
					{
						publishingWeb.Navigation.ExcludeFromNavigation(useGlobal, guid);
					}
					else
					{
						publishingWeb.Navigation.IncludeInNavigation(useGlobal, guid);
					}
				}
			}
			ProcessUpdatedNavigationNodes(node.Nodes, (text != null) ? text : node.Key, useGlobal, firstPass);
		}
	}
}
