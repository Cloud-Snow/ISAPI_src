using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Navigation;

/// <summary>Represents nodes that are backed by an SPNavigationNode class.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPNavigationSiteMapNode : PortalSiteMapNode
{
	internal const string BlankUrlKey = "BlankUrl";

	internal const string DescriptionKey = "Description";

	internal const string DocumentReferenceKey = "DocumentReference";

	internal const string UrlQueryStringKey = "UrlQueryString";

	internal const string UrlFragmentKey = "UrlFragment";

	internal const string NavigationNodeId = "?SPNavigationNodeId=";

	private SPNavigationNode node;

	private Guid objId;

	private int nodeId;

	private bool isExternal;

	private PortalSiteMapNode navigationParent;

	private CacheReference cacheReference;

	private Guid scopeId;

	private SPBasePermissions requiredPermissions;

	private CachedUserResource titleResource;

	private static int newNodeCounter = -1;

	public override string Title
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if (titleResource != null)
			{
				if (!base.PortalProvider.EncodeOutput)
				{
					return titleResource.Resource;
				}
				return SPHttpUtility.HtmlEncode(titleResource.Resource);
			}
			return base.Title;
		}
	}

	public override string InternalTitle
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			if (titleResource != null)
			{
				return titleResource.Resource;
			}
			return base.InternalTitle;
		}
	}

	internal virtual Guid ObjId
	{
		get
		{
			return objId;
		}
		set
		{
			objId = value;
		}
	}

	/// <summary>Gets the identifier (ID) of the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> that this node represents.</summary>
	/// <returns>Integer ID of the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> that this node represents.</returns>
	public int NodeId => nodeId;

	internal override string QuickId => string.Concat(objId, ",", nodeId);

	/// <summary>Gets a value the indicates whether or not this node represents an "external" SPNavigationNode.</summary>
	/// <returns>true if this node is external; otherwise, false.</returns>
	public bool IsExternal => isExternal;

	internal static SPNavigationSiteMapNode CreateSPNavigationSiteMapNode(PortalWebSiteMapNode webNode, SPNavigationNode node, PortalSiteMapNode parentNode)
	{
		string defaultValue = (string.IsNullOrEmpty(node.Title) ? node.Url : node.Title);
		CachedUserResource title = new CachedUserResource(node.TitleResource, node.Navigation.Web.UICulture, defaultValue);
		string text = (string)node.Properties["Description"];
		if (text == null)
		{
			text = string.Empty;
		}
		NodeTypes nodeTypes = NodeTypes.None;
		string text2 = (string)node.Properties["NodeType"];
		if (text2 != null)
		{
			nodeTypes = (NodeTypes)Enum.Parse(typeof(NodeTypes), text2);
			if ((nodeTypes & NodeTypes.AuthoredLink) > NodeTypes.None && node.Children.Count > 0)
			{
				nodeTypes = NodeTypes.None;
			}
		}
		if (nodeTypes == NodeTypes.None)
		{
			nodeTypes = ((node.Parent.Id != 1002 && node.Parent.Id != 1025) ? NodeTypes.AuthoredLinkPlain : NodeTypes.Heading);
		}
		SPNavigationSiteMapNode sPNavigationSiteMapNode = null;
		try
		{
			return new SPNavigationSiteMapNode(webNode, node, parentNode, nodeTypes, node.Url, title, text);
		}
		catch (HttpException)
		{
			return new SPNavigationSiteMapNode(webNode, node, parentNode, nodeTypes, string.Empty, title, text);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Navigation.SPNavigationSiteMapNode" /> object.</summary>
	/// <param name="webNode">A <see cref="T:Microsoft.SharePoint.Publishing.Navigation.PortalWebSiteMapNode" /> object.</param>
	/// <param name="node">An SPNavigationNode object.</param>
	/// <param name="parentNode">A PortalSiteMapNode object that represents the parent node.</param>
	/// <param name="type">A NoteTypes enumeration value specifying the node type to return.</param>
	/// <param name="url">A string that contains the URL of the node.</param>
	/// <param name="title">A string that contains the title of the node.</param>
	/// <param name="description">A string that contains the description of the node.</param>
	protected SPNavigationSiteMapNode(PortalWebSiteMapNode webNode, SPNavigationNode node, PortalSiteMapNode parentNode, NodeTypes type, string url, string title, string description)
		: base(webNode, ((node != null && webNode.PortalProvider.RequireUniqueKeysForNodes) || (node != null && node.Properties.ContainsKey("BlankUrl") && bool.Parse((string)node.Properties["BlankUrl"]))) ? (webNode.InternalUrl + "?SPNavigationNodeId=" + node.Id) : url, type, url, title, description)
	{
		isExternal = true;
		cacheReference = null;
		scopeId = Guid.Empty;
		requiredPermissions = SPBasePermissions.EmptyMask;
		if (node != null)
		{
			this.node = node;
			objId = webNode.UniqueId;
			nodeId = node.Id;
			isExternal = IsExternalSPNavigationNode(node);
			NameValueCollection nameValueCollection = new NameValueCollection(node.Properties.Count);
			foreach (DictionaryEntry property in node.Properties)
			{
				string text = property.Key as string;
				string value = property.Value.ToString();
				if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(value))
				{
					nameValueCollection[text] = value;
				}
			}
			if (nameValueCollection["CreatedDate"] == null)
			{
				nameValueCollection["CreatedDate"] = node.LastModified.ToString();
				nameValueCollection["LastModifiedDate"] = node.LastModified.ToString();
			}
			string text2 = nameValueCollection["CreatedDate"];
			if (text2 != null)
			{
				createdDate = DateTime.Parse(text2);
			}
			text2 = nameValueCollection["LastModifiedDate"];
			if (text2 != null)
			{
				lastModifiedDate = DateTime.Parse(text2);
			}
			text2 = nameValueCollection["Audience"];
			if (text2 != null)
			{
				audience = text2;
			}
			text2 = nameValueCollection["BlankUrl"];
			if (text2 != null && bool.Parse(text2))
			{
				Url = string.Empty;
				internalUrl = string.Empty;
			}
			base.Attributes = nameValueCollection;
		}
		else
		{
			this.node = null;
			objId = Guid.Empty;
			nodeId = checked(newNodeCounter--);
			isExternal = false;
		}
		navigationParent = parentNode;
		if (node != null && !isExternal && (type & (NodeTypes.Area | NodeTypes.Page)) == 0)
		{
			scopeId = node.TargetSecurityScopeId;
			if (node.IsExternal)
			{
				ICachedObjectFactory objectFactory = CacheManagerFactory.GetManager(node.Navigation.Web.Site).ObjectFactory;
				ICachedObject cachedObject = objectFactory.CreateListItemFromUrl(url, node.Navigation.Web);
				cacheReference = cachedObject.GetCacheReference();
			}
			else if (node.TargetSecurityScopeId == Guid.Empty)
			{
				requiredPermissions = SPBasePermissions.EmptyMask;
			}
			else if (node.TargetParentObjectType == SPObjectType.Item)
			{
				requiredPermissions = SPBasePermissions.ViewListItems;
			}
			else if (node.TargetParentObjectType == SPObjectType.List)
			{
				requiredPermissions = SPBasePermissions.ViewFormPages;
			}
			else
			{
				requiredPermissions = SPBasePermissions.ViewPages;
			}
		}
	}

	internal SPNavigationSiteMapNode(PortalWebSiteMapNode webNode, SPNavigationNode node, PortalSiteMapNode parentNode, NodeTypes type, string url, CachedUserResource title, string description)
		: this(webNode, node, parentNode, type, url, string.Empty, description)
	{
		titleResource = title;
	}

	/// <summary>Gets whether the user specified by the context has permission to access this node (or the object represented by this node).</summary>
	/// <param name="contextWeb">An SPWeb object that represents the current context.</param>
	public override bool IsAccessibleToUser(SPWeb contextWeb)
	{
		bool result = true;
		if (cacheReference != null)
		{
			ICachedObject reference = cacheReference.GetReference(contextWeb);
			result = base.PortalProvider.UserHasRightsToCachedObject(reference, contextWeb);
		}
		else if (scopeId != Guid.Empty)
		{
			result = base.WebNode.CachedArea.ObjectFactory.CacheManager.AclCache.UserHasRights(scopeId, requiredPermissions, contextWeb);
		}
		return result;
	}

	/// <summary>Returns a PortalSiteMapNode object that represents the parent of the SPNavigationSiteMapNode.</summary>
	/// <returns>A PortalSiteMapNode object that represents the parent of the SPNavigationSiteMapNode.</returns>
	public override PortalSiteMapNode GetNavigationParent()
	{
		return navigationParent;
	}

	/// <summary>Populates the child node cache when overridden in derived classes.</summary>
	/// <param name="includedTypes">A value of the NodeTypes enumeration that specifies the child nodes to populate.</param>
	protected internal override bool PopulateNavigationChildren(NodeTypes includedTypes)
	{
		if (navigationChildren == null)
		{
			if (node != null)
			{
				SPNavigationNodeCollection children = node.Children;
				node = null;
				List<PortalSiteMapNode> list = new List<PortalSiteMapNode>(children?.Count ?? 0);
				if (children != null)
				{
					SPNavigationNode previousSibling = null;
					foreach (SPNavigationNode item in children)
					{
						PortalSiteMapNode portalSiteMapNode = base.WebNode.ProcessSPNavigationNode(item, previousSibling, this);
						if (portalSiteMapNode != null)
						{
							portalSiteMapNode.PopulateNavigationChildren(includedTypes);
							list.Add(portalSiteMapNode);
						}
						previousSibling = item;
					}
				}
				if (base.WebNode.NavigationOrderingMethod != OrderingMethod.Manual)
				{
					NavigationComparer navigationComparer = base.WebNode.GetNavigationComparer();
					navigationComparer.SortNavigationNodes(list);
				}
				navigationChildren = new SiteMapNodeCollection(list.ToArray());
				node = null;
			}
			else
			{
				navigationChildren = PortalSiteMapProvider.EmptyCollection;
			}
		}
		return true;
	}

	private static string NormalizeUrl(string url, out string queryString, out string fragment)
	{
		fragment = string.Empty;
		queryString = string.Empty;
		if (url == null)
		{
			return url;
		}
		string text = url;
		int num = text.IndexOf('#');
		checked
		{
			if (num != -1)
			{
				fragment = text.Substring(num + 1);
				text = text.Remove(num);
			}
			num = text.IndexOf('?');
			if (num != -1)
			{
				queryString = text.Substring(num + 1);
				text = text.Remove(num);
			}
			return text;
		}
	}

	/// <summary>Gets whether a particular <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> is "external".</summary>
	/// <returns>A Boolean value that represents whether the SPNavigationNode is external.</returns>
	/// <param name="node">The SPNavigationNode in question.</param>
	public static bool IsExternalSPNavigationNode(SPNavigationNode node)
	{
		CommonUtilities.ConfirmNotNull(node, "node");
		CommonUtilities.ConfirmNotNull(node.Properties, "node.Properties");
		if (node.IsExternal)
		{
			return !node.Properties.ContainsKey("DocumentReference");
		}
		return false;
	}

	public static SPNavigationNode UpdateSPNavigationNode(SPNavigationNode node, SPNavigationNode previous, string name, string url, string description, string target, string audience, bool forceCreate)
	{
		CommonUtilities.ConfirmNotNull(node, "node");
		CommonUtilities.ConfirmNotNull(node.Properties, "node.Properties");
		CommonUtilities.ConfirmNotNull(node.Children, "node.Children");
		CommonUtilities.ConfirmNotNull(node.Navigation, "node.Navigation");
		CommonUtilities.ConfirmNotNull(node.Navigation.Web, "node.Navigation.Web");
		string queryString;
		string fragment;
		string strB = NormalizeUrl(url, out queryString, out fragment);
		bool flag = string.Compare(node.Url, url, StringComparison.OrdinalIgnoreCase) == 0;
		bool flag2 = string.Compare(node.Url, strB, StringComparison.OrdinalIgnoreCase) == 0;
		bool flag3 = IsExternalSPNavigationNode(node);
		if (forceCreate || (!flag && (!flag2 || flag3)))
		{
			NodeTypes nodeType = NodeTypes.None;
			if (node.Properties.ContainsKey("NodeType"))
			{
				nodeType = (NodeTypes)Enum.Parse(typeof(NodeTypes), (string)node.Properties["NodeType"]);
			}
			DateTime dateTime = ((!node.Properties.ContainsKey("CreatedDate")) ? node.LastModified : ((DateTime)node.Properties["CreatedDate"]));
			CommonUtilities.ConfirmNotNull(node.Parent, "node.Parent");
			try
			{
				if (node.Properties["UpdatingNode"] == null || !node.Properties["UpdatingNode"].Equals("True"))
				{
					node.Properties["UpdatingNode"] = "True";
					node.Update();
					SPNavigationNodeCollection children = node.Parent.Children;
					SPNavigationNode sPNavigationNode = CreateSPNavigationNode(name, url, nodeType, children, node);
					if (sPNavigationNode != null)
					{
						sPNavigationNode.Properties.Remove("UpdatingNode");
						sPNavigationNode.Properties["Description"] = description;
						sPNavigationNode.Properties["Target"] = target;
						sPNavigationNode.Properties["Audience"] = audience;
						sPNavigationNode.Properties["CreatedDate"] = dateTime;
						sPNavigationNode.Update();
						sPNavigationNode.Properties["LastModifiedDate"] = node.LastModified;
						List<SPNavigationNode> list = new List<SPNavigationNode>(node.Children.Count);
						foreach (SPNavigationNode child in node.Children)
						{
							list.Add(child);
						}
						foreach (SPNavigationNode item in list)
						{
							item.MoveToLast(sPNavigationNode.Children);
						}
						node.Delete();
						sPNavigationNode.Update();
						if (previous != null)
						{
							sPNavigationNode.Move(children, previous);
						}
						else if (forceCreate)
						{
							sPNavigationNode.MoveToFirst(children);
						}
					}
					else
					{
						ULS.SendTraceTag(2212504u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Failed to create SPNavigationNode.");
					}
					node = sPNavigationNode;
				}
			}
			catch (COMException ex)
			{
				ULS.SendTraceTag(2914516u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "An other thread might have updated the node before this thread. Exception: {0}", ex.ToString());
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(2914517u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "We might of been chosen as a deadlock victim, we'll abort updating the nav node. Exception: {0}", ex2.ToString());
			}
		}
		else
		{
			if (flag3 && (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PortalSiteMapNodeNullUrlFix) || node.Url != null))
			{
				string text = (node.Navigation.Web.Url.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? node.Navigation.Web.Url : (node.Navigation.Web.Url + "/"));
				if (node.Url.StartsWith(text, StringComparison.OrdinalIgnoreCase))
				{
					node.Url = node.Url.Substring(text.Length);
				}
				text = (node.Navigation.Web.ServerRelativeUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? node.Navigation.Web.ServerRelativeUrl : (node.Navigation.Web.ServerRelativeUrl + "/"));
				if (node.Url.StartsWith(text, StringComparison.OrdinalIgnoreCase))
				{
					node.Url = node.Url.Substring(text.Length);
				}
			}
			if (node.Title != name || (string)node.Properties["Description"] != description || (string)node.Properties["Target"] != target || (string)node.Properties["Audience"] != audience || (!flag3 && ((string)node.Properties["UrlQueryString"] != queryString || (string)node.Properties["UrlFragment"] != fragment)))
			{
				node.Title = name;
				node.Properties["Description"] = description;
				node.Properties["Target"] = target;
				node.Properties["Audience"] = audience;
				if (!flag3)
				{
					node.Properties["UrlQueryString"] = queryString;
					node.Properties["UrlFragment"] = fragment;
				}
				else
				{
					node.Properties["UrlQueryString"] = string.Empty;
					node.Properties["UrlFragment"] = string.Empty;
				}
				if (!node.Properties.ContainsKey("CreatedDate"))
				{
					node.Properties["CreatedDate"] = node.LastModified;
				}
				node.Update();
				node.Properties["LastModifiedDate"] = node.LastModified;
				node.Update();
			}
			else if (!node.Properties.ContainsKey("CreatedDate") || !node.Properties.ContainsKey("LastModifiedDate"))
			{
				node.Properties["CreatedDate"] = node.LastModified;
				node.Properties["LastModifiedDate"] = node.LastModified;
				node.Update();
			}
		}
		return node;
	}

	internal static SPNavigationNode UpgradeDraftSPNavigationNode(SPNavigationNode draftNode, SPNavigationNode previous)
	{
		string text = draftNode.Url;
		if (draftNode.Properties.ContainsKey("UrlQueryString"))
		{
			string text2 = (string)draftNode.Properties["UrlQueryString"];
			if (!string.IsNullOrEmpty(text2))
			{
				text = text + "?" + text2;
			}
		}
		if (draftNode.Properties.ContainsKey("UrlFragment"))
		{
			string text3 = (string)draftNode.Properties["UrlFragment"];
			if (!string.IsNullOrEmpty(text3))
			{
				text = text + "#" + text3;
			}
		}
		string description = string.Empty;
		if (draftNode.Properties.ContainsKey("Description"))
		{
			description = (string)draftNode.Properties["Description"];
		}
		string target = string.Empty;
		if (draftNode.Properties.ContainsKey("Target"))
		{
			target = (string)draftNode.Properties["Target"];
		}
		string text4 = string.Empty;
		if (draftNode.Properties.ContainsKey("Audience"))
		{
			text4 = (string)draftNode.Properties["Audience"];
		}
		return UpdateSPNavigationNode(draftNode, previous, draftNode.Title, text, description, target, text4, forceCreate: true);
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> of the specified name or title, URL, type, and collection to add to.</summary>
	/// <returns>A new <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />.</returns>
	/// <param name="name">Name or title of the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />.</param>
	/// <param name="url">URL of the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />.</param>
	/// <param name="nodeType">Type of <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />.</param>
	/// <param name="collection">SPNavigationNodeCollection to add the new node to.</param>
	public static SPNavigationNode CreateSPNavigationNode(string name, string url, NodeTypes nodeType, SPNavigationNodeCollection collection)
	{
		return CreateSPNavigationNode(name, url, nodeType, collection, null);
	}

	private static SPNavigationNode CreateSPNavigationNode(string name, string url, NodeTypes nodeType, SPNavigationNodeCollection collection, SPNavigationNode oldNode)
	{
		CommonUtilities.ConfirmNotNull(url, "url");
		CommonUtilities.ConfirmNotNull(collection, "collection");
		CommonUtilities.ConfirmNotNull(collection.Navigation, "collection.Navigation");
		CommonUtilities.ConfirmNotNull(collection.Navigation.Web, "collection.Navigation.Web");
		SPNavigationNode sPNavigationNode = null;
		bool flag = string.IsNullOrEmpty(url);
		string queryString;
		string fragment;
		string text = NormalizeUrl(url, out queryString, out fragment);
		if (!flag && url.IndexOf("_layouts", StringComparison.OrdinalIgnoreCase) == -1)
		{
			sPNavigationNode = new SPNavigationNode(name, url, isExternal: false);
			try
			{
				collection.AddAsLast(sPNavigationNode);
			}
			catch (FileNotFoundException ex)
			{
				ULS.SendTraceTag(946352183u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Failed adding authored link with IsExternal = false: {0}, will try IsExternal = true", ex.Message);
				sPNavigationNode = null;
			}
			catch (UriFormatException ex2)
			{
				ULS.SendTraceTag(946352184u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Failed adding authored link with IsExternal = false: {0}, will try IsExternal = true", ex2.Message);
				sPNavigationNode = null;
			}
			catch (SPException ex3)
			{
				ULS.SendTraceTag(946352185u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Failed adding authored link with IsExternal = false: {0}, will try IsExternal = true", ex3.Message);
				sPNavigationNode = null;
			}
		}
		if (sPNavigationNode == null)
		{
			bool flag2 = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PortalSiteMapNodeNullUrlFix);
			bool flag3 = (!flag2 || !flag) && (text.StartsWith(collection.Navigation.Web.Site.Url, StringComparison.OrdinalIgnoreCase) || text.StartsWith(collection.Navigation.Web.Site.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase));
			string value = null;
			if (!flag && flag3)
			{
				if (text.StartsWith(collection.Navigation.Web.Site.Url, StringComparison.OrdinalIgnoreCase))
				{
					text = CommonUtilities.ConcatUrls(collection.Navigation.Web.Site.ServerRelativeUrl, url.Remove(0, collection.Navigation.Web.Site.Url.Length));
				}
				ICachedObjectFactory objectFactory = CacheManagerFactory.GetManager(collection.Navigation.Web.Site).ObjectFactory;
				ICachedObject cachedObject = objectFactory.CreateListItemFromUrl(url, collection.Navigation.Web);
				if (cachedObject != null && cachedObject.UniqueId != Guid.Empty)
				{
					value = CreateDocumentReferenceString(cachedObject.WebId.ToString(), cachedObject.UniqueId.ToString());
				}
			}
			bool flag4 = string.IsNullOrEmpty(value);
			if (flag4 && (!flag2 || url != null))
			{
				string text2 = (collection.Navigation.Web.Url.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? collection.Navigation.Web.Url : (collection.Navigation.Web.Url + "/"));
				if (url.StartsWith(text2, StringComparison.OrdinalIgnoreCase))
				{
					url = url.Substring(text2.Length);
				}
				text2 = (collection.Navigation.Web.ServerRelativeUrl.EndsWith("/", StringComparison.OrdinalIgnoreCase) ? collection.Navigation.Web.ServerRelativeUrl : (collection.Navigation.Web.ServerRelativeUrl + "/"));
				if (url.StartsWith(text2, StringComparison.OrdinalIgnoreCase))
				{
					url = url.Substring(text2.Length);
				}
				if (flag2 && nodeType == NodeTypes.Heading && string.IsNullOrEmpty(url.Trim()))
				{
					url = null;
				}
			}
			sPNavigationNode = new SPNavigationNode(name, flag4 ? url : text, isExternal: true);
			try
			{
				collection.AddAsLast(sPNavigationNode);
				if (flag4)
				{
					queryString = string.Empty;
					fragment = string.Empty;
				}
				else
				{
					sPNavigationNode.Properties["DocumentReference"] = value;
				}
			}
			catch (SPException ex4)
			{
				ULS.SendTraceTag(946352225u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Failed adding authored link with IsExternal = false: {0}", ex4.Message);
				sPNavigationNode = null;
			}
		}
		if (sPNavigationNode != null)
		{
			if (oldNode != null)
			{
				foreach (string key in oldNode.Properties.Keys)
				{
					if (!key.Equals("DocumentReference"))
					{
						sPNavigationNode.Properties[key] = oldNode.Properties[key];
					}
				}
			}
			sPNavigationNode.Properties["NodeType"] = nodeType.ToString();
			if (nodeType == NodeTypes.Heading)
			{
				sPNavigationNode.Properties["BlankUrl"] = string.IsNullOrEmpty(url).ToString(CultureInfo.InvariantCulture);
			}
			if (!string.IsNullOrEmpty(queryString))
			{
				sPNavigationNode.Properties["UrlQueryString"] = queryString;
			}
			if (!string.IsNullOrEmpty(fragment))
			{
				sPNavigationNode.Properties["UrlFragment"] = fragment;
			}
			sPNavigationNode.Update();
		}
		return sPNavigationNode;
	}

	internal static string CreateDocumentReferenceString(string webId, string docId)
	{
		CommonUtilities.ConfirmNotNullOrEmptyString(webId, "webId");
		CommonUtilities.ConfirmNotNullOrEmptyString(docId, "docId");
		return webId + "," + docId;
	}

	internal static SPNavigationNode HandleJavaScriptNavigationNode(Guid objId, int nodeId, string name, string url, string description, NodeTypes nodeType, string target, string audience, SPNavigationNodeCollection collection, Dictionary<int, SPNavigationNode> oldDictionary)
	{
		SPNavigationNode value = null;
		if (objId != Guid.Empty && nodeId >= 0)
		{
			if (oldDictionary.TryGetValue(nodeId, out value))
			{
				oldDictionary.Remove(nodeId);
				value = value.Navigation.GetNodeById(value.Id);
				value = UpdateSPNavigationNode(value, null, name, url, description, target, audience, forceCreate: false);
				value.MoveToLast(collection);
			}
		}
		else
		{
			value = CreateSPNavigationNode(name, url, nodeType, collection);
			value = UpdateSPNavigationNode(value, null, name, value.Url, description, target, audience, forceCreate: false);
		}
		return value;
	}
}
