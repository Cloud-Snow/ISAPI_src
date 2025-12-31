using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Xml;
using Microsoft.SharePoint.Administration.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Navigation;

/// <summary>Provides a base class for Windows SharePoint Services site-map providers that is specialized for SharePoint site navigation.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPNavigationProvider : SiteMapProvider, IEditableSiteMapProvider
{
	private static readonly string[] SupportedWebTemplatesForEdit = new string[14]
	{
		"STS#0", "SPSMSITEHOST#0", "SPSPERS#0", "SPSPERS#2", "SPSPERS#3", "SPSPERS#4", "SPSPERS#5", "SPSPERS#6", "SPSPERS#7", "SPSPERS#8",
		"SPSPERS#9", "SPSPERS#10", "PROJECTSITE#0", "GROUP#0"
	};

	/// <summary>Gets the <see cref="T:System.Web.SiteMapNode" /> object that represents the currently requested page.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object.</returns>
	public override SiteMapNode CurrentNode
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (Web == null)
			{
				return null;
			}
			return SPContext.Current.GetCurrentNode(this, Web);
		}
	}

	/// <summary>Gets the Web site (<see cref="T:Microsoft.SharePoint.SPWeb" />) for the current navigation scope.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.SPWeb" /> object representing the current navigation scope.</returns>
	protected virtual SPWeb Web => SPControl.GetContextWeb(HttpContext.Current);

	bool IEditableSiteMapProvider.IsEditable => IsEditable;

	protected virtual bool IsEditable
	{
		get
		{
			if (Web.Site.CompatibilityLevel >= 15 && IsWebSupportedForInlineEdit(Web))
			{
				if (Web.Navigation.UseShared)
				{
					string text = HttpContext.Current.Items["IEditableSiteMapProvider_StartingNodeUrl"] as string;
					if (!string.IsNullOrEmpty(text) && text.StartsWith("sid:", StringComparison.OrdinalIgnoreCase))
					{
						int num = Convert.ToInt32(text.Substring(4), CultureInfo.InvariantCulture);
						if (num == 1002)
						{
							return false;
						}
					}
				}
				return Web.DoesUserHavePermissions(SPBasePermissions.ManageLists);
			}
			return false;
		}
	}

	string IEditableSiteMapProvider.EditLinksAlternateAction => EditLinksAlternateAction;

	protected virtual string EditLinksAlternateAction => null;

	int IEditableSiteMapProvider.MaximumSupportedNodeDepth => MaximumSupportedNodeDepth;

	protected virtual int MaximumSupportedNodeDepth => 0;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationProvider" /> class.</summary>
	public SPNavigationProvider()
	{
	}

	/// <summary>Initializes the current <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationProvider" /> implementation, including resources that are needed to load site map data from persistent storage.</summary>
	/// <param name="name">The <see cref="P:System.Configuration.Provider.ProviderBase.Name" /> property of the provider to initialize.</param>
	/// <param name="attributes">The set of string keys and string values represented in a <see cref="T:System.Collections.Specialized.NameValueCollection" /> object that provide attributes to help initialize the provider.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Initialize(string name, NameValueCollection attributes)
	{
		base.Initialize(name, attributes);
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object that represents the page at the specified URL.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object identified by <paramref name="rawUrl" />.</returns>
	/// <param name="rawUrl">URL that identifies the page for which to retrieve a <see cref="T:System.Web.SiteMapNode" /> object.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNode(string rawUrl)
	{
		SiteMapNode siteMapNode = null;
		if (rawUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (Web == null)
		{
			siteMapNode = new SPSiteMapNode(this, "0", string.Empty, string.Empty, 0, 0, 0, isDocLib: false);
			siteMapNode.ReadOnly = true;
		}
		else if (rawUrl.StartsWith("sid:"))
		{
			int num = Convert.ToInt32(rawUrl.Substring(4), CultureInfo.InvariantCulture);
			siteMapNode = GetSiteMapNode(num);
			if (siteMapNode == null && (num == 1002 || num == 1025))
			{
				siteMapNode = new SPSiteMapNode(this, Convert.ToString(num, CultureInfo.InvariantCulture), string.Empty, string.Empty, 0, num, 0, isDocLib: false);
				siteMapNode.ReadOnly = true;
			}
			if (siteMapNode == null)
			{
				siteMapNode = GetSiteMapNodeFromSPNode(Web.Navigation.GetNodeById(num));
			}
		}
		else
		{
			siteMapNode = GetSiteMapNodeFromSPNode(Web.Navigation.GetNodeByUrl(rawUrl));
		}
		return siteMapNode;
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object that represents the currently requested page by using the specified <see cref="T:System.Web.HttpContext" /> instance.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object.</returns>
	/// <param name="context">The <see cref="T:System.Web.HttpContext" /> instance that is used to match node information with the URL of the requested page.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNode(HttpContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException();
		}
		return base.RootNode;
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object based on a specified lookup key.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object that represents the Web page identified by <paramref name="key" />.</returns>
	/// <param name="key">A lookup key corresponding to a specific <see cref="T:System.Web.SiteMapNode" /> object.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNodeFromKey(string key)
	{
		SiteMapNode siteMapNode = null;
		if (key == null)
		{
			throw new ArgumentNullException();
		}
		return GetSiteMapNode(key);
	}

	/// <summary>Retrieves the parent node of a specified <see cref="T:System.Web.SiteMapNode" /> object.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object that represents the part of <paramref name="node" />.</returns>
	/// <param name="node">The <see cref="T:System.Web.SiteMapNode" /> object for which the parent node is retrieved.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode GetParentNode(SiteMapNode node)
	{
		SiteMapNode siteMapNode = null;
		if (node == null)
		{
			throw new ArgumentNullException();
		}
		SPSiteMapNode sPSiteMapNode = (SPSiteMapNode)node;
		if (sPSiteMapNode == null)
		{
			throw new ArgumentNullException();
		}
		return GetSiteMapNode(sPSiteMapNode.ParentId);
	}

	/// <summary>Retrieves the child nodes of a specified <see cref="T:System.Web.SiteMapNode" /> object.</summary>
	/// <returns>Returns a read-only <see cref="T:System.Web.SiteMapNodeCollection" /> object that contains the immediate child nodes of the specified <see cref="T:System.Web.SiteMapNode" /> object.</returns>
	/// <param name="node">The <see cref="T:System.Web.SiteMapNode" /> object for which to retrieve all child nodes.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNodeCollection GetChildNodes(SiteMapNode node)
	{
		if (node == null)
		{
			throw new ArgumentNullException();
		}
		SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection();
		SPSiteMapNode sPSiteMapNode = (SPSiteMapNode)node;
		if (sPSiteMapNode == null)
		{
			throw new ArgumentNullException();
		}
		for (int i = 0; i < sPSiteMapNode.NumberOfChildren; i++)
		{
			SiteMapNode siteMapNode;
			try
			{
				siteMapNode = GetSiteMapNode(sPSiteMapNode.Id, i);
			}
			catch (SPException)
			{
				break;
			}
			if (siteMapNode != null)
			{
				siteMapNodeCollection.Add(siteMapNode);
			}
		}
		if (sPSiteMapNode.Id == 1025 && SPContext.Current != null && SPContext.Current.Web != null && SPUtility.ContextCompatibilityLevel >= 15 && SPContext.Current.Web.WebTemplate == "STS")
		{
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.RecycleBinRedZoneFixes))
			{
				SPUser currentUser = SPContext.Current.Web.CurrentUser;
				bool flag = currentUser != null && currentUser.IsSiteAuditor && SPContext.Current.Site != null && SPContext.Current.Site.RootWeb != null;
				SPWeb sPWeb = (flag ? SPContext.Current.Site.RootWeb : SPContext.Current.Web);
				string url = string.Format("{0}/{1}/{2}?{3}=1", sPWeb.Url, SPUtility.GetLayoutsFolder(sPWeb), flag ? "AdminRecycleBin.aspx" : "RecycleBin.aspx", "ql");
				string title = HttpContext.GetGlobalResourceObject("wss", "StsDefault_RecycleBin", CultureInfo.CurrentUICulture) as string;
				SPSiteMapNode value = new SPSiteMapNode(this, (-1).ToString(), url, title, 0, -1, sPSiteMapNode.Id, isDocLib: false);
				siteMapNodeCollection.Add(value);
				SPReliabilityMonitorBase.WriteUsageTag(6636571u, "Treatment group for Recycle Bin RedZone fixes");
			}
			else
			{
				SPReliabilityMonitorBase.WriteUsageTag(6636572u, "Control group for Recycle Bin RedZone fixes");
			}
		}
		return siteMapNodeCollection;
	}

	/// <summary>Retrieves the root node for all nodes that are managed by the current navigation provider.</summary>
	/// <returns>Returns a <see cref="T:System.Web.SiteMapNode" /> object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override SiteMapNode GetRootNodeCore()
	{
		SPSiteMapNode sPSiteMapNode = null;
		return GetSiteMapNode(1025);
	}

	private SPSiteMapNode GetSiteMapNodeFromSPNode(SPNavigationNode spNode)
	{
		if (spNode == null)
		{
			return null;
		}
		SPSiteMapNode sPSiteMapNode = null;
		string title = spNode.Title;
		if (spNode.Navigation.Web.UIVersion <= 3)
		{
			title = SPHttpUtility.HtmlEncode(title);
		}
		try
		{
			sPSiteMapNode = new SPSiteMapNode(this, Convert.ToString(spNode.Id, CultureInfo.InvariantCulture), spNode.Url, SPHttpUtility.HtmlEncode(spNode.Title), spNode.NumberOfChildren, spNode.Id, spNode.ParentId, spNode.IsDocLib);
		}
		catch (HttpException)
		{
		}
		if (sPSiteMapNode != null)
		{
			sPSiteMapNode.ReadOnly = true;
		}
		return sPSiteMapNode;
	}

	private SPSiteMapNode GetSiteMapNode(int iNodeId)
	{
		SPSiteMapNode result = null;
		if (Web == null)
		{
			return result;
		}
		result = Web.CachedNavigation.GetNode(this, iNodeId);
		if (result == null)
		{
			result = GetSiteMapNodeFromSPNode(Web.Navigation.GetNodeById(iNodeId));
		}
		return result;
	}

	private SPSiteMapNode GetSiteMapNode(string strNodeId)
	{
		return GetSiteMapNode(Convert.ToInt32(strNodeId, CultureInfo.InvariantCulture));
	}

	private SPSiteMapNode GetSiteMapNode(int iParentId, int index)
	{
		SPSiteMapNode result = null;
		if (Web == null)
		{
			return result;
		}
		result = Web.CachedNavigation.GetChildNode(this, iParentId, index);
		if (result == null)
		{
			result = GetSiteMapNodeFromSPNode(Web.Navigation.GetNodeById(iParentId).Children[index]);
		}
		return result;
	}

	public static bool IsWebSupportedForInlineEdit(SPWeb web)
	{
		if (web != null)
		{
			return ((IList<string>)SupportedWebTemplatesForEdit).Contains(web.WebTemplateConfiguration);
		}
		return false;
	}

	EditableAspMenuState IEditableSiteMapProvider.GetMenuState(string startingNodeKey, int maximumDepth, StringCollection customProperties)
	{
		return GetMenuState(startingNodeKey, maximumDepth);
	}

	protected virtual EditableAspMenuState GetMenuState(string startingNodeKey, int maximumDepth)
	{
		SPSiteMapNode siteMapNode = GetSiteMapNode(startingNodeKey);
		if (siteMapNode == null)
		{
			return null;
		}
		EditableAspMenuState editableAspMenuState = new EditableAspMenuState();
		editableAspMenuState.Version = XmlConvert.ToString(DateTime.UtcNow, XmlDateTimeSerializationMode.Utc);
		editableAspMenuState.StartingNodeKey = Convert.ToString(siteMapNode.Id, CultureInfo.InvariantCulture);
		editableAspMenuState.StartingNodeTitle = siteMapNode.Title;
		editableAspMenuState.SPSitePrefix = Web.Site.ServerRelativeUrl;
		editableAspMenuState.SPWebPrefix = Web.ServerRelativeUrl;
		editableAspMenuState.SimpleUrl = siteMapNode.Url;
		BuildEditableMenuNodeList(editableAspMenuState.Nodes, siteMapNode, maximumDepth);
		return editableAspMenuState;
	}

	private void BuildEditableMenuNodeList(List<EditableAspMenuNode> list, SPSiteMapNode parentNode, int maxDepth = int.MaxValue, int depth = 0)
	{
		if (depth >= maxDepth)
		{
			return;
		}
		foreach (SiteMapNode childNode in parentNode.ChildNodes)
		{
			if (!(childNode is SPSiteMapNode sPSiteMapNode))
			{
				continue;
			}
			EditableAspMenuNode editableAspMenuNode = new EditableAspMenuNode();
			editableAspMenuNode.Key = Convert.ToString(sPSiteMapNode.Id, CultureInfo.InvariantCulture);
			editableAspMenuNode.Title = sPSiteMapNode.Title;
			editableAspMenuNode.SimpleUrl = sPSiteMapNode.Url;
			editableAspMenuNode.NodeType = EditableAspMenuNodeType.SimpleLink;
			switch (sPSiteMapNode.Id)
			{
			case 1033:
				editableAspMenuNode.DisallowAddChildren = true;
				break;
			case -1:
				if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.RecycleBinRedZoneFixes) && SPUtility.ContextCompatibilityLevel >= 15)
				{
					editableAspMenuNode.DisallowAddChildren = true;
					editableAspMenuNode.DisallowChangeParent = true;
					editableAspMenuNode.DisallowDelete = true;
					editableAspMenuNode.DisallowEdit = true;
				}
				break;
			}
			BuildEditableMenuNodeList(editableAspMenuNode.Nodes, sPSiteMapNode, maxDepth, depth + 1);
			list.Add(editableAspMenuNode);
		}
	}

	void IEditableSiteMapProvider.SaveUpdatedMenuState(EditableAspMenuState newState)
	{
		SaveUpdatedMenuState(newState);
	}

	protected virtual void SaveUpdatedMenuState(EditableAspMenuState newState)
	{
		ULS.SendTraceTag(3539596u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Saving updated structured navigation menu.");
		if (newState == null)
		{
			throw new ArgumentNullException("newState");
		}
		int num = Convert.ToInt32(newState.StartingNodeKey, CultureInfo.InvariantCulture);
		if (num < 0)
		{
			throw new ArgumentOutOfRangeException(SPResource.GetString(CultureInfo.CurrentUICulture, "InvalidStartingNodeId"));
		}
		if (ProcessUpdatedNavigationNodes(newState.Nodes, num, bFirstPass: true) | ProcessUpdatedNavigationNodes(newState.Nodes, num, bFirstPass: false))
		{
			Web.CachedNavigation.InitCachedNavigationData();
		}
	}

	public static void ValidateUrl(string url)
	{
		Uri result = null;
		if (string.IsNullOrEmpty(url) || (Uri.TryCreate(url, UriKind.RelativeOrAbsolute, out result) && SPUrlUtility.IsProtocolAllowed(url)))
		{
			return;
		}
		throw new UriFormatException(SPResource.GetString("AlternateUrlInvalidFormat"));
	}

	private bool ProcessUpdatedNavigationNodes(List<EditableAspMenuNode> nodes, int parentNodeId, bool bFirstPass)
	{
		if (parentNodeId < 0)
		{
			return false;
		}
		bool flag = false;
		SPNavigationNode sPNavigationNode = null;
		SPNavigationNodeCollection sPNavigationNodeCollection = null;
		SPNavigationNode nodeById = Web.Navigation.GetNodeById(parentNodeId);
		if (nodeById == null)
		{
			return false;
		}
		sPNavigationNodeCollection = nodeById.Children;
		foreach (EditableAspMenuNode node in nodes)
		{
			int num = Convert.ToInt32(node.Key, CultureInfo.InvariantCulture);
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.RecycleBinRedZoneFixes) && num == -1)
			{
				continue;
			}
			SPNavigationNode sPNavigationNode2 = Web.Navigation.GetNodeById(num);
			string text = SPHttpUtility.HtmlDecode(node.Title);
			string text2 = node.SimpleUrl;
			if (string.IsNullOrEmpty(text2.Trim()))
			{
				text2 = null;
			}
			else if (!node.IsDeleted)
			{
				ValidateUrl(text2);
			}
			if (sPNavigationNode2 != null)
			{
				if (bFirstPass)
				{
					if (!node.IsDeleted)
					{
						bool flag2 = false;
						if (sPNavigationNode2.Title != text)
						{
							sPNavigationNode2.Title = text;
							flag2 = true;
						}
						if (sPNavigationNode2.Url != text2 && node.NodeType == EditableAspMenuNodeType.SimpleLink)
						{
							sPNavigationNode2.Url = text2;
							flag2 = true;
						}
						if (flag2)
						{
							sPNavigationNode2.Update();
							flag = true;
						}
					}
					bool flag3 = false;
					if (sPNavigationNode2.ParentId != parentNodeId)
					{
						flag3 = true;
					}
					else
					{
						int num2 = sPNavigationNodeCollection.GetNodeIndex(sPNavigationNode2) - 1;
						int nodeIndex = sPNavigationNodeCollection.GetNodeIndex(sPNavigationNode);
						if (num2 != nodeIndex)
						{
							flag3 = true;
						}
					}
					if (flag3)
					{
						if (sPNavigationNode != null)
						{
							sPNavigationNode2.Move(sPNavigationNodeCollection, sPNavigationNode);
						}
						else
						{
							sPNavigationNode2.MoveToFirst(sPNavigationNodeCollection);
						}
						flag = true;
					}
				}
				else if (node.IsDeleted)
				{
					sPNavigationNode2.Delete();
					flag = true;
				}
			}
			else
			{
				if (node.IsDeleted || !bFirstPass)
				{
					continue;
				}
				sPNavigationNode2 = new SPNavigationNode(text, text2, isExternal: true);
				if (sPNavigationNode != null)
				{
					sPNavigationNodeCollection.Add(sPNavigationNode2, sPNavigationNode);
				}
				else
				{
					sPNavigationNodeCollection.AddAsFirst(sPNavigationNode2);
				}
				flag = true;
			}
			flag |= ProcessUpdatedNavigationNodes(node.Nodes, sPNavigationNode2.Id, bFirstPass);
			sPNavigationNode = sPNavigationNode2;
		}
		return flag;
	}
}
