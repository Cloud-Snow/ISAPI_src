using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Web;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

[Serializable]
public class NavigationNode
{
	public enum DefaultNode
	{
		Everything = 1001,
		People = 1002,
		Conversations = 1003,
		ThisSite = 0
	}

	public int id;

	public string name;

	public string url;

	public string promptString;

	internal static NavigationNode[] CurrentNavigationCollection
	{
		get
		{
			NavigationNode[] result = null;
			SiteMapNode searchRootNode = SearchProvisionUtils.SearchRootNode;
			if (searchRootNode != null && searchRootNode.HasChildNodes)
			{
				SiteMapNodeCollection childNodes = searchRootNode.ChildNodes;
				if (childNodes != null)
				{
					result = childNodes.Cast<SiteMapNode>().Select((SiteMapNode n, int i) => (n != null) ? new NavigationNode(i, Microsoft.Office.Server.Search.WebControls.SearchCommon.ResolveResource(n.Title), n.Url) : null).ToArray();
				}
			}
			else
			{
				List<NavigationNode> list = new List<NavigationNode>(4);
				bool flag = true;
				if (!SPFarm.IsSPO)
				{
					string searchCenterUrl = Microsoft.Office.Server.Search.WebControls.SearchCommon.GetSearchCenterUrl();
					flag = !string.IsNullOrEmpty(searchCenterUrl);
				}
				if (flag)
				{
					list.Add(new NavigationNode(DefaultNode.Everything, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_AllContentText), SPUtility.ConcatUrls("{searchcenterurl}", "results.aspx")));
					if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
					{
						list.Add(new NavigationNode(DefaultNode.People, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.Nav_People), SPUtility.ConcatUrls("{searchcenterurl}", "peopleresults.aspx")));
						if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CanUseSocialFeatures(SPContext.Current))
						{
							list.Add(new NavigationNode(DefaultNode.Conversations, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.Nav_Conversations), SPUtility.ConcatUrls("{searchcenterurl}", "conversationresults.aspx")));
						}
					}
				}
				list.Add(new NavigationNode(DefaultNode.ThisSite, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ThisSite_Label), SPUtility.ConcatUrls(SPUtility.WebRelativeUrlPrefix, SPUtility.ConcatUrls(SPUtility.ContextLayoutsFolder, "osssearchresults.aspx?u={contexturl}"))));
				result = Enumerable.ToArray(list);
			}
			return result;
		}
	}

	public NavigationNode(int id, string name, string url, string promptString)
	{
		this.id = id;
		this.name = name;
		this.url = url;
		this.promptString = promptString;
	}

	public NavigationNode(int id, string name, string url)
		: this(id, name, url, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_QueryPrompString_Template), new object[1] { name }))
	{
	}

	public NavigationNode(DefaultNode defaultNode, string name, string url)
		: this((int)defaultNode, name, url, string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_QueryPrompString_Template), new object[1] { (name != null) ? name.ToLower(CultureInfo.CurrentUICulture) : string.Empty }))
	{
	}
}
