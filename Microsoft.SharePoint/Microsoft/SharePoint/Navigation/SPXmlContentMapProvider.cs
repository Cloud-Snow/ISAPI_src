using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Navigation;

/// <summary>Provides methods and properties for implementing an XML-based site map provider for a Windows SharePoint Server site.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPXmlContentMapProvider : XmlSiteMapProvider
{
	private string m_strPathToSiteMapFile;

	private Dictionary<string, string> m_dict;

	private bool m_bPageExceptionsInit;

	private string PathToSiteMapFile
	{
		get
		{
			return m_strPathToSiteMapFile;
		}
		set
		{
			m_strPathToSiteMapFile = value;
		}
	}

	private Dictionary<string, string> PageExceptions
	{
		get
		{
			if (m_dict == null)
			{
				m_dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
			}
			return m_dict;
		}
	}

	private bool PageExceptionsInitialized
	{
		get
		{
			return m_bPageExceptionsInit;
		}
		set
		{
			m_bPageExceptionsInit = value;
		}
	}

	/// <summary>Initialize an instance of the SharePoint <see cref="T:Microsoft.SharePoint.Navigation.SPXmlContentMapProvider" /> object.</summary>
	public SPXmlContentMapProvider()
	{
	}

	/// <summary>Initializes the <see cref="T:Microsoft.SharePoint.Navigation.SPXmlContentMapProvider" /> object and provides resources used to load site-map data from persistent storage.</summary>
	/// <param name="name">The name of the content-map provider to initialize.</param>
	/// <param name="attributes">A <see cref="T:System.Collections.Specialized.NameValueCollection" /> object that contains additional attributes used in initializing the <see cref="T:Microsoft.SharePoint.Navigation.SPXmlContentMapProvider" />. These attributes are read from the content-map provider configuration in the Web.config file.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Initialize(string name, NameValueCollection attributes)
	{
		if (attributes != null)
		{
			PathToSiteMapFile = attributes["siteMapFile"];
		}
		base.Initialize(name, attributes);
	}

	/// <summary>Loads the site map information from an XML file and builds it in memory.</summary>
	/// <exception cref="ConfigurationException">Error loading web configuration file.</exception>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode BuildSiteMap()
	{
		SiteMapNode result = base.BuildSiteMap();
		LoadUrlParameterList();
		return result;
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object that represents the page at the specified URL.</summary>
	/// <returns>A <see cref="T:System.Web.SiteMapNode" /> that represents the page identified by <paramref name="rawURL" />.  If no corresponding SiteMapNode is found, or if security trimming is enabled and the node cannot be returned for the current user, then the method returns a null reference. (Nothing in Visual Basic).</returns>
	/// <param name="rawUrl">A URL that identifies the page for which to retrieve a <see cref="T:System.Web.SiteMapNode" />.</param>
	/// <exception cref="ArgumentNullException">A required <see cref="T:System.String" /> value is null.</exception>
	/// <exception cref="InvalidOperationException">Error occurred while retrieving the <see cref="T:System.Web.SiteMapNode" /> object.</exception>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNode(string rawUrl)
	{
		if (rawUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (DeltaPage.IsRenderingDelta(HttpContext.Current))
		{
			rawUrl = DeltaPage.RemoveDeltaQueryParameters(rawUrl);
		}
		SiteMapNode siteMapNode = null;
		try
		{
			siteMapNode = base.FindSiteMapNode(rawUrl);
			if (siteMapNode == null)
			{
				siteMapNode = FindSiteMapNodeWithSourceParam(rawUrl);
			}
			if (siteMapNode == null)
			{
				siteMapNode = FindSiteMapNodeWithScopeParam(rawUrl);
			}
		}
		catch (InvalidOperationException)
		{
			try
			{
				using (SecurityContext.RevertToSelf())
				{
					siteMapNode = base.FindSiteMapNode(rawUrl);
					if (siteMapNode == null)
					{
						siteMapNode = FindSiteMapNodeWithScopeParam(rawUrl);
					}
				}
			}
			catch
			{
			}
		}
		return siteMapNode;
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object that represents the currently requested page using the specified <see cref="T:System.Web.HttpContext" /> object.</summary>
	/// <returns>A <see cref="T:System.Web.SiteMapNode" /> that represents the currently requested page.</returns>
	/// <param name="context">The <see cref="T:System.Web.HttpContext" /> used to match node information with the URL of the requested page.</param>
	/// <exception cref="ArgumentNullException">
	///   <see cref="T:System.Web.HttpContext" /> object is null.</exception>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNode(HttpContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException();
		}
		SiteMapNode siteMapNode = base.FindSiteMapNode(context);
		SPContext current = SPContext.Current;
		current.SiteMapNode = siteMapNode;
		return siteMapNode;
	}

	/// <summary>Retrieves a <see cref="T:System.Web.SiteMapNode" /> object based on a specified key.</summary>
	/// <returns>A <see cref="T:System.Web.SiteMapNode" /> that represents the page identified by key.  If no corresponding <see cref="T:System.Web.SiteMapNode" /> is found, a null reference (Nothing in Visual Basic) is returned.  The default is a null reference (Nothing in Visual Basic).</returns>
	/// <param name="key">A lookup key with which a <see cref="T:System.Web.SiteMapNode" /> is created.</param>
	/// <exception cref="ArgumentNullException">A required <see cref="T:System.String" /> value is null.</exception>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode FindSiteMapNodeFromKey(string key)
	{
		if (key == null)
		{
			throw new ArgumentNullException();
		}
		return base.FindSiteMapNodeFromKey(key);
	}

	private SiteMapNode FindSiteMapNodeWithSourceParam(string rawUrl)
	{
		SiteMapNode result = null;
		if (SPUtility.LocateUrlKeyValue(rawUrl, "Source", out var _, out var _))
		{
			string rawUrl2 = SPUtility.RemoveUrlKey(rawUrl, "Source");
			result = base.FindSiteMapNode(rawUrl2);
		}
		return result;
	}

	private SiteMapNode FindSiteMapNodeWithScopeParam(string rawUrl)
	{
		SiteMapNode result = null;
		string text = null;
		bool flag = false;
		SPContext current = SPContext.Current;
		int start;
		int ndx;
		if (current.Item != null)
		{
			flag = true;
		}
		else if (SPUtility.LocateUrlKeyValue(rawUrl, "RootFolder", out start, out ndx))
		{
			flag = true;
		}
		if (flag)
		{
			text = SPUtility.MakeUrlWithKeyValue(rawUrl, "Item", "1");
		}
		else if (current.List != null)
		{
			text = SPUtility.MakeUrlWithKeyValue(rawUrl, "List", "1");
		}
		else if (current.Web != null)
		{
			text = SPUtility.MakeUrlWithKeyValue(rawUrl, "Web", "1");
		}
		if (!string.IsNullOrEmpty(text))
		{
			result = base.FindSiteMapNode(text);
		}
		return result;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNodeCollection GetChildNodes(SiteMapNode node)
	{
		SiteMapNodeCollection childNodes = base.GetChildNodes(node);
		SiteMapNodeCollection siteMapNodeCollection = new SiteMapNodeCollection(childNodes.Count);
		SPContext current = SPContext.Current;
		foreach (SiteMapNode item in childNodes)
		{
			string text = RebaseNodeUrl(current, item);
			if (string.IsNullOrEmpty(text))
			{
				text = item.Url;
			}
			SiteMapNode value = CloneNodeWithUrl(item, text);
			siteMapNodeCollection.Add(value);
		}
		return siteMapNodeCollection;
	}

	/// <summary>Retrieves the parent node of a specified <see cref="T:System.Web.SiteMapNode" /> object.</summary>
	/// <returns>A <see cref="T:System.Web.SiteMapNode" /> object that represents the parent of node.</returns>
	/// <param name="node">
	///   <see cref="T:System.Web.SiteMapNode" /> object for which to retrieve the parent node.</param>
	/// <exception cref="ArgumentNullException">
	///   <see cref="T: System.Web.SiteMapNode" /> parameter is null.</exception>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override SiteMapNode GetParentNode(SiteMapNode node)
	{
		if (node == null)
		{
			throw new ArgumentNullException();
		}
		SiteMapNode siteMapNode = base.GetParentNode(node);
		if (siteMapNode.Url == "/")
		{
			SPContentMapProvider sPContentMapProvider = (SPContentMapProvider)SiteMap.Providers["SPContentMapProvider"];
			if (sPContentMapProvider != null)
			{
				SiteMapNode siteMapNode2 = sPContentMapProvider.CreateContextNode(SPContext.Current, bIncludeForm: false);
				if (siteMapNode2 != null)
				{
					siteMapNode = siteMapNode2;
				}
			}
		}
		else
		{
			SPContext current = SPContext.Current;
			string url = siteMapNode.Url;
			HttpContext httpRequestContext = current.HttpRequestContext;
			if (httpRequestContext != null && PageExceptions.TryGetValue(url, out var value))
			{
				int num = url.IndexOf('?');
				if (num < 0)
				{
					num = url.IndexOf('#');
				}
				if (num < 0)
				{
					num = url.Length;
				}
				string serverRelativeUrl = current.Web.ServerRelativeUrl;
				StringBuilder stringBuilder;
				if (serverRelativeUrl == "/")
				{
					stringBuilder = new StringBuilder(url, 0, num, url.Length);
				}
				else
				{
					stringBuilder = new StringBuilder(serverRelativeUrl);
					stringBuilder.Append(url, 0, num);
				}
				char value2 = '?';
				string[] array = value.Split(',');
				string[] array2 = array;
				foreach (string text in array2)
				{
					string text2 = SPRequestParameterUtility.GetValue<string>(httpRequestContext.Request, text);
					if (string.IsNullOrEmpty(text2) && current.List != null && text == "List")
					{
						text2 = current.List.InternalName;
					}
					if (!string.IsNullOrEmpty(text2))
					{
						stringBuilder.Append(value2);
						stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text));
						stringBuilder.Append('=');
						stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(text2));
						value2 = '&';
					}
				}
				string urlNodeNew = stringBuilder.ToString();
				SiteMapNode siteMapNode3 = CloneNodeWithUrl(siteMapNode, urlNodeNew);
				siteMapNode = siteMapNode3;
			}
			else
			{
				string text3 = RebaseNodeUrl(current, siteMapNode);
				if (text3 != null)
				{
					SiteMapNode siteMapNode4 = CloneNodeWithUrl(siteMapNode, text3);
					siteMapNode = siteMapNode4;
				}
			}
		}
		return siteMapNode;
	}

	/// <summary>Removes all elements in the collections of child and parent site map nodes and site map providers that the <see cref="T:Microsoft.SharePoint.Navigation.SPXmlContentMapProvider" /> object internally tracks as part of its state.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Clear()
	{
		PageExceptions.Clear();
		PageExceptionsInitialized = false;
		base.Clear();
	}

	private string RebaseNodeUrl(SPContext spContext, SiteMapNode node)
	{
		string result = null;
		string serverRelativeUrl = spContext.Web.ServerRelativeUrl;
		if (serverRelativeUrl != "/")
		{
			StringBuilder stringBuilder = new StringBuilder(serverRelativeUrl);
			stringBuilder.Append(node.Url);
			result = stringBuilder.ToString();
		}
		return result;
	}

	private SiteMapNode CloneNodeWithUrl(SiteMapNode node, string urlNodeNew)
	{
		SiteMapNode siteMapNode = node.Clone();
		siteMapNode.Url = urlNodeNew;
		siteMapNode.ReadOnly = true;
		return siteMapNode;
	}

	private void LoadUrlParameterList()
	{
		if (PageExceptionsInitialized)
		{
			return;
		}
		using (SPInitializeOnceLock.AcquireWriterLock())
		{
			if (PageExceptionsInitialized)
			{
				return;
			}
			string strPath = PathToSiteMapFile;
			if (string.IsNullOrEmpty(strPath))
			{
				PageExceptionsInitialized = true;
				return;
			}
			strPath = (strPath.StartsWith("/") ? strPath : ("/" + strPath));
			strPath = HttpContext.Current.Server.MapPath(strPath);
			XmlDocument xmlDoc = new XmlDocument();
			SecurityContext.RunAsProcess(delegate
			{
				xmlDoc.Load(strPath);
			});
			XmlNodeList xmlNodeList = xmlDoc.SelectNodes("//siteMapNode");
			foreach (XmlNode item in xmlNodeList)
			{
				XmlAttribute xmlAttribute = item.Attributes["requiredParameters"];
				if (xmlAttribute != null && !string.IsNullOrEmpty(xmlAttribute.Value))
				{
					XmlAttribute xmlAttribute2 = item.Attributes["url"];
					if (xmlAttribute2 != null && !string.IsNullOrEmpty(xmlAttribute2.Value))
					{
						AddPageParameters(xmlAttribute2.Value, xmlAttribute.Value);
					}
				}
			}
			PageExceptionsInitialized = true;
		}
	}

	private void AddPageParameters(string strPage, string strParameters)
	{
		try
		{
			PageExceptions.Add(strPage, strParameters);
		}
		catch (ArgumentException)
		{
		}
	}
}
