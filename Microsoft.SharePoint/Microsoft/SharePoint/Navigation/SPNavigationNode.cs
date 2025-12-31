using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Navigation;

/// <summary>This object represents the URL to a specific navigation node in an arbitrary hierarchy and provides methods for manipulating the position of the node and properties for setting node characteristics.</summary>
[ClientCallableType(Name = "NavigationNode", ServerTypeId = "{cd5d6053-7ffd-41ac-bf36-7b856320a122}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", EntityKeyPropertyNames = "Id", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/web/navigation/getnodebyid({navigationnodeid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPNavigationNode
{
	private string m_strTitle = "";

	private string m_strTitleResource;

	private SPUserResource m_TitleResource;

	private bool m_bIsExternal;

	private int m_iId;

	private int m_iParentId;

	private SPNavigation m_Navigation;

	private string m_Url = "";

	private SPNavigationNodeCollection m_Children;

	private int m_iNumChildren;

	private DateTime m_dtParented;

	private object m_PropertyArray;

	private Hashtable m_htProperties;

	private Guid m_gScopeId;

	private SPObjectType m_iTargetParentObjectType;

	/// <summary>Gets or sets the string used as the anchor text for the node navigation link.</summary>
	/// <returns>Returns a string representing the display name that serves as anchor text.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 256)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Title
	{
		get
		{
			if (CultureInfo.CurrentUICulture.LCID == Navigation.Web.UICulture.LCID)
			{
				return m_strTitle;
			}
			return TitleResource.Value;
		}
		set
		{
			if (!SPUtility.StsCompareStrings(Title, value))
			{
				TitleResource.Value = value;
			}
			if (CultureInfo.CurrentUICulture.LCID == Navigation.Web.UICulture.LCID)
			{
				m_strTitle = value;
			}
		}
	}

	public SPUserResource TitleResource
	{
		get
		{
			if (m_TitleResource == null)
			{
				if (CultureInfo.CurrentUICulture.LCID != Navigation.Web.UICulture.LCID && (string.IsNullOrEmpty(m_strTitleResource) || !m_strTitleResource.StartsWith("$Resources", StringComparison.Ordinal)))
				{
					m_TitleResource = Navigation.Web.UserResources["_NavNode" + Id];
				}
				if (m_TitleResource == null)
				{
					m_TitleResource = new SPUserResource("_NavNode" + Id, m_strTitle, SPResourceType.SingleLine, Navigation.Web, m_strTitleResource, Navigation.Web.UICulture);
				}
				m_TitleResource.Class = SPResourceCategory.NavigationNodeTitle;
			}
			return m_TitleResource;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the navigation node is visible.</summary>
	/// <returns>Returns true if the navigation node is visible; otherwise returns false. The default is true.</returns>
	[ClientCallable]
	public bool IsVisible
	{
		get
		{
			if (Properties.ContainsKey("vti_nonnavpage"))
			{
				if (Properties["vti_nonnavpage"].GetType().Equals(typeof(bool)))
				{
					return (bool)Properties["vti_nonnavpage"];
				}
				if (Properties["vti_nonnavpage"].GetType().Equals(typeof(string)) && bool.TryParse((string)Properties["vti_nonnavpage"], out var result))
				{
					return result;
				}
			}
			return true;
		}
		set
		{
			Properties["vti_nonnavpage"] = value;
		}
	}

	[ClientCallable]
	public bool IsDocLib
	{
		get
		{
			if (Properties.ContainsKey("vti_navisdoclib"))
			{
				if (Properties["vti_navisdoclib"].GetType().Equals(typeof(bool)))
				{
					return (bool)Properties["vti_navisdoclib"];
				}
				if (Properties["vti_navisdoclib"].GetType().Equals(typeof(string)) && bool.TryParse((string)Properties["vti_navisdoclib"], out var result))
				{
					return result;
				}
			}
			return true;
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the navigation node URL corresponds to a page outside the site collection.</summary>
	/// <returns>Returns true if the the navigation node URL points to an external page; otherwise returns false.</returns>
	[ClientCallable]
	public bool IsExternal => m_bIsExternal;

	/// <summary>Gets an integer identifier for the naviagation node.</summary>
	/// <returns>Returns an integer identifier for the node.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public int Id => m_iId;

	internal string CanonicalId => SPObjectFactory.GetNavigationNodeCanonicalId(this);

	/// <summary>Gets an integer identifier of the parent node (<see cref="P:Microsoft.SharePoint.Navigation.SPNavigationNode.Parent" />) in the hierarchy.</summary>
	/// <returns>Returns an <see cref="P:Microsoft.SharePoint.Navigation.SPNavigationNode.Parent" /> object representing the parent node.</returns>
	public int ParentId => m_iParentId;

	/// <summary>Gets a navigation node object instance (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) representing the parent node in the hierarchy.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object instance representing the parent node.</returns>
	public SPNavigationNode Parent => Navigation.GetNodeById(m_iParentId);

	/// <summary>Gets or sets the parent navigation object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigation" />).</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigation" /> object representing the parent navigation object.</returns>
	public SPNavigation Navigation
	{
		get
		{
			return m_Navigation;
		}
		internal set
		{
			m_Navigation = value;
		}
	}

	/// <summary>Gets or sets the URL stored with the navigation node.</summary>
	/// <returns>Returns a string representation of the navigation node URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.RelativeOrAbsoluteUrl)]
	[ClientCallable]
	public string Url
	{
		get
		{
			return m_Url;
		}
		set
		{
			m_Url = DeltaPage.ConvertMDSURLtoRegularURL(value);
		}
	}

	/// <summary>Gets or sets a DateTime value specifying when the node object was last modified.</summary>
	/// <returns>Returns a DateTime value specifying when the node was last modified.</returns>
	public DateTime LastModified
	{
		get
		{
			return m_dtParented;
		}
		internal set
		{
			m_dtParented = value;
		}
	}

	/// <summary>Gets child nodes of the navigation node as an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object representing a collection of child nodes.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPNavigationNodeCollection Children
	{
		get
		{
			if (m_Children == null)
			{
				m_Children = new SPNavigationNodeCollection(Id, NumberOfChildren, Navigation);
			}
			return m_Children;
		}
	}

	internal int NumberOfChildren => m_iNumChildren;

	/// <summary>Gets a hash table that provides name/value pairs representing the node properties.</summary>
	/// <returns>Returns a hash table containing property name/value pairs.</returns>
	public Hashtable Properties
	{
		get
		{
			if (m_htProperties == null)
			{
				m_PropertyArray = Navigation.Web.Request.GetNavigationNodeProperties(Navigation.Web.Url, Id);
				m_htProperties = SPUtility.HashtableFromArray(m_PropertyArray);
			}
			return m_htProperties;
		}
	}

	public Guid TargetSecurityScopeId => m_gScopeId;

	public SPObjectType TargetParentObjectType => m_iTargetParentObjectType;

	/// <summary>Instantiates a new instance of the class that creates a new external node. The constructor specifies the node title, or display name, and URL of the node.</summary>
	/// <param name="title">Name of the node as displayed in the hierarchy tree control. Required.</param>
	/// <param name="url">URL of the node. Required.</param>
	public SPNavigationNode(string title, string url)
	{
		m_strTitle = title;
		Url = url;
	}

	/// <summary>Instantiates a new instance of the class that creates a new node. The constructor specifies the node title, or display name, and URL of the node, and specifies whether the new node is internal or external.</summary>
	/// <param name="title">Name of the node as displayed in the hierarchy tree control. Required.</param>
	/// <param name="url">URL of the node. Required.</param>
	/// <param name="isExternal">Specifies whether the new node is an external node or an internal node. The new node is external if true; the node is internal if false. Required.</param>
	public SPNavigationNode(string title, string url, bool isExternal)
	{
		m_strTitle = title;
		Url = url;
		m_bIsExternal = isExternal;
	}

	public SPNavigationNode(string title, string resxTitleResource, string url)
	{
		m_strTitle = title;
		if (!string.IsNullOrEmpty(resxTitleResource) && resxTitleResource.StartsWith("$Resources", StringComparison.Ordinal))
		{
			m_strTitleResource = resxTitleResource;
		}
		Url = url;
	}

	internal SPNavigationNode(int id, SPNavigation navigation)
	{
		m_Navigation = navigation;
		Navigation.Web.Request.GetNavigationNode(Navigation.Web.Url, 1, ref id, ref m_Url, out m_strTitle, out m_strTitleResource, out m_iParentId, out var pbstrDateModified, out var _, out var pbIsExternal, out m_iNumChildren, out m_gScopeId, out var plParentObjectType);
		m_iId = id;
		m_bIsExternal = pbIsExternal != 0;
		if (plParentObjectType >= 0)
		{
			m_iTargetParentObjectType = (SPObjectType)plParentObjectType;
		}
		m_dtParented = SPUtility.CreateDateTimeFromSqlString(pbstrDateModified);
	}

	internal SPNavigationNode(string strUrl, SPNavigation navigation)
	{
		m_Navigation = navigation;
		Navigation.Web.Request.GetNavigationNode(Navigation.Web.Url, 0, ref m_iId, ref strUrl, out m_strTitle, out m_strTitleResource, out m_iParentId, out var pbstrDateModified, out var _, out var pbIsExternal, out m_iNumChildren, out m_gScopeId, out var plParentObjectType);
		m_Url = strUrl;
		m_bIsExternal = pbIsExternal != 0;
		if (plParentObjectType >= 0)
		{
			m_iTargetParentObjectType = (SPObjectType)plParentObjectType;
		}
		m_dtParented = SPUtility.CreateDateTimeFromSqlString(pbstrDateModified);
	}

	internal SPNavigationNode(int parentId, int index, SPNavigation navigation)
	{
		m_Navigation = navigation;
		Navigation.Web.Request.GetNavigationNodeChild(Navigation.Web.Url, parentId, index, out m_iId, out m_Url, out m_strTitle, out m_strTitleResource, out var pbstrDateModified, out var _, out var pbIsExternal, out m_iNumChildren, out m_gScopeId, out var plParentObjectType);
		m_iParentId = parentId;
		m_bIsExternal = pbIsExternal != 0;
		m_iTargetParentObjectType = (SPObjectType)plParentObjectType;
		m_dtParented = SPUtility.CreateDateTimeFromSqlString(pbstrDateModified);
	}

	/// <summary>Moves the navigation node to the specified collection and to a position in the hierarchy following the specified (<paramref name="previousSibling" />) node.</summary>
	/// <param name="collection">The navigation node collection (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" />) to which the navigation node is moving.</param>
	/// <param name="previousSibling">The node (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) in the new node collection that occupies a position in the hierarchy one previous to the position that the current node will have.</param>
	public void Move(SPNavigationNodeCollection collection, SPNavigationNode previousSibling)
	{
		MoveInternal(collection, previousSibling.Id);
	}

	/// <summary>Moves the navigation node to the specified node collection as the first node in the collection hierarchy.</summary>
	/// <param name="collection">The node collection (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" />) to which the navigation node moves.</param>
	public void MoveToFirst(SPNavigationNodeCollection collection)
	{
		MoveInternal(collection, -1);
	}

	/// <summary>Moves the navigation node to the specified node collection as the last node in the collection hierarchy.</summary>
	/// <param name="collection">The node collection (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" />) to which the navigation node moves.</param>
	public void MoveToLast(SPNavigationNodeCollection collection)
	{
		MoveInternal(collection, -2);
	}

	private void MoveInternal(SPNavigationNodeCollection collection, int iPreviousNodeId)
	{
		if (collection.Navigation.UseShared && collection.ParentId == 1002)
		{
			throw new SPException(SPResource.GetString("CannotUpdateTopNav"));
		}
		Navigation.Web.Request.MoveNavigationNode(Navigation.Web.Url, Id, m_dtParented, collection.ParentId, iPreviousNodeId);
		if (collection.ParentId != m_iParentId)
		{
			m_iParentId = collection.ParentId;
		}
	}

	/// <summary>Updates property changes that have been made to the navigation node.</summary>
	[ClientCallableMethod(ReturnThisObjectState = true)]
	public void Update()
	{
		if (m_htProperties != null)
		{
			SPUtility.UpdateArrayFromHashtable(ref m_PropertyArray, m_htProperties);
		}
		string storeUrl = Url;
		if (storeUrl != null && SPUtility.GetServerRelativeUrlFromUrlNoQueryDecode(Navigation.Web, ref storeUrl))
		{
			Url = storeUrl;
		}
		Navigation.Web.Request.UpdateNavigationNode(Navigation.Web.Url, Id, m_dtParented, m_strTitle, Url, ref m_PropertyArray, out var pbstrDateModified);
		m_dtParented = SPUtility.CreateDateTimeFromSqlString(pbstrDateModified);
		if (m_TitleResource != null)
		{
			m_TitleResource.UpdateInternal();
		}
	}

	/// <summary>Deletes the navigation node.</summary>
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		Navigation.Web.Request.DeleteNavigationNode(Navigation.Web.Url, Id, m_dtParented);
	}

	internal void AddInternal(int iPreviousNodeId, int iParentId, bool bAddToQuickLaunch, bool bAddToSearchNav)
	{
		SPWeb web = Navigation.Web;
		string storeUrl = Url;
		if (storeUrl != null)
		{
			if (SPUtility.IsAbsoluteUrl(storeUrl) && !storeUrl.StartsWith(web.Site.Url, StringComparison.OrdinalIgnoreCase))
			{
				m_bIsExternal = true;
			}
			if (!SPUtility.GetServerRelativeUrlFromUrlNoQueryDecode(Navigation.Web, ref storeUrl))
			{
				m_bIsExternal = true;
			}
		}
		string pbstrDateModified;
		int iId = web.Request.AddNavigationNode(web.Url, m_strTitle, m_strTitleResource, storeUrl, m_bIsExternal ? 1 : 0, iParentId, iPreviousNodeId, bAddToQuickLaunch, bAddToSearchNav, out pbstrDateModified);
		m_iId = iId;
		LastModified = SPUtility.CreateDateTimeFromSqlString(pbstrDateModified);
	}
}
