using System;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Navigation;

/// <summary>Serves as a wrapper class for navigation-related operations at the site collection level. The SPNavigation object is available as a property value (<see cref="P:Microsoft.SharePoint.SPWeb.Navigation" />) on the <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</summary>
[ClientCallableType(Name = "Navigation", ServerTypeId = "{d6aa87a7-71b3-4bbe-bca7-00ab1bd7d37f}", SampleUrl = "{apiroot}/web/navigation")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPNavigation
{
	internal const int ROOTNODE_ID = 0;

	internal const int HOMENODE_ID = 1000;

	internal const int TOPNAVNODE_ID = 1002;

	internal const int QUICKLAUNCHNODE_ID = 1025;

	internal const int SITESCATEGORYNODE_ID = 1026;

	internal const int RECENTNODE_ID = 1033;

	internal const int SITEHOMENODE_ID = 1031;

	internal const int SEARCHNODE_ID = 1040;

	internal const int STATICNODE_ID = -1;

	private SPWeb m_Web;

	private SPNavigationNode m_TopNavigationNode;

	private SPNavigationNode m_QuickLaunchNode;

	private SPNavigationNode m_SearchNode;

	private bool m_bTopNavInit;

	/// <summary>Gets an <see cref="T:Microsoft.SharePoint.SPWeb" /> object representing the Web site.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</returns>
	public SPWeb Web => m_Web;

	/// <summary>Gets a node as an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object that represents the site home page.</summary>
	/// <returns>Returns an instance of <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> that represents the home page.</returns>
	public SPNavigationNode Home => GetNodeById(1000);

	/// <summary>Gets the child nodes of the top-level navigation node as an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object that represents node children of the top-level navigation node.</returns>
	public SPNavigationNodeCollection GlobalNodes
	{
		get
		{
			SPNavigationNode sPNavigationNode = new SPNavigationNode(0, this);
			return sPNavigationNode.Children;
		}
	}

	/// <summary>Gets an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object that contains the nodes that correspond with links in the top navigation bar of the site.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object. Returns null if the top navigation area is defined in a different site, or if the top navigation bar node collection has been deleted.</returns>
	[ClientCallable]
	public SPNavigationNodeCollection TopNavigationBar
	{
		get
		{
			if (m_TopNavigationNode == null && !m_bTopNavInit)
			{
				m_TopNavigationNode = GetNodeById(1002);
				m_bTopNavInit = true;
			}
			if (m_TopNavigationNode != null)
			{
				return m_TopNavigationNode.Children;
			}
			return null;
		}
	}

	/// <summary>Gets an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object that contains the nodes that are exposed in the Quick Launch area of the site.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNodeCollection" /> object.</returns>
	[ClientCallable]
	public SPNavigationNodeCollection QuickLaunch
	{
		get
		{
			if (m_QuickLaunchNode == null)
			{
				m_QuickLaunchNode = GetNodeById(1025);
			}
			if (m_QuickLaunchNode != null)
			{
				return m_QuickLaunchNode.Children;
			}
			return null;
		}
	}

	public SPNavigationNodeCollection SearchNav
	{
		get
		{
			if (m_SearchNode == null)
			{
				m_SearchNode = GetNodeById(1040);
			}
			if (m_SearchNode != null)
			{
				return m_SearchNode.Children;
			}
			return null;
		}
	}

	/// <summary>Gets or sets a Boolean value specifying whether the Web site inherits navigation.</summary>
	/// <returns>Returns true if the Web site inherits navigation; otherwise returns false.</returns>
	[ClientCallable]
	public bool UseShared
	{
		get
		{
			return m_Web.NavParentWebId != Guid.Empty;
		}
		set
		{
			using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.SetWebNavigationUseShared, m_Web))
			{
				if (value && m_Web.IsRootWeb)
				{
					throw new SPException(SPResource.GetString("RootWebCannotInheritNav"));
				}
				if (TopNavigationBar != null && value && value)
				{
					for (int num = TopNavigationBar.Count - 1; num >= 0; num--)
					{
						TopNavigationBar[num].Delete();
					}
					m_TopNavigationNode = null;
				}
				SqlSession sqlSession = m_Web.Site.ContentDatabase.SqlSession;
				SqlParameter NavParentWebId;
				using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetWebNavStructInheritance(m_Web.Site.ID, m_Web.ID, value, out NavParentWebId);
				sqlSession.ExecuteNonQuery(sPSqlCommand);
				if (sPSqlCommand.ReturnValue != 0)
				{
					return;
				}
				if (NavParentWebId.Value != DBNull.Value)
				{
					m_Web.NavParentWebId = (Guid)NavParentWebId.Value;
				}
				else
				{
					m_Web.NavParentWebId = Guid.Empty;
				}
				if (!value && TopNavigationBar != null && TopNavigationBar.Count == 0)
				{
					string strNodeTitle = SPResource.GetString("NavLinkHome");
					SPNavigationNode node = CreateHomeNode(strNodeTitle);
					try
					{
						TopNavigationBar.AddAsLast(node);
						return;
					}
					catch (SPException)
					{
						return;
					}
				}
			}
		}
	}

	internal SPNavigation(SPWeb web)
	{
		m_Web = web;
	}

	/// <summary>Gets the navigation node (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) by using an integer identifier.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object.</returns>
	/// <param name="id">Integer representing an identification number for the navigation node.</param>
	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read)]
	public SPNavigationNode GetNodeById(int id)
	{
		if (id == 0)
		{
			return null;
		}
		try
		{
			return new SPNavigationNode(id, this);
		}
		catch (SPException)
		{
			return null;
		}
	}

	/// <summary>Gets a navigation node object (<see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" />) by using the URL of the node.</summary>
	/// <returns>Returns an <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object.</returns>
	/// <param name="url">The URL of the node corresponding to the <see cref="T:Microsoft.SharePoint.Navigation.SPNavigationNode" /> object.</param>
	public SPNavigationNode GetNodeByUrl(string url)
	{
		try
		{
			return new SPNavigationNode(url, this);
		}
		catch (SPException)
		{
			return null;
		}
	}

	internal SPNavigationNode CreateHomeNode(string strNodeTitle)
	{
		if (Web == null)
		{
			return null;
		}
		SPNavigationNode sPNavigationNode = null;
		string text = null;
		if (string.IsNullOrEmpty(strNodeTitle))
		{
			strNodeTitle = Web.Title;
		}
		text = Web.ServerRelativeUrl;
		return new SPNavigationNode(strNodeTitle, text);
	}

	internal SPNavigationNode AddToQuickLaunchInternal(SPNavigationNode node, int iParentId)
	{
		int iPreviousNodeId = ((iParentId == 1033) ? (-1) : (-2));
		node.Navigation = this;
		node.AddInternal(iPreviousNodeId, iParentId, bAddToQuickLaunch: true, bAddToSearchNav: false);
		return node;
	}

	public SPNavigationNode AddToQuickLaunch(SPNavigationNode node, SPQuickLaunchHeading heading)
	{
		return AddToQuickLaunchInternal(node, (int)heading);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPNavigationNode AddToSearchNav(SPNavigationNode node)
	{
		node.Navigation = this;
		node.AddInternal(-2, 1040, bAddToQuickLaunch: false, bAddToSearchNav: true);
		return node;
	}
}
