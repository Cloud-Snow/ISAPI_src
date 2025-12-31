using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the initial properties of the workflow instance as it starts, such as the user who added the workflow, and the list and item to which the workflow was added.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.UnsupportedExternalType, ExcludeInterface = typeof(ISerializable))]
[SubsetCallableType]
public class SPWorkflowActivationProperties : SPAutoSerializingObject, ISerializable, IDisposable
{
	[Persisted]
	private string m_associationData;

	[Persisted]
	private string m_initiationData;

	[Persisted]
	private Guid m_webId;

	[Persisted]
	private Guid m_siteId;

	[Persisted]
	private string m_originator;

	[Persisted]
	private string m_originatorEmail;

	[Persisted]
	private int m_itemId = -1;

	[Persisted]
	private Guid m_listId;

	[Persisted]
	private Guid m_itemGuid;

	[Persisted]
	private Guid m_taskListId;

	[Persisted]
	private string m_templateName;

	[Persisted]
	private Guid m_workflowId;

	[Persisted]
	private string m_siteUrl;

	[Persisted]
	private string m_webUrl;

	[Persisted]
	private string m_listUrl;

	[Persisted]
	private string m_itemUrl;

	[Persisted]
	private Guid m_histListId;

	[Persisted]
	private string m_histListUrl;

	[Persisted]
	private string m_taskListUrl;

	[NonSerialized]
	private SPSite m_site;

	[NonSerialized]
	private bool m_createdSite;

	[NonSerialized]
	private SPWeb m_web;

	private bool m_createdWeb;

	[NonSerialized]
	private SPList m_list;

	[NonSerialized]
	private SPListItem m_item;

	[NonSerialized]
	private SPList m_histList;

	[NonSerialized]
	private SPList m_taskList;

	[NonSerialized]
	private SPWorkflow m_workflow;

	[NonSerialized]
	private SPUser m_originatorUser;

	[NonSerialized]
	private object m_context;

	private bool SuperUserWorkflow
	{
		get
		{
			if (m_workflow != null)
			{
				if (!m_workflow.ParentWeb.Site.AdministratorOperationMode)
				{
					if (m_workflow.ParentWeb.CurrentUser != null)
					{
						return m_workflow.ParentWeb.CurrentUser.ID == 1073741823;
					}
					return false;
				}
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the name of the workflow association from which the workflow instance was created.</summary>
	/// <returns>A String that represents the template name.</returns>
	public string TemplateName => m_templateName;

	/// <summary>Gets the association data passed to the workflow instance.</summary>
	/// <returns>A String that represents the association data.</returns>
	public string AssociationData
	{
		get
		{
			return m_associationData;
		}
		internal set
		{
			m_associationData = value;
		}
	}

	/// <summary>Gets the initiation data passed to the workflow instance.</summary>
	/// <returns>A String that represents the initiation data.</returns>
	public string InitiationData
	{
		get
		{
			return m_initiationData;
		}
		internal set
		{
			m_initiationData = value;
		}
	}

	/// <summary>Gets the ID of the SharePoint site on which the workflow instance is located.</summary>
	/// <returns>A Guid that represents the SharePoint site ID.</returns>
	public Guid WebId => m_webId;

	/// <summary>Gets the ID of the site collection on which the workflow instance is located.</summary>
	/// <returns>A Guid that represents the site collection ID.</returns>
	public Guid SiteId => m_siteId;

	/// <summary>Gets the ID of the list that contains the list item on which the workflow instance is running.</summary>
	/// <returns>A Guid that represents the list ID.</returns>
	public Guid ListId => m_listId;

	/// <summary>Gets the ID of the list on which workflow tasks for this workflow instance are created.</summary>
	/// <returns>A Guid that represents the task list ID.</returns>
	public Guid TaskListId => m_taskListId;

	/// <summary>Gets the user name of the user who initiated the workflow instance.</summary>
	/// <returns>A String that represents the user name.</returns>
	public string Originator => m_originator;

	/// <summary>Gets the e-mail address of the user who initiated the workflow instance.</summary>
	/// <returns>A String that represents the user e-mail address.</returns>
	public string OriginatorEmail => m_originatorEmail;

	/// <summary>Gets the ID of the list item on which the workflow instance is running.</summary>
	/// <returns>A Guid that represents the ID of the list item.</returns>
	public int ItemId => m_itemId;

	/// <summary>Gets ID of the workflow instance.</summary>
	/// <returns>A Guid that represents the workflow ID.</returns>
	public Guid WorkflowId => m_workflowId;

	/// <summary>Gets the URL of the list item on which the workflow instance is running.</summary>
	/// <returns>A String that represents the list item URL.</returns>
	public string ItemUrl => m_itemUrl;

	/// <summary>Gets the URL of the list that contains the list item on which the workflow instance is running.</summary>
	/// <returns>A String that represents the list URL.</returns>
	public string ListUrl => m_listUrl;

	/// <summary>Gets URL of the site collection on which the workflow instance is located.</summary>
	/// <returns>A String that represents the site collection URL.</returns>
	public string SiteUrl => m_siteUrl;

	/// <summary>Gets the URL of the SharePoint site on which the workflow instance is located.</summary>
	/// <returns>A String that represents the SharePoint site URL.</returns>
	public string WebUrl => m_webUrl;

	/// <summary>Gets the ID of the list to which workflow history events are logged for the workflow.</summary>
	/// <returns>A Guid that represents the history list ID.</returns>
	public Guid HistoryListId => m_histListId;

	/// <summary>Gets the URL of the list to which workflow history events are logged for the workflow.</summary>
	/// <returns>A String that represents the history list URL.</returns>
	public string HistoryListUrl => m_histListUrl;

	/// <summary>Gets the URL of the list on which workflow tasks for this workflow instance are created.</summary>
	/// <returns>A String that represents the task list URL.</returns>
	public string TaskListUrl => m_taskListUrl;

	/// <summary>Gets the site collection on which the workflow instance is located.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site collection.</returns>
	public SPSite Site
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_site == null)
			{
				if (SuperUserWorkflow)
				{
					m_site = Workflow.ParentWeb.Site;
				}
				else
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						m_site = new SPSite(WebUrl);
					});
					m_createdSite = true;
				}
			}
			return m_site;
		}
	}

	/// <summary>Gets the SharePoint site on which the workflow instance is located.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the SharePoint site.</returns>
	public SPWeb Web
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_web == null)
			{
				if (SuperUserWorkflow)
				{
					m_web = Workflow.ParentWeb;
				}
				else
				{
					m_web = Site.OpenWeb();
					m_createdWeb = true;
				}
			}
			return m_web;
		}
	}

	/// <summary>Gets the list that contains the list item on which the workflow instance is running.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	public SPList List
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_list == null && ListId != Guid.Empty)
			{
				if (SuperUserWorkflow)
				{
					m_list = Workflow.ParentList;
				}
				else
				{
					try
					{
						m_list = Web.Lists[ListId];
					}
					catch
					{
						m_list = Web.GetList(ListUrl);
						m_listId = m_list.ID;
					}
				}
			}
			return m_list;
		}
	}

	/// <summary>Gets the list item on which the workflow instance is running.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item.</returns>
	public SPListItem Item
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_item == null && ItemId != -1)
			{
				if (SuperUserWorkflow)
				{
					m_item = Workflow.ParentItem;
				}
				else
				{
					try
					{
						m_item = List.GetItemById(ItemId);
					}
					catch
					{
						m_item = Web.GetListItem(Web.GetServerRelativeUrlFromUrl(ItemUrl));
						m_itemId = m_item.ID;
					}
				}
			}
			return m_item;
		}
	}

	/// <summary>Gets the list to which workflow history events are logged for the workflow.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the history list.</returns>
	public SPList HistoryList
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_histList == null && HistoryListId != Guid.Empty)
			{
				if (SuperUserWorkflow)
				{
					m_histList = Workflow.HistoryList;
				}
				else
				{
					try
					{
						m_histList = Web.Lists[HistoryListId];
					}
					catch
					{
						if (HistoryListUrl != null)
						{
							m_histList = Web.GetList(HistoryListUrl);
							m_histListId = m_histList.ID;
						}
					}
				}
			}
			return m_histList;
		}
	}

	/// <summary>Gets the list on which workflow tasks for this workflow instance are created.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the task list.</returns>
	public SPList TaskList
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_taskList == null && TaskListId != Guid.Empty)
			{
				if (SuperUserWorkflow)
				{
					m_taskList = Workflow.TaskList;
				}
				else
				{
					try
					{
						m_taskList = Web.Lists[TaskListId];
					}
					catch
					{
						if (TaskListUrl != null)
						{
							m_taskList = Web.GetList(TaskListUrl);
							m_taskListId = m_taskList.ID;
						}
					}
				}
			}
			return m_taskList;
		}
	}

	/// <summary>Gets the workflow instance.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflow" /> object that represents the workflow instance.</returns>
	public SPWorkflow Workflow
	{
		[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
		get
		{
			if (m_workflow == null)
			{
				m_workflow = new SPWorkflow(Web, WorkflowId);
			}
			return m_workflow;
		}
	}

	/// <summary>Gets the user who initiated the workflow instance.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user.</returns>
	public SPUser OriginatorUser
	{
		get
		{
			if (m_originatorUser == null)
			{
				if (m_workflow != null)
				{
					m_originatorUser = m_workflow.AuthorUser;
				}
				else
				{
					m_originatorUser = Web.SiteUsers.GetByLoginNoThrow(Originator);
				}
			}
			return m_originatorUser;
		}
	}

	public object Context
	{
		get
		{
			if (m_context != null)
			{
				return m_context;
			}
			if (m_workflow != null)
			{
				m_context = m_workflow.Context;
			}
			return m_context;
		}
	}

	public SPWorkflowActivationProperties()
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	protected SPWorkflowActivationProperties(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		m_workflow = SPGlobal.WorkflowManager.FetchRunningInstance(m_workflowId);
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.Demand, Flags = SecurityPermissionFlag.SerializationFormatter)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
	}

	internal SPWorkflowActivationProperties(SPWorkflow workflow, string initiationData, object context)
	{
		m_workflow = workflow;
		if (!SuperUserWorkflow)
		{
			throw new ArgumentException();
		}
		m_associationData = workflow.ParentAssociation.AssociationData;
		m_initiationData = initiationData;
		m_context = context;
		m_workflowId = Workflow.InstanceId;
		m_itemId = m_workflow.ItemId;
		m_listId = m_workflow.ListId;
		m_taskListId = Workflow.TaskListId;
		m_histListId = Workflow.HistoryListId;
		m_templateName = Workflow.ParentAssociation.Name;
		m_itemGuid = m_workflow.ItemGuid;
		m_webId = Web.ID;
		m_siteId = Site.ID;
		m_originator = OriginatorUser.LoginName;
		m_originatorEmail = OriginatorUser.Email;
		m_siteUrl = Site.Url;
		m_webUrl = Web.Url;
		m_itemUrl = ((Item == null) ? null : Item.Url);
		m_listUrl = ((List == null) ? null : List.RootFolderUrl);
		m_histListUrl = ((HistoryList == null) ? null : HistoryList.RootFolderUrl);
		m_taskListUrl = ((TaskList == null) ? null : TaskList.RootFolderUrl);
	}

	public void Dispose()
	{
		if (m_createdWeb && m_web != null)
		{
			m_web.Dispose();
		}
		m_web = null;
		if (m_createdSite && m_site != null)
		{
			m_site.Dispose();
		}
		m_site = null;
		GC.SuppressFinalize(this);
	}
}
