#define DEBUG
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Provides detailed information about a specified workflow instance.</summary>
[Serializable]
public class WorkflowContext : IDisposable
{
	private class CacheRecord
	{
		private SPListItem m_item;

		private bool m_dirty;

		private bool m_isNew;

		private string m_newFileName;

		private Hashtable m_enitityInstanceFieldValues;

		private HybridDictionary m_permissions;

		private bool m_permissionsResetInCache;

		private bool m_hasNewCheckOutType;

		private SPFile.SPCheckOutType m_newCheckOutType;

		public SPListItem Item => m_item;

		public bool Dirty
		{
			get
			{
				return m_dirty;
			}
			set
			{
				m_dirty = value;
			}
		}

		public bool IsNew
		{
			get
			{
				return m_isNew;
			}
			set
			{
				m_isNew = value;
			}
		}

		public string NewFileName
		{
			get
			{
				return m_newFileName;
			}
			set
			{
				m_newFileName = value;
			}
		}

		public HybridDictionary Permissions
		{
			get
			{
				return m_permissions;
			}
			set
			{
				m_permissions = value;
			}
		}

		public bool IsPermissionsResetInCache
		{
			get
			{
				return m_permissionsResetInCache;
			}
			set
			{
				m_permissionsResetInCache = value;
			}
		}

		public IDictionary EntityInstanceFieldValues
		{
			get
			{
				if (null == m_enitityInstanceFieldValues)
				{
					m_enitityInstanceFieldValues = new Hashtable();
				}
				return m_enitityInstanceFieldValues;
			}
		}

		public bool HasNewCheckOutType
		{
			get
			{
				return m_hasNewCheckOutType;
			}
			set
			{
				m_hasNewCheckOutType = value;
			}
		}

		public SPFile.SPCheckOutType CheckOutType
		{
			get
			{
				return m_newCheckOutType;
			}
			set
			{
				m_newCheckOutType = value;
			}
		}

		public CacheRecord(SPListItem item)
		{
			m_item = item;
			m_dirty = false;
			m_isNew = false;
			m_permissions = null;
			m_newFileName = null;
			m_permissionsResetInCache = false;
			m_hasNewCheckOutType = false;
			m_newCheckOutType = SPFile.SPCheckOutType.None;
		}
	}

	private bool m_bInitialized = false;

	private SPWorkflowActivationProperties m_inProps;

	private Guid m_siteId;

	private Guid m_webId;

	private string m_listId;

	private int m_itemId = -1;

	[NonSerialized]
	private List<SPWeb> m_webs = null;

	[NonSerialized]
	private SPUser m_initiatorUser;

	[NonSerialized]
	private IWorkflowWebProvider m_workflowWebProvider;

	private SPWorkflowUserContext m_RunAsUser = SPWorkflowUserContext.Default;

	[NonSerialized]
	private Hashtable _listItemCache;

	[NonSerialized]
	private Hashtable _listItemCacheExternalData;

	public IWorkflowWebProvider WorkflowWebProvider
	{
		get
		{
			return m_workflowWebProvider;
		}
		set
		{
			SPWorkflowUserContext runAsUser = RunAsUser;
			m_workflowWebProvider = value;
			if (RunAsUser != runAsUser)
			{
				RunAsUser = runAsUser;
			}
		}
	}

	/// <summary>The <see cref="SPSite" /> object that is associated with a specified workflow.</summary>
	/// <returns>An SPSite object.</returns>
	public SPSite Site => Web.Site;

	/// <summary>The <see cref="SPWeb" /> that is associated with a specified workflow.</summary>
	/// <returns>An SPWeb object.</returns>
	public SPWeb Web
	{
		get
		{
			if (WorkflowWebProvider == null)
			{
				if (m_webs == null)
				{
					m_webs = new List<SPWeb>();
					for (int i = 0; i < 3; i++)
					{
						m_webs.Add(null);
					}
				}
				if (m_webs[(int)RunAsUser] == null)
				{
					m_webs[(int)RunAsUser] = SPWinOEWSSService.GetWebForWorkflow(m_inProps.Workflow, RunAsUser);
				}
				return m_webs[(int)RunAsUser];
			}
			return WorkflowWebProvider.Web;
		}
	}

	public string ListId
	{
		get
		{
			if (string.IsNullOrEmpty(m_listId) && null != m_inProps)
			{
				m_listId = m_inProps.ListId.ToString();
			}
			return m_listId;
		}
	}

	public int ItemId
	{
		get
		{
			if (m_itemId < 0 && null != m_inProps)
			{
				m_itemId = m_inProps.ItemId;
			}
			return m_itemId;
		}
	}

	internal SPWorkflowUserContext RunAsUser
	{
		get
		{
			if (WorkflowWebProvider != null)
			{
				return WorkflowWebProvider.RunAsUser;
			}
			return m_RunAsUser;
		}
		set
		{
			if (WorkflowWebProvider != null)
			{
				WorkflowWebProvider.RunAsUser = value;
				m_RunAsUser = value;
			}
			else
			{
				m_RunAsUser = value;
			}
		}
	}

	internal SPUser CurrentUser => Web.CurrentUser;

	internal SPSite SUSite
	{
		get
		{
			if (null != m_inProps)
			{
				return m_inProps.Site;
			}
			return null;
		}
	}

	internal SPWeb SUWeb
	{
		get
		{
			if (null != m_inProps)
			{
				return m_inProps.Web;
			}
			return null;
		}
	}

	public Guid WorkflowInstanceId
	{
		get
		{
			if (null != m_inProps)
			{
				return m_inProps.WorkflowId;
			}
			return Guid.Empty;
		}
	}

	public SPUser AssociatorUser
	{
		get
		{
			SPUser result = null;
			if (null != m_inProps)
			{
				try
				{
					SPWorkflowAssociation parentAssociation = m_inProps.Workflow.ParentAssociation;
					if (parentAssociation != null && parentAssociation.ParentWeb != null && null != parentAssociation.ParentWeb.SiteUsers)
					{
						result = parentAssociation.ParentWeb.SiteUsers.GetByID(parentAssociation.Author);
					}
				}
				catch (SPException)
				{
				}
			}
			return result;
		}
	}

	public SPUser InitiatorUser
	{
		get
		{
			if (null == m_initiatorUser && null != m_inProps)
			{
				m_initiatorUser = m_inProps.OriginatorUser;
			}
			return m_initiatorUser;
		}
	}

	public DateTime StartedDateTime
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (null != workflow)
				{
					return DateTime.SpecifyKind(workflow.Created, DateTimeKind.Utc);
				}
			}
			return Helper.MinimumSharePointDate();
		}
	}

	public DateTime LastRunDateTime
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (null != workflow)
				{
					return DateTime.SpecifyKind(workflow.Modified, DateTimeKind.Utc);
				}
			}
			return Helper.MinimumSharePointDate();
		}
	}

	public string AssociationTitle
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (null != workflow)
				{
					return workflow.ParentAssociation.Name;
				}
			}
			return string.Empty;
		}
	}

	public string WorkflowStatusUrl
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (null != workflow)
				{
					return SPUrlUtility.CombineUrl(m_inProps.WebUrl, workflow.StatusUrl);
				}
			}
			return string.Empty;
		}
	}

	public string ItemName
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (null != workflow)
				{
					return workflow.ItemName;
				}
			}
			return string.Empty;
		}
	}

	public bool AllowManual
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (workflow != null && null != workflow.ParentAssociation)
				{
					return workflow.ParentAssociation.AllowManual;
				}
			}
			return false;
		}
	}

	public bool PermissionsManual
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (workflow != null && null != workflow.ParentAssociation)
				{
					return workflow.ParentAssociation.PermissionsManual != SPBasePermissions.EmptyMask;
				}
			}
			return false;
		}
	}

	public bool AutoStartCreate
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (workflow != null && null != workflow.ParentAssociation)
				{
					return workflow.ParentAssociation.AutoStartCreate;
				}
			}
			return false;
		}
	}

	public bool AutoStartChange
	{
		get
		{
			if (null != m_inProps)
			{
				SPWorkflow workflow = m_inProps.Workflow;
				if (workflow != null && null != workflow.ParentAssociation)
				{
					return workflow.ParentAssociation.AutoStartChange;
				}
			}
			return false;
		}
	}

	public bool AllowDefaultContentApproval
	{
		get
		{
			if (null != m_inProps)
			{
				if (Guid.Empty == m_inProps.ListId)
				{
					return false;
				}
				SPWorkflow workflow = m_inProps.Workflow;
				SPWorkflowTemplate sPWorkflowTemplate = null;
				if (workflow != null && null != workflow.ParentAssociation)
				{
					sPWorkflowTemplate = workflow.ParentAssociation.BaseTemplate;
				}
				SPList sPList = Web.Lists[m_inProps.ListId];
				if (sPList != null && sPWorkflowTemplate != null && sPWorkflowTemplate.AllowDefaultContentApproval)
				{
					return workflow.ParentAssociation.Id == sPList.DefaultContentApprovalWorkflowId;
				}
			}
			return false;
		}
	}

	public string TaskListGuid
	{
		get
		{
			if (null != m_inProps)
			{
				return m_inProps.TaskListId.ToString("B", CultureInfo.InvariantCulture);
			}
			return string.Empty;
		}
	}

	public string CurrentWebUrl
	{
		get
		{
			if (null != m_inProps)
			{
				return m_inProps.WebUrl;
			}
			return string.Empty;
		}
	}

	public string CurrentItemUrl
	{
		get
		{
			try
			{
				return m_inProps.Workflow.FieldUrlValueForParentItem.Url;
			}
			catch (NullReferenceException)
			{
			}
			return string.Empty;
		}
	}

	/// <summary>Initializes a new instance of the WorkflowContext class.</summary>
	public WorkflowContext()
	{
	}

	/// <summary>Initializes the <see cref="WorkflowContext" /> with the values that are found in the specified SPWorkflowActivationProperties object.</summary>
	/// <param name="inProps">Properties of a workflow instance.</param>
	public void Initialize(SPWorkflowActivationProperties inProps)
	{
		Initialize(inProps, null);
	}

	public void Initialize(SPWorkflowActivationProperties inProps, IWorkflowWebProvider inWorkflowWebProvider)
	{
		if (!m_bInitialized)
		{
			m_bInitialized = true;
			m_inProps = inProps;
			m_siteId = inProps.SiteId;
			m_webId = inProps.WebId;
		}
		WorkflowWebProvider = inWorkflowWebProvider;
	}

	/// <summary>Disposes of the Windows SharePoint Services 3.0 objects that were created by the workflow.</summary>
	public void Dispose()
	{
		if (WorkflowWebProvider == null && m_webs != null)
		{
			for (int i = 0; i < m_webs.Count; i++)
			{
				if (m_webs[i] != null)
				{
					m_webs[i].Site.Close();
				}
			}
		}
		m_webs = null;
		if (null != m_inProps)
		{
			m_inProps.Dispose();
		}
		GC.SuppressFinalize(this);
	}

	private Hashtable ListItemCache(SPList list)
	{
		if (list.HasExternalDataSource)
		{
			if (_listItemCacheExternalData == null)
			{
				_listItemCacheExternalData = new Hashtable();
			}
			return _listItemCacheExternalData;
		}
		if (_listItemCache == null)
		{
			_listItemCache = new Hashtable();
		}
		return _listItemCache;
	}

	private string KeyOfListItem(SPList list, int listItem)
	{
		return list.ID.ToString() + listItem;
	}

	private string KeyOfListItem(SPList list, string listItem)
	{
		return list.ID.ToString() + listItem;
	}

	private string KeyOfListItem(SPList list, SPItemKey listItem)
	{
		if (list.HasExternalDataSource)
		{
			return KeyOfListItem(list, listItem.Key);
		}
		return KeyOfListItem(list, listItem.Id);
	}

	private bool IsListItemCached(SPList list, int listItem)
	{
		return ListItemCache(list).ContainsKey(KeyOfListItem(list, listItem));
	}

	private bool IsListItemCached(SPList list, string listItem)
	{
		return ListItemCache(list).ContainsKey(KeyOfListItem(list, listItem));
	}

	private bool IsListItemCached(SPList list, SPItemKey listItem)
	{
		if (list.HasExternalDataSource)
		{
			return IsListItemCached(list, listItem.Key);
		}
		return IsListItemCached(list, listItem.Id);
	}

	private CacheRecord GetCacheRecord(SPList list, SPItemKey listItem)
	{
		CacheRecord cacheRecord = null;
		string key = KeyOfListItem(list, listItem);
		if (IsListItemCached(list, listItem))
		{
			return (CacheRecord)ListItemCache(list)[key];
		}
		cacheRecord = ((!list.HasExternalDataSource) ? new CacheRecord(list.GetItemById(listItem.Id)) : new CacheRecord(listItem.GetItemByIdFromList(list)));
		ListItemCache(list).Add(key, cacheRecord);
		return cacheRecord;
	}

	/// <summary>Gets the cached version of a specified <see cref="SPListItem" />.</summary>
	/// <returns>An SPListItem object.</returns>
	/// <param name="list">An SPList object. Specifies the list that contains the list item.</param>
	/// <param name="listItem">An integer that represents the list item to retrieve.</param>
	public SPListItem GetListItem(SPList list, int listItem)
	{
		return GetListItem(list, new SPItemKey(listItem));
	}

	public SPListItem GetListItem(SPList list, SPItemKey listItem)
	{
		CacheRecord cacheRecord = GetCacheRecord(list, listItem);
		if (null == cacheRecord)
		{
			return null;
		}
		return cacheRecord.Item;
	}

	/// <summary>Field value that is written to the cache before it is committed to the database.</summary>
	/// <param name="list">An <see cref="SPList" /> object. Specifies the list where the list item whose value is cached resides.</param>
	/// <param name="listItem">The integer of the list item whose value is cached.</param>
	/// <param name="fieldname">A string that represents the name of the field that is cached.</param>
	/// <param name="theval">The value of the specified list, list item, and field that is written to the cache.</param>
	public void CacheFieldValue(SPList list, int listItem, string fieldname, object theval)
	{
		CacheFieldValue(list, new SPItemKey(listItem), fieldname, theval);
	}

	internal void CacheFieldValue(SPList list, SPItemKey listItem, string fieldname, object theval)
	{
		try
		{
			CacheRecord cacheRecord = GetCacheRecord(list, listItem);
			if (!list.HasExternalDataSource)
			{
				SPFieldType fieldType = Helper.GetFieldType(this, list.ID, fieldname);
				if (fieldType == SPFieldType.ModStat && theval != null)
				{
					theval = Helper.IntValueFromModStatValue(theval.ToString());
				}
				cacheRecord.Item[fieldname] = theval;
				if (cacheRecord.IsNew && list.BaseType == SPBaseType.DocumentLibrary && string.CompareOrdinal(fieldname, "FileLeafRef") == 0 && theval is string)
				{
					cacheRecord.NewFileName = theval as string;
				}
			}
			else
			{
				cacheRecord.EntityInstanceFieldValues[fieldname] = theval;
			}
			cacheRecord.Dirty = true;
		}
		catch (Exception)
		{
		}
	}

	/// <summary>Caches an unsaved list item before it is committed to the database.</summary>
	/// <param name="list">An <see cref="SPList" /> object. Specifies the containing list of the unsaved list item to cache.</param>
	/// <param name="listItem">The integer of the unsaved list item to cache.</param>
	/// <param name="properties">A hash table that contains properties that will be cached for the specified list item.</param>
	public void CacheUnsavedListItem(SPList list, int listItem, Hashtable properties)
	{
		CacheUnsavedListItem(list, new SPItemKey(listItem), properties, null);
	}

	internal void CacheUnsavedListItem(SPList list, SPItemKey listItem, Hashtable properties)
	{
		CacheUnsavedListItem(list, listItem, properties, null);
	}

	internal void CacheUnsavedListItem(SPList list, int listItem, Hashtable properties, string fileName)
	{
		CacheUnsavedListItem(list, new SPItemKey(listItem), properties, fileName);
	}

	internal void CacheUnsavedListItem(SPList list, SPItemKey listItem, Hashtable properties, string fileName)
	{
		try
		{
			SPListItem sPListItem = null;
			CacheRecord cacheRecord = null;
			if (SPItemKey.IsEmpty(listItem))
			{
				return;
			}
			string key = KeyOfListItem(list, listItem);
			if (!list.HasExternalDataSource)
			{
				sPListItem = list.Items.Add();
				sPListItem[SPBuiltInFieldId.ID] = listItem;
				sPListItem.IsNewForWorkflow = true;
			}
			if (IsListItemCached(list, listItem))
			{
				Debug.Assert(condition: false);
				return;
			}
			cacheRecord = new CacheRecord(sPListItem);
			cacheRecord.Dirty = true;
			cacheRecord.IsNew = true;
			cacheRecord.NewFileName = fileName;
			ListItemCache(list).Add(key, cacheRecord);
			if (null == properties)
			{
				return;
			}
			IDictionaryEnumerator enumerator = properties.GetEnumerator();
			while (enumerator.MoveNext())
			{
				string text = enumerator.Key as string;
				object obj = enumerator.Value;
				if (list.HasExternalDataSource)
				{
					cacheRecord.EntityInstanceFieldValues[text] = obj;
					continue;
				}
				SPFieldType fieldType = Helper.GetFieldType(this, list.ID, text);
				if (fieldType == SPFieldType.ModStat && obj != null)
				{
					obj = Helper.IntValueFromModStatValue(obj.ToString());
				}
				sPListItem[text] = obj;
			}
		}
		catch (NotImplementedException)
		{
			throw;
		}
		catch
		{
		}
	}

	private bool FieldEquals(SPListItem item, string fieldname, object value)
	{
		try
		{
			if (item.ParentList.HasExternalDataSource)
			{
				throw new NotImplementedException();
			}
			SPField field = item.ParentList.Fields.GetField(fieldname);
			SPFieldType type = field.Type;
			switch (type)
			{
			case SPFieldType.DateTime:
			{
				object obj = item[fieldname];
				if (null != obj)
				{
					obj = DateTime.SpecifyKind((DateTime)obj, DateTimeKind.Local);
				}
				return Helper.Compare("EqualNoTime", obj, value);
			}
			case SPFieldType.Lookup:
			case SPFieldType.User:
				if (value is string)
				{
					string text = (string)item[fieldname];
					int num = text.IndexOf(";#");
					if (num >= 0)
					{
						text = text.Substring(num + 2);
					}
					return Helper.Compare("Equal", text, value);
				}
				break;
			}
			if (type == SPFieldType.ModStat && value is string)
			{
				string text = (string)item[fieldname];
				string rhsValue = Helper.IntValueFromModStatValue((string)value);
				return Helper.Compare("Equal", text, rhsValue);
			}
			if (type == SPFieldType.Number || type == SPFieldType.Currency)
			{
				if (!(value is double))
				{
					value = Convert.ToDouble(value, CultureInfo.InvariantCulture);
				}
				return Helper.Compare("Equal", item[fieldname], value);
			}
			if (type == SPFieldType.URL && value is string)
			{
				string text2 = string.Empty;
				if (item[fieldname] != null)
				{
					text2 = item[fieldname].ToString();
					int num2 = text2.IndexOf(", ");
					if (num2 > -1)
					{
						text2 = text2.Substring(0, num2);
					}
				}
				return Helper.Compare("Equal", text2, value);
			}
			if (type == SPFieldType.MultiChoice && value is string)
			{
				string text2 = (string)value;
				int num3 = 0;
				int num4 = text2.Length;
				bool flag = false;
				if (text2.StartsWith(";#"))
				{
					flag = true;
					num3 = 2;
				}
				if (text2.EndsWith(";#"))
				{
					flag = true;
					num4 -= 2;
				}
				if (flag)
				{
					int num5 = num4 - num3;
					text2 = ((num5 > 0) ? text2.Substring(num3, num5) : string.Empty);
				}
				return Helper.Compare("Equal", text2, value);
			}
			return Helper.Compare("Equal", item[fieldname], value);
		}
		catch (NotImplementedException)
		{
			throw;
		}
		catch
		{
		}
		return false;
	}

	/// <summary>Iterates through expired cache values and returns the first match found.</summary>
	/// <returns>The first match that is found.</returns>
	/// <param name="list">An SPList object. Specifies the list that contains the field to check for the specified value.</param>
	/// <param name="fieldname">A string that represents the field name to check.</param>
	/// <param name="value">The value to search for in the expired cache field values. This value is an object.</param>
	public SPItemKey GetMatchFromCache(SPList list, string fieldname, object value)
	{
		SPItemKey sPItemKey = null;
		string text = list.ID.ToString();
		IDictionaryEnumerator enumerator = ListItemCache(list).GetEnumerator();
		while (enumerator.MoveNext())
		{
			CacheRecord cacheRecord = (CacheRecord)enumerator.Value;
			if (!cacheRecord.Dirty || !((string)enumerator.Key).StartsWith(text))
			{
				continue;
			}
			string text2 = ((string)enumerator.Key).Substring(text.Length);
			if (!list.HasExternalDataSource)
			{
				if (FieldEquals(cacheRecord.Item, fieldname, value))
				{
					int num = int.Parse(text2);
					if (sPItemKey == null || num < sPItemKey.Id)
					{
						sPItemKey = new SPItemKey(num);
					}
				}
			}
			else if (cacheRecord.EntityInstanceFieldValues.Contains(fieldname) && Helper.Compare("Equal", cacheRecord.EntityInstanceFieldValues[fieldname], value) && (sPItemKey == null || string.Compare(text2, sPItemKey.Key, StringComparison.Ordinal) < 0))
			{
				sPItemKey = new SPItemKey(text2);
			}
		}
		return (sPItemKey == null) ? SPItemKey.Empty : sPItemKey;
	}

	/// <summary>Used to determine if a cached value is still valid and whether it has been updated in the database.</summary>
	/// <returns>A value that indicates whether a specified cached field value still matches the field value contained in the database.</returns>
	/// <param name="list">An <see cref="SPList" /> object. Specifies the list that contains the cached field value to check.</param>
	/// <param name="listItem">The integer of the list item whose cached value will be checked.</param>
	/// <param name="fieldname">A  string that represents the field name of the cached field value that will be verified.</param>
	/// <param name="value">The value that is used to verify the cached field value.</param>
	public bool CacheNoLongerMatches(SPList list, int listItem, string fieldname, object value)
	{
		return CacheNoLongerMatches(list, new SPItemKey(listItem), fieldname, value);
	}

	internal bool CacheNoLongerMatches(SPList list, SPItemKey listItem, string fieldname, object value)
	{
		if (!IsListItemCached(list, listItem))
		{
			return false;
		}
		CacheRecord cacheRecord = (CacheRecord)ListItemCache(list)[KeyOfListItem(list, listItem.Key)];
		if (!cacheRecord.Dirty)
		{
			return false;
		}
		if (list.HasExternalDataSource)
		{
			return !cacheRecord.EntityInstanceFieldValues.Contains(fieldname) || !Helper.Compare("Equal", cacheRecord.EntityInstanceFieldValues[fieldname], value);
		}
		return !FieldEquals(cacheRecord.Item, fieldname, value);
	}

	internal void CachePermissions(SPList list, SPItemKey listItem, HybridDictionary permissions)
	{
		if (list == null)
		{
			throw new ArgumentNullException();
		}
		CacheRecord cacheRecord = GetCacheRecord(list, listItem);
		cacheRecord.Permissions = permissions;
		cacheRecord.IsPermissionsResetInCache = false;
	}

	internal void CacheResetPermissions(SPList list, SPItemKey listItem)
	{
		if (list == null)
		{
			throw new ArgumentNullException();
		}
		CacheRecord cacheRecord = GetCacheRecord(list, listItem);
		cacheRecord.Permissions = null;
		cacheRecord.IsPermissionsResetInCache = true;
	}

	private HybridDictionary GetPermissionsAsOwner(CacheRecord item)
	{
		if (item == null)
		{
			throw new ArgumentNullException();
		}
		HybridDictionary specialPermissions = new HybridDictionary();
		GetPermissionsAsOwnerInternal(item, Web, ref specialPermissions);
		return specialPermissions;
	}

	private static void GetPermissionsAsOwnerInternal(CacheRecord item, SPWeb ownerWeb, ref HybridDictionary specialPermissions)
	{
		SPSecurableObject sPSecurableObject = null;
		SPList sPList = ownerWeb.Lists[item.Item.ParentList.ID];
		if (sPList.HasExternalDataSource)
		{
			throw new NotSupportedException();
		}
		if (item.IsNew || item.IsPermissionsResetInCache)
		{
			string text = null;
			if (item.IsNew && !string.IsNullOrEmpty(item.NewFileName))
			{
				string directoryName = Path.GetDirectoryName(item.NewFileName);
				directoryName = directoryName.Replace('\\', '/');
				text = sPList.RootFolder.Url + "/" + directoryName;
			}
			else if (item.Item.Url.LastIndexOf("/") > 0)
			{
				text = item.Item.Url.Substring(0, item.Item.Url.LastIndexOf("/"));
			}
			if (!string.IsNullOrEmpty(text))
			{
				text = SPUrlUtility.CombineUrl(ownerWeb.ServerRelativeUrl, text);
			}
			try
			{
				if (!string.IsNullOrEmpty(text))
				{
					sPSecurableObject = ownerWeb.GetListItem(text);
				}
			}
			catch (FileNotFoundException)
			{
			}
			if (sPSecurableObject == null)
			{
				sPSecurableObject = sPList;
			}
		}
		else
		{
			sPSecurableObject = sPList.GetItemById(item.Item.ID);
		}
		foreach (SPRoleAssignment roleAssignment in sPSecurableObject.RoleAssignments)
		{
			ArrayList arrayList = new ArrayList();
			foreach (SPRoleDefinition roleDefinitionBinding in roleAssignment.RoleDefinitionBindings)
			{
				arrayList.Add(roleDefinitionBinding.Id);
			}
			specialPermissions[roleAssignment.Member.ID] = arrayList;
		}
	}

	internal HybridDictionary GetCachedPermissions(SPList list, SPItemKey listItem)
	{
		if (list == null)
		{
			throw new ArgumentNullException();
		}
		CacheRecord cacheRecord = GetCacheRecord(list, listItem);
		if (cacheRecord.Permissions == null)
		{
			cacheRecord.Permissions = GetPermissionsAsOwner(cacheRecord);
			cacheRecord.IsPermissionsResetInCache = false;
		}
		return cacheRecord.Permissions;
	}

	internal SPFile.SPCheckOutType GetCheckOutType(SPList list, SPItemKey item)
	{
		CacheRecord cacheRecord = GetCacheRecord(list, item);
		SPFile.SPCheckOutType result = SPFile.SPCheckOutType.None;
		if (cacheRecord.Item.File != null)
		{
			result = cacheRecord.Item.File.CheckOutType;
		}
		if (cacheRecord.HasNewCheckOutType)
		{
			result = cacheRecord.CheckOutType;
		}
		return result;
	}

	internal void SetCheckOutType(SPList list, SPItemKey item, SPFile.SPCheckOutType type)
	{
		CacheRecord cacheRecord = GetCacheRecord(list, item);
		if (cacheRecord.Item.File != null)
		{
			cacheRecord.HasNewCheckOutType = true;
			cacheRecord.CheckOutType = type;
		}
	}
}
