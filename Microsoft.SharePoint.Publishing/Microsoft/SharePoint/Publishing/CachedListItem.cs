using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing;

internal class CachedListItem : CachedObject, ICachedListItem, ICachedObject, IDisposable, ICacheAble
{
	private class UriDescriptionPair
	{
		public Uri uri;

		public string description;
	}

	private const string CheckoutUserFieldName = "CheckoutUser";

	private SPBasePermissions draftViewRightsRequired = SPBasePermissions.EditListItems;

	private int listItemId;

	private Guid listId;

	private string displayName;

	private FieldCache cachedFields;

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<SPUrlZone, Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>> renderedFields;

	private int renderedFieldsCacheSize;

	private DateTime renderedFieldsTimeStamp = DateTime.Now;

	private bool allFieldsCached;

	private bool isPublishingPage;

	private bool isCheckedOutVersion;

	private string parentListId;

	private bool moderationStatusHasValue;

	private SPModerationStatusType moderationStatus = SPModerationStatusType.Draft;

	private bool hasFile;

	private int fileUIVersion;

	private string fileUIVersionLabel;

	private SPFileLevel level = SPFileLevel.Draft;

	private string fileServerRelativeUrl;

	private string webUrl;

	private string checkedOutByUserLoginName;

	private string checkedOutByUserEmail;

	private bool isCheckedOut;

	private string saveSucceededField;

	private string saveSucceededRequestDigest;

	private bool propertySubSetLoadedFromFile;

	private bool isScheduledItem;

	private DateTime startDate;

	private DateTime endDate;

	private List<CachedWorkflow> cachedWorkflows = new List<CachedWorkflow>();

	private bool workflowInfoLoaded;

	private Guid defaultApprovalWorkflowId = Guid.Empty;

	private bool isMajorVersion;

	private bool hasMajorVersion;

	private bool hasMinorVersion;

	public object this[string index] => GetFieldContents(index, refetchIfFieldNotFound: true);

	public object this[Guid index] => this[index.ToString()];

	internal SPBasePermissions DraftViewRightsRequired => draftViewRightsRequired;

	public bool IsPublishingPage => isPublishingPage;

	public override string Audience => GetFieldContents(FieldId.AudienceTargeting, refetchIfFieldNotFound: false) as string;

	public bool IsCheckedOutVersion => isCheckedOutVersion;

	public ICachedList ParentList => base.ObjectFactory.CreateListFromId(parentListId);

	public bool ModerationStatusHasValue => moderationStatusHasValue;

	public SPModerationStatusType ModerationStatus
	{
		get
		{
			if (!ModerationStatusHasValue)
			{
				ULS.SendTraceTag(6369618u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "ModerationStatus property value is invalid when ModerationStatusHasValue is not true in list item with UniqueId of \"{0}\" in ICachedListItem.", base.UniqueId.ToString());
				throw new InvalidOperationException();
			}
			return moderationStatus;
		}
	}

	public bool HasFile => hasFile;

	public int FileUIVersion => fileUIVersion;

	public string FileUIVersionLabel => fileUIVersionLabel;

	public SPFileLevel Level => level;

	public string FileServerRelativeUrl => fileServerRelativeUrl;

	public string WebUrl => webUrl;

	public SPCustomizedPageStatus FileCustomizedPageStatus { get; private set; }

	public SPFile.SPLockType FileLockType { get; private set; }

	public int CheckedOutByUserId
	{
		get
		{
			if (cachedFields.ContainsKey(SPBuiltInFieldId.CheckoutUser) && cachedFields[SPBuiltInFieldId.CheckoutUser] is string fieldValue)
			{
				SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
				if (sPFieldLookupValue != null)
				{
					return sPFieldLookupValue.LookupId;
				}
			}
			return 0;
		}
	}

	public string CheckedOutByUserName
	{
		get
		{
			if (cachedFields.ContainsKey(SPBuiltInFieldId.CheckoutUser) && cachedFields[SPBuiltInFieldId.CheckoutUser] is string fieldValue)
			{
				SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
				if (sPFieldLookupValue != null)
				{
					return sPFieldLookupValue.LookupValue;
				}
			}
			return null;
		}
	}

	public string CheckedOutByUserLoginName
	{
		get
		{
			if (!propertySubSetLoadedFromFile)
			{
				ULS.SendTraceTag(6369619u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "The CheckedOutByUserLoginName property value is invalid when PropertySubSetLoadedFromFile is not true in list item with UniqueId of \"{0}\" in ICachedListItem.", base.UniqueId.ToString());
				throw new InvalidOperationException();
			}
			return checkedOutByUserLoginName;
		}
	}

	public string CheckedOutByUserEmail
	{
		get
		{
			if (!propertySubSetLoadedFromFile)
			{
				ULS.SendTraceTag(6369620u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "The CheckedOutByUserEmail property value is invalid when PropertySubSetLoadedFromFile is not true in list item with UniqueId of \"{0}\" in ICachedListItem.", base.UniqueId.ToString());
				throw new InvalidOperationException();
			}
			return checkedOutByUserEmail;
		}
	}

	public bool IsCheckedOut => isCheckedOut;

	public string SaveSucceededField => saveSucceededField;

	public string SaveSucceededRequestDigest => saveSucceededRequestDigest;

	public bool IsScheduledItem => isScheduledItem;

	public DateTime StartDate => startDate;

	public DateTime EndDate => endDate;

	public IList<CachedWorkflow> Workflows
	{
		get
		{
			EnsureWorkflowInfoLoaded();
			return cachedWorkflows;
		}
	}

	public Guid DefaultApprovalWorkflowId
	{
		get
		{
			EnsureWorkflowInfoLoaded();
			return defaultApprovalWorkflowId;
		}
	}

	public string DisplayName => displayName;

	public int ListItemId => listItemId;

	public bool IsMajorVersion => isMajorVersion;

	public bool HasMajorVersion => hasMajorVersion;

	public bool HasMinorVersion => hasMinorVersion;

	public bool HasCheckedOutVersion
	{
		get
		{
			bool result = false;
			if (cachedFields.ContainsKey("CheckoutUser"))
			{
				result = cachedFields["CheckoutUser"] != null;
			}
			return result;
		}
	}

	private SPBasePermissions PermissionRequired
	{
		get
		{
			if (HasMajorVersion)
			{
				return SPBasePermissions.ViewListItems;
			}
			return draftViewRightsRequired;
		}
	}

	private Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> RenderedFields
	{
		get
		{
			SPUrlZone key = SPUrlZone.Default;
			if (SPContext.Current != null)
			{
				key = SPContext.Current.Site.Zone;
			}
			checked
			{
				if (renderedFields[key] == null)
				{
					renderedFields[key] = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>();
					AdjustEstimatedSize(250L, updateCacheTotal: false);
					renderedFieldsCacheSize += 250;
				}
				return renderedFields[key];
			}
		}
	}

	public static object GetValueByIndex(SPListItem item, FieldMetaData field)
	{
		object obj = null;
		try
		{
			obj = item[field.id];
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(6369614u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Can not find field \"{0}\" in list item with UniqueId of \"{1}\" to store in ICachedListItem.", field.title, item.UniqueId.ToString());
		}
		if (!(obj is ValueType) && obj != null)
		{
			if (field.type == SPFieldType.URL)
			{
				string text = obj.ToString();
				string text2 = item.ListItems.List.Lists.Web.Site.Url;
				if (!text2.EndsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					text2 += "/";
				}
				if (text.StartsWith(text2, StringComparison.OrdinalIgnoreCase))
				{
					int num = text.IndexOf(", ", StringComparison.Ordinal);
					UriDescriptionPair uriDescriptionPair = new UriDescriptionPair();
					if (num >= 0)
					{
						uriDescriptionPair.uri = new Uri(text.Substring(0, num));
						uriDescriptionPair.description = text.Substring(checked(num + 2));
					}
					else
					{
						uriDescriptionPair.uri = new Uri(text);
						uriDescriptionPair.description = text;
					}
					return uriDescriptionPair;
				}
			}
			return obj.ToString();
		}
		return obj;
	}

	public object GetFieldContents(Guid index, bool refetchIfFieldNotFound)
	{
		return GetFieldContents(index.ToString(), refetchIfFieldNotFound);
	}

	public object GetFieldContents(string index, bool refetchIfFieldNotFound)
	{
		object value = null;
		if (cachedFields.TryGetValue(index, out value))
		{
			UriDescriptionPair uriDescriptionPair = value as UriDescriptionPair;
			if (value != null && uriDescriptionPair != null)
			{
				SPSite sPSite = null;
				try
				{
					sPSite = factory.SuperReaderSite;
					value = sPSite.MakeFullUrl(uriDescriptionPair.uri.PathAndQuery) + ", " + uriDescriptionPair.description;
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
				}
			}
		}
		else if (refetchIfFieldNotFound && !allFieldsCached)
		{
			FetchAllFields();
			value = this[index];
		}
		if (value is StringShrinker)
		{
			return value.ToString();
		}
		return value;
	}

	public object GetValueAsEnum(Guid fieldIndex, Type enumType, object defaultValue)
	{
		object obj = this[fieldIndex];
		if (obj != null)
		{
			string value = obj.ToString();
			if (!string.IsNullOrEmpty(value))
			{
				return Enum.Parse(enumType, value, ignoreCase: true);
			}
		}
		return defaultValue;
	}

	public static ICachedListItem CreateCachedListItem(SPListItem item, SPListItem alternateItem, bool parentIsWeb, ICachedObjectFactory factory, ref List<FieldMetaData> fieldInfo)
	{
		if (PublishingPage.IsPublishingPage(item))
		{
			return CachedPage.CreateCachedPage(new PublishingPage(item), factory, ref fieldInfo);
		}
		string text = (parentIsWeb ? CachedAreaUtils.GetAreaId(item.ListItems.List.Lists.Web) : (item.ListItems.List.Lists.Web.ServerRelativeUrl + "|" + item.ListItems.List.ID.ToString()));
		string text2 = string.Empty;
		try
		{
			if (item.Fields.ContainsFieldWithStaticName("Title"))
			{
				text2 = item.Title;
			}
		}
		catch (ArgumentException)
		{
		}
		if (string.IsNullOrEmpty(text2))
		{
			text2 = item.Name;
		}
		CachedUserResource cachedUserResource = new CachedUserResource(null, null, text2);
		return new CachedListItem(item, alternateItem, NodeTypes.ListItem, CachedListItemUtils.GetItemId(item), text, cachedUserResource, CachedListItemUtils.GetItemUrl(item), null, factory, ref fieldInfo);
	}

	protected CachedListItem(SPListItem item, SPListItem alternateItem, NodeTypes nodeType, string id, string parentId, CachedUserResource title, string url, CachedUserResource description, ICachedObjectFactory factory, ref List<FieldMetaData> fieldInfo)
		: base(factory, item.ParentList.ParentWeb, nodeType, id, parentId, title, url, description)
	{
		uniqueId = item.UniqueId;
		listId = item.ParentList.ID;
		try
		{
			scopeId = new Guid(item["ScopeId"].ToString());
		}
		catch (ArgumentException)
		{
			if (item.ID > 0)
			{
				if (item.HasUniqueRoleAssignments)
				{
					scopeId = item.RoleAssignments.Id;
				}
				else
				{
					scopeId = item.FirstUniqueAncestor.RoleAssignments.Id;
				}
			}
			else
			{
				scopeId = item.File.ParentFolder.Item.RoleAssignments.Id;
			}
		}
		webUrl = item.ParentList.ParentWeb.ServerRelativeUrl;
		parentListId = CachedObjectFactory.GenerateCachedListId(item.ListItems.List);
		if (item.ModerationInformation != null)
		{
			moderationStatusHasValue = true;
			moderationStatus = item.ModerationInformation.Status;
		}
		if (ScheduledItem.IsScheduledItem(item))
		{
			isScheduledItem = true;
			ScheduledItem scheduledItem = new ScheduledItem(item, usedUtcQuery: false);
			startDate = scheduledItem.StartDate;
			endDate = scheduledItem.EndDate;
		}
		else
		{
			startDate = DateTime.MinValue;
			endDate = DateTime.MaxValue;
		}
		createdDate = CachedListItemUtils.GetDateTime(item, SPBuiltInFieldId.Created);
		lastModifiedDate = CachedListItemUtils.GetDateTime(item, SPBuiltInFieldId.Modified);
		listItemId = item.ID;
		AdjustEstimatedSize(listItemId);
		displayName = item.Name;
		AdjustEstimatedSize(displayName);
		EnsureFieldInfo(ref fieldInfo, item);
		allFieldsCached = fieldInfo[0].containsAllFields;
		cachedFields = new FieldCache(fieldInfo.Count);
		foreach (FieldMetaData item2 in fieldInfo)
		{
			try
			{
				if (item.Fields[item2.id] is SummaryLinkField)
				{
					allFieldsCached = false;
					continue;
				}
			}
			catch (ArgumentException)
			{
				ULSCat msoulscat_CMS_Caching = ULSCat.msoulscat_CMS_Caching;
				object[] array = new object[1];
				Guid guid = item2.id;
				array[0] = guid.ToString();
				ULS.SendTraceTag(6369615u, msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Failed to retrieve field with invalid id: '{0}'", array);
			}
			object obj = GetValueByIndex(item, item2);
			string text = obj as string;
			if (item2.id == SPBuiltInFieldId.MetaInfo)
			{
				text = string.Empty;
			}
			if (text != null)
			{
				obj = StringShrinker.ShrinkString(text);
			}
			cachedFields.SetValue(item2.guidAsString, item2.internalName, item2.title, obj);
		}
		AdjustEstimatedSize(cachedFields.EstimatedMemorySize, updateCacheTotal: false);
		renderedFields = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<SPUrlZone, Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>>();
		AdjustEstimatedSize(50L, updateCacheTotal: false);
		if (item[SPBuiltInFieldId.FileRef] != null)
		{
			hasFile = true;
		}
		GetVersionInfo(item, alternateItem);
		AdjustEstimatedSize(isMajorVersion);
		AdjustEstimatedSize(isCheckedOutVersion);
		AdjustEstimatedSize(hasMajorVersion);
		AdjustEstimatedSize(hasMinorVersion);
		level = item.Level;
		ProcessFileProperties(item);
		saveSucceededField = ((item.Properties["SBN_SaveSucceededField"] != null) ? item.Properties["SBN_SaveSucceededField"].ToString() : null);
		saveSucceededRequestDigest = ((item.Properties["SBN_SaveSucceededRequestDigest"] != null) ? item.Properties["SBN_SaveSucceededRequestDigest"].ToString() : null);
		AdjustEstimatedSize(saveSucceededField);
		AdjustEstimatedSize(saveSucceededRequestDigest);
		switch (item.ListItems.List.DraftVersionVisibility)
		{
		case DraftVisibilityType.Approver:
			draftViewRightsRequired = SPBasePermissions.ApproveItems;
			break;
		case DraftVisibilityType.Author:
			draftViewRightsRequired = SPBasePermissions.EditListItems;
			break;
		case DraftVisibilityType.Reader:
			draftViewRightsRequired = SPBasePermissions.ViewListItems;
			break;
		}
		AdjustEstimatedSize(draftViewRightsRequired);
		if (SPContext.Current == null || (SPContext.Current.ListId == item.ParentList.ID && SPContext.Current.ItemId == item.ID) || item.Level == SPFileLevel.Checkout)
		{
			GetWorkflowInfo(item);
		}
		isPublishingPage = PublishingPage.IsPublishingPage(item);
	}

	private void ProcessFileProperties(SPListItem item)
	{
		if (CheckedOutByUserId != 0)
		{
			isCheckedOut = true;
		}
		if (IsCheckedOut && hasFile)
		{
			SPFile file = item.File;
			if (file == null)
			{
				hasFile = false;
				ULS.SendTraceTag(6369616u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "SPListItem[SPBuiltInFieldId.FileRef] shows that the item has a file yet the File property is null.");
			}
			else
			{
				level = file.Level;
				fileUIVersion = file.UIVersion;
				fileUIVersionLabel = file.UIVersionLabel;
				fileServerRelativeUrl = file.ServerRelativeUrl;
				if (file.CheckOutType != SPFile.SPCheckOutType.None)
				{
					isCheckedOut = true;
					try
					{
						SPUser checkedOutByUser = file.CheckedOutByUser;
						if (checkedOutByUser != null)
						{
							if (!string.IsNullOrEmpty(checkedOutByUser.LoginName))
							{
								checkedOutByUserLoginName = checkedOutByUser.LoginName;
							}
							if (!string.IsNullOrEmpty(checkedOutByUser.Email))
							{
								checkedOutByUserEmail = checkedOutByUser.Email;
							}
						}
					}
					catch (SPException)
					{
						ULS.SendTraceTag(6369617u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "List item {0} is checked out by a deleted user", id);
					}
				}
				FileCustomizedPageStatus = file.CustomizedPageStatus;
				FileLockType = file.LockType;
				propertySubSetLoadedFromFile = true;
			}
		}
		if (!propertySubSetLoadedFromFile && hasFile)
		{
			fileUIVersion = (int)item[SPBuiltInFieldId._UIVersion];
			fileUIVersionLabel = (string)item[SPBuiltInFieldId._UIVersionString];
			fileServerRelativeUrl = CommonUtilities.EnsureEndsWithPathSeparator(item.Web.ServerRelativeUrl) + item.Url;
		}
	}

	private static void EnsureFieldInfo(ref List<FieldMetaData> fieldInfo, SPListItem item)
	{
		string key = "FIELDINFO_CONTEXT" + item.ParentList.ID.ToString();
		if (fieldInfo != null)
		{
			return;
		}
		if (HttpContext.Current != null && CommonUtility.TryGetCurrentContextSite() != null && HttpContext.Current.Items.Contains(key))
		{
			fieldInfo = HttpContext.Current.Items[key] as List<FieldMetaData>;
			return;
		}
		fieldInfo = new List<FieldMetaData>();
		bool containsAllFields = item.ListItems.QueryFieldNames.Count == item.Fields.Count;
		StringEnumerator enumerator = item.ListItems.QueryFieldNames.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				FieldMetaData item2 = default(FieldMetaData);
				SPField fieldByInternalName = item.Fields.GetFieldByInternalName(current);
				item2.id = fieldByInternalName.Id;
				item2.title = string.Intern(fieldByInternalName.Title);
				item2.type = fieldByInternalName.Type;
				item2.internalName = string.Intern(fieldByInternalName.InternalName);
				item2.guidAsString = string.Intern(fieldByInternalName.Id.ToString());
				item2.containsAllFields = containsAllFields;
				fieldInfo.Add(item2);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		if (HttpContext.Current != null && CommonUtility.TryGetCurrentContextSite() != null && !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexGenericUnexperiment1))
		{
			HttpContext.Current.Items[key] = fieldInfo;
		}
	}

	private void FetchAllFields()
	{
		if (allFieldsCached)
		{
			return;
		}
		lock (objectLock)
		{
			SPListItem sPListItem = null;
			if (allFieldsCached)
			{
				return;
			}
			if (HttpContext.Current != null && SPContext.Current != null && ((string.Compare(CommonUtilities.CurrentUri.AbsolutePath, base.ID, StringComparison.OrdinalIgnoreCase) == 0 && IsMajorVersion && SPContext.Current.FileLevel == SPFileLevel.Published) || (IsCheckedOutVersion && SPContext.Current.FileLevel == SPFileLevel.Checkout) || (!IsMajorVersion && !isCheckedOutVersion && SPContext.Current.FileLevel == SPFileLevel.Draft)))
			{
				sPListItem = SPContext.Current.ListItem;
			}
			SPSite sPSite = null;
			SPWeb sPWeb = null;
			try
			{
				if (sPListItem == null)
				{
					bool isSuperUser;
					if (IsMajorVersion)
					{
						sPSite = base.ObjectFactory.SuperReaderSite;
						isSuperUser = false;
					}
					else
					{
						sPSite = base.ObjectFactory.SuperUserSite;
						isSuperUser = true;
					}
					sPWeb = CachedArea.GetIdentityWeb(base.WebId, sPSite, isSuperUser);
					sPListItem = sPWeb.Lists[listId].GetItemById(ListItemId);
				}
				int estimatedMemorySize = cachedFields.EstimatedMemorySize;
				FieldCache fieldCache = new FieldCache(sPListItem.Fields.Count);
				foreach (SPField field2 in sPListItem.Fields)
				{
					FieldMetaData field = new FieldMetaData
					{
						id = field2.Id,
						internalName = string.Intern(field2.InternalName),
						title = string.Intern(field2.Title),
						type = field2.Type,
						guidAsString = string.Intern(field2.Id.ToString())
					};
					object obj = GetValueByIndex(sPListItem, field);
					if (obj is string value)
					{
						obj = StringShrinker.ShrinkString(value);
					}
					fieldCache.SetValue(field.guidAsString, field.internalName, field.title, obj);
				}
				AdjustEstimatedSize(checked(fieldCache.EstimatedMemorySize - estimatedMemorySize), updateCacheTotal: true);
				cachedFields = fieldCache;
				allFieldsCached = true;
			}
			finally
			{
				CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
				CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
			}
		}
	}

	public static bool IsCheckedOutToCurrentUser(ICachedListItem item)
	{
		if (item != null && SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null && item.CheckedOutByUserId == SPContext.Current.Web.CurrentUser.ID)
		{
			return true;
		}
		return false;
	}

	public static bool IsCheckedOutToCurrentUser(SPListItem item)
	{
		if (item != null && SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null && item.Fields.Contains(SPBuiltInFieldId.CheckoutUser) && item[SPBuiltInFieldId.CheckoutUser] is string fieldValue)
		{
			SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
			return sPFieldLookupValue.LookupId == SPContext.Current.Web.CurrentUser.ID;
		}
		return false;
	}

	private void GetVersionInfo(SPListItem item, SPListItem alternateItem)
	{
		if (item.Level == SPFileLevel.Published)
		{
			isMajorVersion = true;
		}
		if (item.Level == SPFileLevel.Draft)
		{
			hasMinorVersion = true;
		}
		if (item.Level == SPFileLevel.Checkout)
		{
			isCheckedOutVersion = true;
		}
		if (alternateItem != null)
		{
			if (alternateItem.Level == SPFileLevel.Published)
			{
				hasMajorVersion = true;
			}
			if (alternateItem.Level == SPFileLevel.Draft)
			{
				hasMinorVersion = true;
			}
		}
		if (!hasMajorVersion)
		{
			hasMajorVersion = item.HasPublishedVersion;
		}
	}

	private void EnsureWorkflowInfoLoaded()
	{
		if (!workflowInfoLoaded)
		{
			GetWorkflowInfo();
		}
	}

	private void GetWorkflowInfo()
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		SPListItem sPListItem = null;
		try
		{
			bool isSuperUser;
			if (IsMajorVersion)
			{
				sPSite = base.ObjectFactory.SuperReaderSite;
				isSuperUser = false;
			}
			else
			{
				sPSite = base.ObjectFactory.SuperUserSite;
				isSuperUser = true;
			}
			sPWeb = CachedArea.GetIdentityWeb(base.WebId, sPSite, isSuperUser);
			sPListItem = sPWeb.Lists[listId].GetItemById(ListItemId);
			GetWorkflowInfo(sPListItem);
		}
		finally
		{
			CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
			CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
		}
	}

	private void GetWorkflowInfo(SPListItem item)
	{
		if (workflowInfoLoaded)
		{
			return;
		}
		lock (objectLock)
		{
			if (workflowInfoLoaded)
			{
				return;
			}
			defaultApprovalWorkflowId = item.ParentList.DefaultContentApprovalWorkflowId;
			SPWorkflowManager workflowManager = item.Web.Site.WorkflowManager;
			SPWorkflowCollection itemActiveWorkflows = workflowManager.GetItemActiveWorkflows(item);
			if (itemActiveWorkflows.Count > 0)
			{
				SPWorkflowTaskCollection tasks = item.Tasks;
				Dictionary<Guid, SPWorkflow> dictionary = new Dictionary<Guid, SPWorkflow>();
				foreach (SPWorkflow item3 in itemActiveWorkflows)
				{
					dictionary.Add(item3.InstanceId, item3);
				}
				foreach (SPWorkflowTask item4 in tasks)
				{
					SPWorkflow value = null;
					if (dictionary.TryGetValue(item4.WorkflowId, out value))
					{
						CachedWorkflow cachedWorkflow = new CachedWorkflow(value);
						bool flag = (bool)item4[SPBuiltInFieldId.Completed];
						List<FieldMetaData> fieldInfo = null;
						if (!flag)
						{
							CachedWorkflowTask item2 = new CachedWorkflowTask(item4, null, NodeTypes.Custom, item4.UniqueId.ToString(), CachedAreaUtils.GetAreaId(item4.Web), item4.Title, item4.Url, null, base.ObjectFactory, ref fieldInfo);
							cachedWorkflow.Tasks.Add(item2);
						}
						cachedWorkflows.Add(cachedWorkflow);
					}
				}
			}
			workflowInfoLoaded = true;
		}
	}

	public override bool UserHasRights(SPWeb contextWeb, SPBasePermissions permMask = SPBasePermissions.ViewListItems)
	{
		SPBasePermissions permMask2 = permMask;
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPPPLATNavOnPremWork) && permMask == SPBasePermissions.ViewListItems)
		{
			permMask2 = PermissionRequired;
		}
		return base.UserHasRights(contextWeb, permMask2);
	}

	public bool UserHasRights(SPWeb web)
	{
		return base.UserHasRights(web, PermissionRequired);
	}

	public override PortalSiteMapNode CreateSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode)
	{
		return new PortalListItemSiteMapNode(webNode, this);
	}

	private void FlushRenderedFields()
	{
		AdjustEstimatedSize(checked(-renderedFieldsCacheSize));
		renderedFieldsCacheSize = 0;
		renderedFields = new Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<SPUrlZone, Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object>>();
		renderedFieldsTimeStamp = factory.CacheManager.RootWebTime;
	}

	public bool TryGetRenderedFieldValue(string key, out string value)
	{
		value = null;
		if (factory.CacheManager.RootWebTime != renderedFieldsTimeStamp)
		{
			lock (objectLock)
			{
				if (factory.CacheManager.RootWebTime != renderedFieldsTimeStamp)
				{
					FlushRenderedFields();
				}
			}
		}
		object value2;
		bool flag = RenderedFields.TryGetValue(key, out value2);
		if (flag && value2 != null)
		{
			value = value2.ToString();
		}
		return flag;
	}

	public void SetRenderedFieldValue(string key, string value)
	{
		checked
		{
			lock (objectLock)
			{
				Microsoft.SharePoint.Publishing.Internal.ThreadSafeCache<string, object> threadSafeCache = RenderedFields;
				if (threadSafeCache.ContainsKey(key))
				{
					int num = CachedObjectUtils.EstimateSize(threadSafeCache[key]);
					AdjustEstimatedSize(-num);
					renderedFieldsCacheSize -= num;
				}
				object value2 = StringShrinker.ShrinkString(value);
				RenderedFields[key] = value2;
				AdjustEstimatedSize(value2);
				renderedFieldsCacheSize += CachedObjectUtils.EstimateSize(value2);
				AdjustEstimatedSize(35L, updateCacheTotal: true);
				renderedFieldsCacheSize += 35;
			}
		}
	}
}
