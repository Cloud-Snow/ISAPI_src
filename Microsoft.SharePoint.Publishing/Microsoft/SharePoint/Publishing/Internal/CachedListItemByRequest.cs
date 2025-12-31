using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class CachedListItemByRequest : CachedObjectByRequest, ICachedListItem, ICachedObject, IDisposable, ICacheAble
{
	private class UriDescriptionPair
	{
		public Uri uri;

		public string description;
	}

	private const string CheckoutUserFieldName = "CheckoutUser";

	private string parentId;

	private ICachedList parent;

	private string description;

	private string url;

	private Guid? uniqueId = null;

	private Guid? scopeId = null;

	private DateTime? lastModified = null;

	private DateTime? createdDate = null;

	private string id;

	private CachedUserResource titleResource;

	private bool? isPublishingPage = null;

	private ICachedList parentList;

	private int? listItemId = null;

	private Guid? defaultApprovalWorkflowId = null;

	private IList<CachedWorkflow> cachedWorkflows;

	private bool? isMajorVersion = null;

	private bool? isCheckedOut = null;

	private SPFile file;

	private SPFileLevel? level = null;

	private int? fileUIVersion = null;

	private string fileUIVersionLabel;

	private string fileServerRelativeUrl;

	private string checkedOutByUserLoginName;

	private string checkedOutByUserEmail;

	private SPCustomizedPageStatus? fileCustomizedPageStatus = null;

	private SPFile.SPLockType? fileLockType = null;

	private bool? hasFile = null;

	private bool? moderationStatusHasValue = null;

	private SPModerationStatusType? moderationStatus = null;

	private DateTime? startDate = null;

	private DateTime? endDate = null;

	private bool? isScheduledItem = null;

	private bool? isCheckedOutVersion = null;

	private int? checkedOutByUserId = null;

	private FieldCache cachedFields;

	private string displayName;

	private bool? hasMajorVersion = null;

	private bool? hasMinorVersion = null;

	private string checkedOutByUserName;

	private string saveSucceededField;

	private string saveSucceededRequestDigest;

	private bool? hasCheckedOutVersion = null;

	internal SPListItem ListItem { get; private set; }

	private SPFile File
	{
		get
		{
			if (file == null)
			{
				file = ListItem.File;
			}
			return file;
		}
	}

	public override string ParentID
	{
		get
		{
			if (parentId == null)
			{
				parentId = ListItem.ListItems.List.Lists.Web.ServerRelativeUrl + "|" + ListItem.ListItems.List.ID.ToString();
			}
			return parentId;
		}
	}

	public override ICachedObject Parent
	{
		get
		{
			if (parent == null)
			{
				parent = base.ObjectFactory.CreateListFromId(ListItem.ParentList);
			}
			return parent;
		}
	}

	public override string Url
	{
		get
		{
			if (url == null)
			{
				url = CachedListItemUtils.GetItemUrl(ListItem);
			}
			return url;
		}
	}

	public override Guid UniqueId
	{
		get
		{
			if (!uniqueId.HasValue)
			{
				uniqueId = ListItem.UniqueId;
			}
			return uniqueId.Value;
		}
	}

	public override Guid ScopeId
	{
		get
		{
			if (!scopeId.HasValue)
			{
				scopeId = new Guid(ListItem["ScopeId"].ToString());
			}
			return scopeId.Value;
		}
	}

	public override string Title => TitleResource.Resource;

	public override NodeTypes Type => NodeTypes.ListItem;

	public override string Description
	{
		get
		{
			if (description == null)
			{
				return string.Empty;
			}
			return description;
		}
	}

	public override DateTime LastModifiedDate
	{
		get
		{
			if (!lastModified.HasValue)
			{
				lastModified = CachedListItemUtils.GetDateTime(ListItem, SPBuiltInFieldId.Modified);
			}
			return lastModified.Value;
		}
	}

	public override string ID
	{
		get
		{
			if (id == null)
			{
				id = CachedListItemUtils.GetItemId(ListItem);
			}
			return id;
		}
	}

	public override DateTime CreatedDate
	{
		get
		{
			if (!createdDate.HasValue)
			{
				createdDate = CachedListItemUtils.GetDateTime(ListItem, SPBuiltInFieldId.Created);
			}
			return createdDate.Value;
		}
	}

	public override CachedUserResource TitleResource
	{
		get
		{
			if (titleResource == null)
			{
				string text = string.Empty;
				try
				{
					if (ListItem.Fields.ContainsFieldWithStaticName("Title"))
					{
						text = ListItem.Title;
					}
				}
				catch (ArgumentException)
				{
				}
				if (string.IsNullOrEmpty(text))
				{
					text = ListItem.Name;
				}
				titleResource = new CachedUserResource(null, null, text);
			}
			return titleResource;
		}
	}

	public bool IsPublishingPage
	{
		get
		{
			if (!isPublishingPage.HasValue)
			{
				isPublishingPage = PublishingPage.IsPublishingPage(ListItem);
			}
			return isPublishingPage.Value;
		}
	}

	public ICachedList ParentList
	{
		get
		{
			if (parentList == null)
			{
				SPList sPList = ListItem.ParentList;
				parentList = base.ObjectFactory.TryGetObject<ICachedList>(sPList.ID);
				if (parentList == null)
				{
					parentList = base.ObjectFactory.CreateListFromId(sPList);
				}
			}
			return parentList;
		}
	}

	public int ListItemId
	{
		get
		{
			if (!listItemId.HasValue)
			{
				listItemId = ListItem.ID;
			}
			return listItemId.Value;
		}
	}

	public Guid DefaultApprovalWorkflowId
	{
		get
		{
			if (!defaultApprovalWorkflowId.HasValue)
			{
				defaultApprovalWorkflowId = ListItem.ParentList.DefaultContentApprovalWorkflowId;
			}
			return defaultApprovalWorkflowId.Value;
		}
	}

	public IList<CachedWorkflow> Workflows
	{
		get
		{
			if (cachedWorkflows == null)
			{
				PopulateWorkflowInfo();
			}
			return cachedWorkflows;
		}
	}

	public bool IsMajorVersion
	{
		get
		{
			if (!isMajorVersion.HasValue)
			{
				isMajorVersion = Level == SPFileLevel.Published;
			}
			return isMajorVersion.Value;
		}
	}

	public bool IsCheckedOutVersion
	{
		get
		{
			if (!isCheckedOutVersion.HasValue)
			{
				isCheckedOutVersion = Level == SPFileLevel.Checkout;
			}
			return isCheckedOutVersion.Value;
		}
	}

	public SPCustomizedPageStatus FileCustomizedPageStatus
	{
		get
		{
			if (!fileCustomizedPageStatus.HasValue)
			{
				PopulateFileStatus();
			}
			return fileCustomizedPageStatus.Value;
		}
	}

	public SPFile.SPLockType FileLockType
	{
		get
		{
			if (!fileLockType.HasValue)
			{
				PopulateFileStatus();
			}
			return fileLockType.Value;
		}
	}

	public bool HasFile
	{
		get
		{
			if (!hasFile.HasValue)
			{
				hasFile = ListItem[SPBuiltInFieldId.FileRef] != null;
			}
			return hasFile.Value;
		}
	}

	public SPFileLevel Level
	{
		get
		{
			if (!level.HasValue)
			{
				PopulateFileStatus();
			}
			return level.Value;
		}
	}

	public bool ModerationStatusHasValue
	{
		get
		{
			if (!moderationStatusHasValue.HasValue)
			{
				PopulateModerationStatus();
			}
			return moderationStatusHasValue.Value;
		}
	}

	public SPModerationStatusType ModerationStatus
	{
		get
		{
			if (!moderationStatus.HasValue)
			{
				PopulateModerationStatus();
			}
			return moderationStatus.Value;
		}
	}

	public DateTime StartDate
	{
		get
		{
			if (!startDate.HasValue)
			{
				PopulateScheduling();
			}
			return startDate.Value;
		}
	}

	public bool IsCheckedOut
	{
		get
		{
			if (!isCheckedOut.HasValue)
			{
				if (File == null)
				{
					isCheckedOut = false;
				}
				else
				{
					bool flag;
					try
					{
						flag = (int)ListItem["Level"] == 255;
					}
					catch (Exception ex)
					{
						if (!(ex is ArgumentException))
						{
							ULS.SendTraceTag(7610561u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Getting level failed.  Exception: '{0}'", ex);
						}
						flag = File.Level == SPFileLevel.Checkout;
					}
					isCheckedOut = flag || GetCheckedOutByUserWithoutPopulatingCache != 0;
				}
			}
			return isCheckedOut.Value;
		}
	}

	public int CheckedOutByUserId
	{
		get
		{
			if (!checkedOutByUserId.HasValue)
			{
				if (CachedFields.ContainsKey(SPBuiltInFieldId.CheckoutUser) && CachedFields[SPBuiltInFieldId.CheckoutUser] is string fieldValue)
				{
					SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
					checkedOutByUserId = sPFieldLookupValue.LookupId;
					return checkedOutByUserId.Value;
				}
				checkedOutByUserId = 0;
			}
			return checkedOutByUserId.Value;
		}
	}

	private int GetCheckedOutByUserWithoutPopulatingCache
	{
		get
		{
			if (cachedFields != null)
			{
				return CheckedOutByUserId;
			}
			try
			{
				if (ListItem[SPBuiltInFieldId.CheckoutUser] is string fieldValue)
				{
					SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
					checkedOutByUserId = sPFieldLookupValue.LookupId;
					return checkedOutByUserId.Value;
				}
				return 0;
			}
			catch (Exception ex)
			{
				if (!(ex is ArgumentException))
				{
					ULS.SendTraceTag(7610562u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Getting CheckedOutByUserId failed.  Exception: '{0}'", ex);
				}
				return CheckedOutByUserId;
			}
		}
	}

	internal FieldCache CachedFields
	{
		get
		{
			if (cachedFields == null)
			{
				IList<FieldMetaData> list = new List<FieldMetaData>();
				bool containsAllFields = ListItem.ListItems.QueryFieldNames.Count == ListItem.Fields.Count;
				StringEnumerator enumerator = ListItem.ListItems.QueryFieldNames.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						FieldMetaData item = default(FieldMetaData);
						SPField fieldByInternalName = ListItem.Fields.GetFieldByInternalName(current);
						item.id = fieldByInternalName.Id;
						item.title = ((fieldByInternalName.Title == null) ? string.Empty : string.Intern(fieldByInternalName.Title));
						item.type = fieldByInternalName.Type;
						item.internalName = ((fieldByInternalName.InternalName == null) ? string.Empty : string.Intern(fieldByInternalName.InternalName));
						item.guidAsString = fieldByInternalName.Id.ToString();
						item.containsAllFields = containsAllFields;
						list.Add(item);
					}
				}
				finally
				{
					if (enumerator is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
				cachedFields = new FieldCache(list.Count);
				foreach (FieldMetaData item2 in list)
				{
					try
					{
						if (ListItem.Fields[item2.id] is SummaryLinkField)
						{
							continue;
						}
					}
					catch (ArgumentException)
					{
						ULSCat msoulscat_CMS_Caching = ULSCat.msoulscat_CMS_Caching;
						object[] array = new object[1];
						Guid guid = item2.id;
						array[0] = guid.ToString();
						ULS.SendTraceTag(6369496u, msoulscat_CMS_Caching, ULSTraceLevel.Unexpected, "Failed to retrieve field with invalid id: '{0}'", array);
					}
					object obj = GetValueByIndex(item2);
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
			}
			return cachedFields;
		}
	}

	public string FileServerRelativeUrl
	{
		get
		{
			if (fileServerRelativeUrl == null)
			{
				PopulateFileStatus();
			}
			return fileServerRelativeUrl;
		}
	}

	public string FileUIVersionLabel
	{
		get
		{
			if (fileUIVersionLabel == null)
			{
				PopulateFileStatus();
			}
			return fileUIVersionLabel;
		}
	}

	public int FileUIVersion
	{
		get
		{
			if (!fileUIVersion.HasValue)
			{
				PopulateFileStatus();
			}
			return fileUIVersion.Value;
		}
	}

	public bool IsScheduledItem
	{
		get
		{
			if (!isScheduledItem.HasValue)
			{
				PopulateScheduling();
			}
			return isScheduledItem.Value;
		}
	}

	public DateTime EndDate
	{
		get
		{
			if (!endDate.HasValue)
			{
				PopulateScheduling();
			}
			return endDate.Value;
		}
	}

	public string DisplayName
	{
		get
		{
			if (displayName == null)
			{
				displayName = ListItem.Name;
			}
			return displayName;
		}
	}

	public bool HasMajorVersion
	{
		get
		{
			if (!hasMajorVersion.HasValue)
			{
				hasMajorVersion = ListItem.HasPublishedVersion;
			}
			return hasMajorVersion.Value;
		}
	}

	public bool HasMinorVersion
	{
		get
		{
			if (!hasMinorVersion.HasValue)
			{
				hasMinorVersion = Level == SPFileLevel.Draft;
			}
			return hasMinorVersion.Value;
		}
	}

	public string CheckedOutByUserLoginName
	{
		get
		{
			if (checkedOutByUserLoginName == null)
			{
				PopulateFileStatus();
			}
			return checkedOutByUserLoginName;
		}
	}

	public string CheckedOutByUserName
	{
		get
		{
			if (checkedOutByUserName == null)
			{
				if (CachedFields.ContainsKey(SPBuiltInFieldId.CheckoutUser) && CachedFields[SPBuiltInFieldId.CheckoutUser] is string fieldValue)
				{
					SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(fieldValue);
					if (sPFieldLookupValue != null)
					{
						checkedOutByUserName = sPFieldLookupValue.LookupValue;
						return checkedOutByUserName;
					}
				}
				checkedOutByUserName = string.Empty;
			}
			return checkedOutByUserName;
		}
	}

	public string CheckedOutByUserEmail
	{
		get
		{
			if (checkedOutByUserEmail == null)
			{
				PopulateFileStatus();
			}
			return checkedOutByUserEmail;
		}
	}

	public string SaveSucceededField
	{
		get
		{
			if (saveSucceededField == null)
			{
				saveSucceededField = ((ListItem.Properties["SBN_SaveSucceededField"] != null) ? ListItem.Properties["SBN_SaveSucceededField"].ToString() : string.Empty);
			}
			return saveSucceededField;
		}
	}

	public string SaveSucceededRequestDigest
	{
		get
		{
			if (saveSucceededRequestDigest == null)
			{
				saveSucceededRequestDigest = ((ListItem.Properties["SBN_SaveSucceededRequestDigest"] != null) ? ListItem.Properties["SBN_SaveSucceededRequestDigest"].ToString() : string.Empty);
			}
			return saveSucceededRequestDigest;
		}
	}

	public object this[string index] => GetFieldContents(index, refetchIfFieldNotFound: true);

	public object this[Guid index] => this[index.ToString()];

	public bool HasCheckedOutVersion
	{
		get
		{
			if (!hasCheckedOutVersion.HasValue)
			{
				hasCheckedOutVersion = false;
				if (CachedFields.ContainsKey("CheckoutUser"))
				{
					hasCheckedOutVersion = CachedFields["CheckoutUser"] != null;
				}
			}
			return hasCheckedOutVersion.Value;
		}
	}

	public CachedListItemByRequest(ICachedObjectFactory factory, SPListItem item)
		: base(factory, item.Web)
	{
		ListItem = item;
	}

	public override void Dispose()
	{
		if (parentList != null)
		{
			parentList.Dispose();
			parentList = null;
		}
		ListItem = null;
	}

	public override PortalSiteMapNode CreateSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode)
	{
		return new PortalListItemSiteMapNode(webNode, this);
	}

	private void PopulateWorkflowInfo()
	{
		cachedWorkflows = new List<CachedWorkflow>();
		SPWorkflowManager workflowManager = ListItem.Web.Site.WorkflowManager;
		SPWorkflowCollection itemActiveWorkflows = workflowManager.GetItemActiveWorkflows(ListItem);
		if (itemActiveWorkflows.Count <= 0)
		{
			return;
		}
		SPWorkflowTaskCollection tasks = ListItem.Tasks;
		Dictionary<Guid, SPWorkflow> dictionary = new Dictionary<Guid, SPWorkflow>();
		foreach (SPWorkflow item2 in itemActiveWorkflows)
		{
			dictionary.Add(item2.InstanceId, item2);
		}
		foreach (SPWorkflowTask item3 in tasks)
		{
			SPWorkflow value = null;
			if (dictionary.TryGetValue(item3.WorkflowId, out value))
			{
				CachedWorkflow cachedWorkflow = new CachedWorkflow(value);
				if (!(bool)item3[SPBuiltInFieldId.Completed])
				{
					ICachedWorkflowTask item = base.ObjectFactory.CreatedCachedWorkflowTask(item3);
					cachedWorkflow.Tasks.Add(item);
				}
				cachedWorkflows.Add(cachedWorkflow);
			}
		}
	}

	private void PopulateFileStatus()
	{
		if (IsCheckedOut && HasFile)
		{
			level = File.Level;
			fileUIVersion = File.UIVersion;
			fileUIVersionLabel = File.UIVersionLabel;
			fileServerRelativeUrl = File.ServerRelativeUrl;
			if (File.CheckOutType != SPFile.SPCheckOutType.None)
			{
				isCheckedOut = true;
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					try
					{
						SPUser checkedOutByUser = File.CheckedOutByUser;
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
						ULS.SendTraceTag(6369495u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "List item {0} is checked out by a deleted user", ID);
					}
					catch (UnauthorizedAccessException)
					{
						ULS.SendTraceTag(8221139u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Medium, "List item {0} is checked out by a hidden user", ID);
					}
				}
			}
			fileCustomizedPageStatus = File.CustomizedPageStatus;
			fileLockType = File.LockType;
		}
		else
		{
			if (HasFile)
			{
				fileUIVersion = (int)ListItem[SPBuiltInFieldId._UIVersion];
				fileUIVersionLabel = (string)ListItem[SPBuiltInFieldId._UIVersionString];
				fileServerRelativeUrl = CommonUtilities.EnsureEndsWithPathSeparator(ListItem.Web.ServerRelativeUrl) + ListItem.Url;
			}
			else
			{
				fileUIVersion = 0;
				fileUIVersionLabel = string.Empty;
				fileServerRelativeUrl = string.Empty;
			}
			fileCustomizedPageStatus = SPCustomizedPageStatus.None;
			fileLockType = SPFile.SPLockType.Exclusive;
			level = ListItem.Level;
		}
		if (checkedOutByUserLoginName == null)
		{
			checkedOutByUserLoginName = string.Empty;
		}
		if (checkedOutByUserEmail == null)
		{
			checkedOutByUserEmail = string.Empty;
		}
	}

	private void PopulateModerationStatus()
	{
		if (ListItem.ModerationInformation == null)
		{
			moderationStatus = SPModerationStatusType.Approved;
			moderationStatusHasValue = false;
		}
		else
		{
			moderationStatusHasValue = true;
			moderationStatus = ListItem.ModerationInformation.Status;
		}
	}

	private void PopulateScheduling()
	{
		if (ScheduledItem.IsScheduledItem(ListItem))
		{
			isScheduledItem = true;
			ScheduledItem scheduledItem = new ScheduledItem(ListItem, usedUtcQuery: false);
			startDate = scheduledItem.StartDate;
			endDate = scheduledItem.EndDate;
		}
		else
		{
			isScheduledItem = false;
			startDate = DateTime.MinValue;
			endDate = DateTime.MaxValue;
		}
	}

	internal object GetValueByIndex(FieldMetaData field)
	{
		object obj = null;
		try
		{
			obj = ListItem[field.id];
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(6369497u, ULSCat.msoulscat_CMS_Caching, ULSTraceLevel.Verbose, "Can not find field \"{0}\" in list item with UniqueId of \"{1}\" to store in ICachedListItem.", field.title, ListItem.UniqueId.ToString());
		}
		if (!(obj is ValueType) && obj != null)
		{
			if (field.type == SPFieldType.URL)
			{
				string text = obj.ToString();
				string text2 = ListItem.ListItems.List.Lists.Web.Site.Url;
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

	public object GetFieldContents(Guid index, bool refetchIfFieldNotFound)
	{
		return GetFieldContents(index.ToString(), refetchIfFieldNotFound);
	}

	public object GetFieldContents(string index, bool refetchIfFieldNotFound)
	{
		object value = null;
		if (CachedFields.TryGetValue(index, out value))
		{
			UriDescriptionPair uriDescriptionPair = value as UriDescriptionPair;
			if (value != null && uriDescriptionPair != null)
			{
				SPSite site = null;
				try
				{
					value = ListItem.Web.Site.MakeFullUrl(uriDescriptionPair.uri.PathAndQuery) + ", " + uriDescriptionPair.description;
				}
				finally
				{
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(site);
				}
			}
		}
		if (value is StringShrinker)
		{
			return value.ToString();
		}
		return value;
	}
}
