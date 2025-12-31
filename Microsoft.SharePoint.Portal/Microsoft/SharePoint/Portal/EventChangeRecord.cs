using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Social;

namespace Microsoft.SharePoint.Portal;

internal class EventChangeRecord : Dictionary<Guid, NGenKeyValuePair<object, object>>
{
	public class Constants
	{
		public const string MembersList = "members";

		public const string DiscussionsList = "discusssions";

		public const string PropertiesList = "properties";

		public const string CategoriesList = "categories";

		public const string BadgesList = "badges";
	}

	private string hash;

	private SPEventReceiverType eventType;

	private static Dictionary<Guid, string> fieldMappings;

	private Dictionary<string, SPListItem> items;

	private Dictionary<string, SPList> lists;

	private Dictionary<string, SPFieldUserValue> users;

	private List<SPListItem> dirtyItems;

	private List<SPListItem> dirtyItemsNoVersion;

	private Guid propertiesListId;

	private static readonly HashSet<Guid> dbGeneratedFields = new HashSet<Guid>(new Guid[6]
	{
		SPBuiltInFieldId.ParentFolderId,
		SPBuiltInFieldId.ID,
		SPBuiltInFieldId.Created,
		SPBuiltInFieldId.Author,
		SPBuiltInFieldId.LastReplyBy,
		SPBuiltInFieldId.DiscussionLastUpdated
	});

	public string Hash => hash;

	public SPSocialPostCreationData SocialPostCreationData { get; set; }

	public SPEventReceiverType EventType => eventType;

	public List<ItemCache> ChildItems { get; set; }

	public SPWeb Web { get; set; }

	public EventChangeRecord(SPWeb web)
	{
		items = new Dictionary<string, SPListItem>();
		lists = new Dictionary<string, SPList>();
		users = new Dictionary<string, SPFieldUserValue>();
		dirtyItems = new List<SPListItem>();
		dirtyItemsNoVersion = new List<SPListItem>();
		Web = web;
	}

	public EventChangeRecord(SPWeb web, SPItemEventProperties properties, Guid[] fields)
		: this(web)
	{
		propertiesListId = properties.ListId;
		SPList list = GetList("properties");
		hash = ComputeHash(list, properties, fields);
		eventType = properties.EventType;
		SPListItem sPListItem = null;
		sPListItem = ((eventType == SPEventReceiverType.ItemAdding) ? properties.ListItem : GetListItem(list, properties.ListItemId));
		foreach (Guid guid in fields)
		{
			object key = null;
			if (sPListItem != null)
			{
				try
				{
					key = sPListItem[guid];
				}
				catch (ArgumentException)
				{
				}
			}
			Add(guid, new NGenKeyValuePair<object, object>(key, null));
		}
		if (properties.EventType != SPEventReceiverType.ItemDeleting || properties.ListItem.Folder == null || properties.ListItem.ID != properties.ListItem.Folder.Item.ID)
		{
			return;
		}
		ChildItems = new List<ItemCache>();
		SPQuery query = new SPQuery
		{
			Folder = properties.ListItem.Folder
		};
		SPListItemCollection sPListItemCollection = properties.ListItem.ParentList.GetItems(query);
		foreach (SPListItem item in sPListItemCollection)
		{
			object author = ((!item.Fields.Contains(SPBuiltInFieldId.Author)) ? null : item[SPBuiltInFieldId.Author]);
			int likesCount = (item.Fields.Contains(CommunitiesConstants.ContentReputation_LikesCount_FieldId) ? BaseCommunityEventHandler.ParseAsInt(item[CommunitiesConstants.ContentReputation_LikesCount_FieldId]) : 0);
			string ratings = ((!item.Fields.Contains(RatingsFeatureConstants.RatingsFieldGuid_Ratings)) ? string.Empty : BaseCommunityEventHandler.ParseAsString(item[RatingsFeatureConstants.RatingsFieldGuid_Ratings]));
			ChildItems.Add(new ItemCache(author, likesCount, ratings));
		}
	}

	internal void AddPostEventFieldValues(SPItemEventProperties properties, Guid[] fieldIds)
	{
		eventType = properties.EventType;
		propertiesListId = properties.ListId;
		if (properties.EventType == SPEventReceiverType.ItemDeleted)
		{
			return;
		}
		SPList list = GetList("properties");
		SPListItem listItem = GetListItem(list, properties.ListItemId);
		if (listItem != null)
		{
			Dictionary<string, NGenKeyValuePair<Guid, bool>> dictionary = new Dictionary<string, NGenKeyValuePair<Guid, bool>>();
			foreach (Guid guid in fieldIds)
			{
				string fieldName = GetFieldName(list, guid);
				if (!string.IsNullOrEmpty(fieldName))
				{
					dictionary[fieldName] = new NGenKeyValuePair<Guid, bool>(guid, value: false);
				}
			}
			bool flag = false;
			foreach (DictionaryEntry afterProperty in properties.AfterProperties)
			{
				flag = true;
				string key = (string)afterProperty.Key;
				if (dictionary.ContainsKey(key))
				{
					Guid key2 = dictionary[key].Key;
					dictionary[key] = new NGenKeyValuePair<Guid, bool>(key2, value: true);
					base[key2] = new NGenKeyValuePair<object, object>(base[key2].Key, afterProperty.Value);
				}
			}
			if (properties.EventType == SPEventReceiverType.ItemAdded && !flag)
			{
				SPListItem sPListItem = listItem;
				foreach (Guid guid2 in fieldIds)
				{
					string fieldName2 = GetFieldName(list, guid2);
					if (!string.IsNullOrEmpty(fieldName2))
					{
						dictionary[fieldName2] = new NGenKeyValuePair<Guid, bool>(guid2, value: true);
						object value = ((FunctionalityEnablers.TryGetField(sPListItem.Fields, guid2) != null) ? sPListItem[guid2] : null);
						base[guid2] = new NGenKeyValuePair<object, object>(base[guid2].Key, value);
					}
				}
			}
			{
				foreach (NGenKeyValuePair<Guid, bool> value3 in dictionary.Values)
				{
					Guid key3 = value3.Key;
					if (!value3.Value)
					{
						object obj = null;
						object value2 = null;
						if (listItem.Fields.Contains(key3))
						{
							obj = base[key3].Key;
							value2 = (IsDBGeneratedField(key3) ? listItem[key3] : obj);
						}
						base[key3] = new NGenKeyValuePair<object, object>(obj, value2);
					}
				}
				return;
			}
		}
		ULS.SendTraceTag(139275u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "DiscussionListEventReceiver.AddPostEventFieldValues: unexpected null item received");
	}

	public static string ComputeHash(SPList list, SPItemEventProperties properties, Guid[] fields)
	{
		return ComputeHashHelper(list, properties, fields);
	}

	public SPList GetList(string key)
	{
		if (!lists.TryGetValue(key, out var value) && key == "properties")
		{
			value = Web.Lists[propertiesListId];
			lists.Add(key, value);
		}
		return value;
	}

	public SPList GetList(string key, SPListProvider provider)
	{
		if (!lists.TryGetValue(key, out var value))
		{
			value = provider();
			lists.Add(key, value);
		}
		return value;
	}

	public SPListItem GetListItem(SPList list, int listItemId)
	{
		return GetListItem(list, listItemId, () => (listItemId > 0) ? list.GetItemById(listItemId) : null);
	}

	public SPListItem GetListItem(SPList list, int listItemId, SPListItemProvider provider)
	{
		string key = listItemId.ToString(CultureInfo.InvariantCulture) + ":" + list.ID.ToString("B");
		if (!items.TryGetValue(key, out var value))
		{
			value = provider();
			items.Add(key, value);
		}
		return value;
	}

	public void RemoveListItem(SPList list, int listItemId)
	{
		if (listItemId > 0)
		{
			string key = listItemId.ToString(CultureInfo.InvariantCulture) + ":" + list.ID.ToString("B");
			items.Remove(key);
		}
	}

	public SPFieldUserValue GetUser(string userId)
	{
		if (!users.TryGetValue(userId, out var value))
		{
			users.Add(userId, value = new SPFieldUserValue(Web, userId));
		}
		return value;
	}

	public void AddDirtyItem(SPListItem item, bool incrementListItemVersion = true)
	{
		if (!dirtyItems.Contains(item))
		{
			dirtyItems.Add(item);
			if (!incrementListItemVersion)
			{
				dirtyItemsNoVersion.Add(item);
			}
		}
		else if (incrementListItemVersion && dirtyItemsNoVersion.Contains(item))
		{
			dirtyItemsNoVersion.Remove(item);
		}
	}

	public void UpdateDirtyItems()
	{
		try
		{
			StringBuilder stringBuilder = new StringBuilder();
			ULS.SendTraceTag(4788684u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "UpdateDirtyItems start");
			foreach (SPListItem dirtyItem in dirtyItems)
			{
				FunctionalityEnablers.CommunityListType communityListType = FunctionalityEnablers.CommunityListType.None;
				try
				{
					communityListType = FunctionalityEnablers.GetCommunityListType(dirtyItem);
					dirtyItem.SystemUpdate(!dirtyItemsNoVersion.Contains(dirtyItem));
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4788685u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, "UpdateDirtyItems(): Exception while updating item ID: {0}, list type: {1}, exception: {2}", dirtyItem.ID, communityListType, ex);
					stringBuilder.AppendFormat("item ID: {0}, list type: {1};", dirtyItem.ID, communityListType);
				}
			}
			if (!string.IsNullOrEmpty(stringBuilder.ToString()))
			{
				ULS.SendTraceTag(4788686u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "UpdateDirtyItems failure: {0}", stringBuilder);
			}
			else
			{
				ULS.SendTraceTag(4788687u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "UpdateDirtyItems success");
			}
		}
		finally
		{
			dirtyItems.Clear();
			dirtyItemsNoVersion.Clear();
		}
	}

	private static bool IsDBGeneratedField(Guid fieldId)
	{
		return dbGeneratedFields.Contains(fieldId);
	}

	private static string GetFieldName(SPList list, Guid guid)
	{
		if (fieldMappings == null)
		{
			fieldMappings = new Dictionary<Guid, string>();
		}
		if (!fieldMappings.TryGetValue(guid, out var value))
		{
			try
			{
				SPField sPField = list.Fields[guid];
				if (sPField != null)
				{
					value = sPField.InternalName;
				}
				if (!string.IsNullOrEmpty(value))
				{
					fieldMappings.Add(guid, value);
				}
				else
				{
					ULS.SendTraceTag(139276u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "DiscussionListEventReceiver.GetFieldName: unexpected field name: {0}, for given guid : {1}", value, guid.ToString("D"));
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(139277u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "DiscussionListEventReceiver.GetFieldName: unexpected field guid received. id: " + guid.ToString("D") + ".error: " + ex.ToString());
			}
		}
		return value;
	}

	private static void AppendHash(StringBuilder builder, string str)
	{
		builder.AppendFormat("{0}:{1}_", str.Length.ToString(CultureInfo.InvariantCulture), (str != null) ? (">" + str + "<") : "<null>");
	}

	private static string GetEventName(SPEventReceiverType eventType)
	{
		string text = null;
		switch (eventType)
		{
		case SPEventReceiverType.ItemAdding:
			return "ItemAdded";
		case SPEventReceiverType.ItemAdded:
			return "ItemAdded";
		case SPEventReceiverType.ItemUpdating:
			return "ItemUpdated";
		case SPEventReceiverType.ItemUpdated:
			return "ItemUpdated";
		case SPEventReceiverType.ItemDeleting:
			return "ItemDeleted";
		case SPEventReceiverType.ItemDeleted:
			return "ItemDeleted";
		default:
			ULS.SendTraceTag(139278u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "DiscussionListEventReceiver.GetEventName: unexpected list event received");
			return "Unexpected event";
		}
	}

	private static bool HasItemId(SPEventReceiverType type)
	{
		if (type != SPEventReceiverType.ItemUpdating && type != SPEventReceiverType.ItemUpdated && type != SPEventReceiverType.ItemDeleting)
		{
			return type == SPEventReceiverType.ItemDeleted;
		}
		return true;
	}

	private static bool HasAfterProperties(SPEventReceiverType type)
	{
		if (type != SPEventReceiverType.ItemAdding && type != SPEventReceiverType.ItemAdded && type != SPEventReceiverType.ItemUpdating)
		{
			return type == SPEventReceiverType.ItemUpdated;
		}
		return true;
	}

	private static string ComputeHashHelper(SPList list, SPItemEventProperties properties, Guid[] fieldIds)
	{
		StringBuilder stringBuilder = new StringBuilder();
		AppendHash(stringBuilder, properties.ListId.ToString("D"));
		AppendHash(stringBuilder, GetEventName(properties.EventType));
		SPEventReceiverType type = properties.EventType;
		if (HasItemId(type))
		{
			AppendHash(stringBuilder, properties.ListItemId.ToString(CultureInfo.InvariantCulture));
		}
		if (HasAfterProperties(type))
		{
			Dictionary<string, Guid> dictionary = new Dictionary<string, Guid>();
			foreach (Guid guid in fieldIds)
			{
				string fieldName = GetFieldName(list, guid);
				if (!string.IsNullOrEmpty(fieldName))
				{
					dictionary[fieldName] = guid;
				}
			}
			foreach (DictionaryEntry afterProperty in properties.AfterProperties)
			{
				string text = (string)afterProperty.Key;
				if (dictionary.ContainsKey(text))
				{
					AppendHash(stringBuilder, text);
					string str = afterProperty.Value.ToString();
					AppendHash(stringBuilder, str);
				}
			}
		}
		return stringBuilder.ToString();
	}
}
