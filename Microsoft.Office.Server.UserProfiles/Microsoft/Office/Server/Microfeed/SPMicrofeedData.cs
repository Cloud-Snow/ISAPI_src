using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.ReputationModel;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedData", ServerTypeId = "9B70D32C-7B10-490A-8A54-9F4E17B34288")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPMicrofeedData
{
	private static string[] FieldsRequiringSchemaValidation = new string[5] { "RemoteLocation", "MediaPreviewWidth", "MediaPreviewHeight", "MediaActionWidth", "MediaActionHeight" };

	private string Liker;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation likeOperation;

	private int maxPeopleListSize;

	private IList<string> m_propsChanged;

	private bool m_promoteDefinitionToPrivateFolder;

	private IDictionary<string, object> m_props;

	private SPListItem m_item;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedStore m_store;

	private Version m_version = new Version(15, 0, 3713, 0);

	private string m_urlPrefix;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier m_storeIdentifier;

	internal SPListItem AttachedExternalItem { get; set; }

	public object this[string key]
	{
		get
		{
			if (m_props.ContainsKey(key))
			{
				return m_props[key];
			}
			return null;
		}
		set
		{
			m_propsChanged.Add(key);
			m_props[key] = value;
		}
	}

	public string UrlPrefix
	{
		get
		{
			if (string.IsNullOrEmpty(m_urlPrefix))
			{
				try
				{
					if (m_item == null)
					{
						throw new InvalidOperationException();
					}
					m_urlPrefix = m_item.Attachments.UrlPrefix;
				}
				catch
				{
				}
			}
			return m_urlPrefix;
		}
	}

	public SPListItem ListItem
	{
		get
		{
			return m_item;
		}
		set
		{
			m_item = value;
		}
	}

	public bool NewPost { get; set; }

	public bool PromoteDefinitionToPrivateFolder
	{
		get
		{
			return m_promoteDefinitionToPrivateFolder;
		}
		set
		{
			m_promoteDefinitionToPrivateFolder = value;
		}
	}

	public string Owner => (string)this["RootPostOwnerID"];

	[ClientCallable]
	public MicroBlogType ItemType
	{
		get
		{
			return (MicroBlogType)this["MicroBlogType"];
		}
		set
		{
			this["MicroBlogType"] = (int)value;
		}
	}

	[ClientCallable]
	public string Version
	{
		get
		{
			return m_version.ToString();
		}
		set
		{
			m_version = new Version(value);
		}
	}

	[ClientCallable]
	public DateTime Modified { get; set; }

	[ClientCallable]
	public DateTime Created { get; set; }

	[ClientCallable]
	public IDictionary<string, object> Data
	{
		get
		{
			return m_props;
		}
		set
		{
			m_props = value;
			m_propsChanged = new List<string>();
			foreach (string key in m_props.Keys)
			{
				m_propsChanged.Add(key);
			}
		}
	}

	[ClientCallable]
	public int DefinitionId
	{
		get
		{
			if (this["DefinitionId"] == null)
			{
				return -1;
			}
			return (int)this["DefinitionId"];
		}
		set
		{
			this["DefinitionId"] = value;
		}
	}

	[ClientCallable]
	public string TargetIdentifier
	{
		get
		{
			if (m_storeIdentifier != null)
			{
				return m_storeIdentifier.ToString();
			}
			return string.Empty;
		}
		set
		{
			m_storeIdentifier = Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(value);
		}
	}

	internal IList<string> PropsChanged => m_propsChanged;

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier StoreIdentifier
	{
		get
		{
			return m_storeIdentifier;
		}
		set
		{
			m_storeIdentifier = value;
		}
	}

	[ClientCallable]
	public void AddAttachment(string name, byte[] bytes)
	{
		m_store.AttachTo(this, name, bytes);
	}

	internal List<string> GetLikers(int max = 0)
	{
		using (new SPMonitoredScope("SPMicrofeedData.GetLikers"))
		{
			ULS.SendTraceTag(2364437u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.GetLikers() Requesting {0}{1}{2} Likers from MVL", (max == 0) ? "" : "up to", max, (max == 0) ? " or more" : "");
			List<string> list = new List<string>();
			try
			{
				List<string> likerAccountNames = ElevatedPrivilegesHelper.GetLikerAccountNames(ListItem, max);
				if (likerAccountNames != null)
				{
					int num = 0;
					foreach (string item in likerAccountNames)
					{
						string text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(item);
						list.Add(text);
						ULS.SendTraceTag(2364438u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.VerboseEx, "SPMicrofeedData.GetLikers() MVL[{0}] {1}  {2}", checked(num++), item, text);
					}
				}
				ULS.SendTraceTag(2364439u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.GetLikers() returning {0} Likers from MVL", list.Count);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2364440u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedData.GetLikers() suppressing exception {0} at {1} ", ex.Message, ex.StackTrace);
			}
			return list;
		}
	}

	internal void SetLiker(string liker, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation likeOp, int currentPeopleCount, int peopleListMax)
	{
		Liker = liker;
		likeOperation = likeOp;
		maxPeopleListSize = peopleListMax;
		ULS.SendTraceTag(2364441u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.SetLiker() PeopleCount {0} {1} {2} peopleListMax {3} ", currentPeopleCount, Liker, likeOperation, maxPeopleListSize);
	}

	internal void SetLike(SPListItem item)
	{
		int num = 0;
		if (likeOperation != Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like && likeOperation != Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike)
		{
			return;
		}
		try
		{
			SPUser sPUser = item.Web.EnsureUser(Liker);
			int iD = sPUser.ID;
			num = ElevatedPrivilegesHelper.SetLike(item, likeOperation == Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like, iD, Liker, performElevatedUpdate: false);
			int num2 = (int)this["PeopleCount"];
			if (num != num2)
			{
				ULS.SendTraceTag(2364442u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedData.SetLike() Count Mismatch:  SPListitem.Likers {0} PeopleCount {1}", num, num2);
			}
			Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList sPMicrofeedParticipantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList((string)this["PeopleList"]);
			if ((num2 > sPMicrofeedParticipantList.Count || num2 != num) && sPMicrofeedParticipantList.Count < maxPeopleListSize)
			{
				ULS.SendTraceTag(2364443u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.SetLike() SPListitem.Likers {0} PeopleCount {1} PeopleList.Count {2}", num, num2, sPMicrofeedParticipantList.Count);
				sPMicrofeedParticipantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(GetLikers(maxPeopleListSize));
			}
			ULS.SendTraceTag(2364444u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.SetLike({0})  SPListitem.Likers {1} PeopleCount {2} ParticipantList.Count {3})", likeOperation, num, num2, (sPMicrofeedParticipantList.Count < maxPeopleListSize) ? sPMicrofeedParticipantList.Count : maxPeopleListSize);
			this["PeopleList"] = sPMicrofeedParticipantList.ToString(maxPeopleListSize);
			this["PeopleCount"] = num;
		}
		catch (SPException ex)
		{
			if (likeOperation == Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like && ex.ErrorCode == 3)
			{
				ULS.SendTraceTag(2364445u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.SetLike({1}) UserAlreadyLiked, suppressing Exception {0}", ex.Message, likeOperation);
				return;
			}
			if (likeOperation == Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike && ex.ErrorCode == 5)
			{
				ULS.SendTraceTag(2364446u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedData.SetLike({1}) UserAlreadyUnLiked, suppressing Exception {0}", ex.Message, likeOperation);
				return;
			}
			ULS.SendTraceTag(2364447u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "SPMicrofeedData.SetLike() Exception {0}", ex.ToString());
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidLikeRequest);
		}
	}

	internal void SetListItemFields(SPListItem item)
	{
		SetLike(item);
		using (new SPMonitoredScope("SPMicrofeedStore.SetListItemFields: " + TargetIdentifier))
		{
			TaxonomyField field = item.Fields[MBUtilities.HashTagsFieldGuid] as TaxonomyField;
			foreach (string key in m_propsChanged)
			{
				string[] fieldsRequiringSchemaValidation = FieldsRequiringSchemaValidation;
				Func<string, bool> predicate = (string f) => string.Equals(f, key, StringComparison.OrdinalIgnoreCase);
				string text = fieldsRequiringSchemaValidation.FirstOrDefault(predicate);
				if (string.IsNullOrEmpty(text) || item.Fields.ContainsFieldWithStaticName(text))
				{
					if (key == "HashTags")
					{
						SetTaxonomyField(item, (string)m_props[key], field);
					}
					else
					{
						item[key] = m_props[key];
					}
				}
			}
			m_propsChanged.Clear();
		}
	}

	private static void SetTaxonomyField(SPListItem item, string fieldValue, TaxonomyField field)
	{
		if (field != null)
		{
			TaxonomyFieldValueCollection taxonomyFieldValueCollection = new TaxonomyFieldValueCollection(field);
			taxonomyFieldValueCollection.PopulateFromLabelGuidPairs(fieldValue);
			field.SetFieldValue(item, taxonomyFieldValueCollection);
		}
	}

	private static string GetTaxonomyFieldValue(SPListItem item)
	{
		if (item != null && item[MBUtilities.HashTagsFieldGuid] is TaxonomyFieldValueCollection taxonomyFieldValueCollection)
		{
			object obj = item[MBUtilities.HashTagsHTFieldName];
			string text = "";
			if (obj != null)
			{
				text = obj.ToString();
			}
			if (!string.IsNullOrEmpty(text))
			{
				string[] array = text.Split(';');
				if (array.Length != taxonomyFieldValueCollection.Count)
				{
					return taxonomyFieldValueCollection.ToString();
				}
				try
				{
					StringBuilder stringBuilder = new StringBuilder();
					int num = 0;
					foreach (TaxonomyFieldValue item2 in taxonomyFieldValueCollection)
					{
						stringBuilder.Append(item2.Label);
						stringBuilder.Append("|");
						stringBuilder.Append(array[num].Split('|')[1]);
						num = checked(num + 1);
						if (taxonomyFieldValueCollection.Count != num)
						{
							stringBuilder.Append(";");
						}
					}
					return stringBuilder.ToString();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(2487522u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMicrofeedStore.GetTaxonomyFieldValue threw exception.  Defaulting to value collection. Exception:[{0}]", ex.ToString());
					return taxonomyFieldValueCollection.ToString();
				}
			}
			return "";
		}
		return "";
	}

	internal void UpdateFromListItem(SPListItem item, string[] fieldList)
	{
		using (new SPMonitoredScope("SPMicrofeedStore.UpdateFromListItem"))
		{
			string text = string.Empty;
			try
			{
				foreach (string text2 in fieldList)
				{
					text = text2;
					if (text2.Equals("HashTags"))
					{
						m_props[text2] = GetTaxonomyFieldValue(item);
					}
					else
					{
						m_props[text2] = item[text2];
					}
				}
			}
			catch
			{
				ULS.SendTraceTag(2380898u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPMicrofeedStore.UpdateFromListItem: Expected field '{0}' not found in list item, verify fieldList paramter.", text);
			}
			Modified = MBUtilities.GetUTCDateTimeFromListItem(item, SPBuiltInFieldId.Modified, !NewPost);
			Created = MBUtilities.GetUTCDateTimeFromListItem(item, SPBuiltInFieldId.Created, !NewPost);
			m_item = item;
			RefreshTargetIdentifier(m_item);
			m_propsChanged.Clear();
		}
	}

	internal void RefreshTargetIdentifier(SPListItem item)
	{
		string text = string.Empty;
		if (!string.IsNullOrEmpty(TargetIdentifier))
		{
			text = Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(TargetIdentifier).ToString();
		}
		else if (m_storeIdentifier != null)
		{
			text = m_storeIdentifier.ToString();
		}
		if (!string.IsNullOrEmpty(text))
		{
			string targetIdentifierForItem = Microsoft.Office.Server.Microfeed.SPMicrofeedBWCHelper.GetTargetIdentifierForItem(text, item.UniqueId, item.ID);
			if (!string.Equals(TargetIdentifier, targetIdentifierForItem, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1958545u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPMicrofeedStore.UpdateFromListItem Updating TargetIdentifier: Original:[{0}], New Identifier: [{1}]", TargetIdentifier, targetIdentifierForItem);
				TargetIdentifier = targetIdentifierForItem;
			}
		}
	}

	public void IncrementUnreadAtMentionCount(string account)
	{
		m_store.IncrementUnreadAtMentionCount(account);
	}

	public SPMicrofeedData(Microsoft.Office.Server.Microfeed.SPMicrofeedStore store)
		: this(store, new Dictionary<string, object>())
	{
	}

	[ClientCallable]
	public SPMicrofeedData(Microsoft.Office.Server.Microfeed.SPMicrofeedStore store, IDictionary<string, object> props)
	{
		m_store = store;
		m_props = props;
		m_propsChanged = new List<string>();
		m_promoteDefinitionToPrivateFolder = false;
	}

	[ClientCallable]
	public void Update()
	{
		m_store.HandleUpdate(this, systemUpdate: false);
	}

	[ClientCallable]
	public void SystemUpdate()
	{
		m_store.HandleUpdate(this, systemUpdate: true);
	}

	public void Delete()
	{
		m_store.HandleDelete(this);
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedData ToServer(Microsoft.Office.Server.Microfeed.SPMicrofeedStore store, MicrofeedData postData)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedData sPMicrofeedData = new Microsoft.Office.Server.Microfeed.SPMicrofeedData(store, postData.Data);
		sPMicrofeedData.Created = postData.Created;
		sPMicrofeedData.Modified = postData.Modified;
		sPMicrofeedData.TargetIdentifier = postData.TargetIdentifier;
		sPMicrofeedData.Version = postData.Version;
		return sPMicrofeedData;
	}
}
