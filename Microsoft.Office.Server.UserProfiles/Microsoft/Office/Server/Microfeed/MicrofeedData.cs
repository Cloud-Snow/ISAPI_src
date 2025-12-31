using System;
using System.IO;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "MFP", Namespace = "http://Microsoft/Office/Server/Microfeed")]
[KnownType(typeof(Microsoft.Office.Server.Microfeed.SPMicrofeedContentData))]
[KnownType(typeof(Microsoft.Office.Server.Microfeed.SPMicrofeedDataCollection))]
[KnownType(typeof(SPMicrofeedLink))]
internal sealed class MicrofeedData : IExtensibleDataObject
{
	internal object EntrySecondaryData1;

	internal object EntrySecondaryData2;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList participantList;

	private ExtensionDataObject extensionDataObject_value;

	[DataMember(Name = "a")]
	internal DateTime Created { get; set; }

	[DataMember(Name = "b")]
	internal DateTime Modified { get; set; }

	[DataMember(Name = "c")]
	internal int PostID { get; set; }

	[DataMember(Name = "d")]
	internal Guid UniqueID { get; set; }

	[DataMember(Name = "e")]
	internal int RootPostID { get; set; }

	[DataMember(Name = "f")]
	internal Guid RootPostUniqueID { get; set; }

	[DataMember(Name = "g", EmitDefaultValue = false)]
	internal int MicroBlogType { get; set; }

	[DataMember(Name = "h")]
	internal string PostSource { get; set; }

	[DataMember(Name = "i", EmitDefaultValue = false)]
	internal string Content { get; set; }

	[DataMember(Name = "j", EmitDefaultValue = false)]
	internal string ContentData { get; set; }

	[DataMember(Name = "k")]
	internal int Attributes { get; set; }

	[DataMember(Name = "l", EmitDefaultValue = false)]
	internal int ReplyCount { get; set; }

	[DataMember(Name = "m", EmitDefaultValue = false)]
	internal int PeopleCount { get; set; }

	[DataMember(Name = "n", EmitDefaultValue = false)]
	internal string PeopleList { get; set; }

	[DataMember(Name = "o")]
	internal string AuthorID { get; set; }

	[DataMember(Name = "p")]
	internal string RootPostOwnerID { get; set; }

	[DataMember(Name = "q", EmitDefaultValue = false)]
	internal SPMicrofeedLink MediaLink { get; set; }

	[DataMember(Name = "r", EmitDefaultValue = false)]
	internal string ReferenceID { get; set; }

	[DataMember(Name = "s", EmitDefaultValue = false)]
	internal int DefinitionID { get; set; }

	[DataMember(Name = "t", EmitDefaultValue = false)]
	internal string PostSourceUri { get; set; }

	[DataMember(Name = "u", EmitDefaultValue = false)]
	internal string RemoteLocation { get; set; }

	internal string EMailSubscribers { get; set; }

	internal string EMailUnsubscribed { get; set; }

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList ParticipantList
	{
		get
		{
			if (participantList == null)
			{
				participantList = new Microsoft.Office.Server.Microfeed.SPMicrofeedParticipantList(PeopleList);
			}
			return participantList;
		}
	}

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataObject_value;
		}
		set
		{
			extensionDataObject_value = value;
		}
	}

	internal MicrofeedData()
	{
	}

	internal MicrofeedData(SPMicrofeedPost post)
	{
		if (null == post)
		{
			throw new ArgumentNullException("post");
		}
		Created = post.Created.ToUniversalTime();
		Modified = post.Modified.ToUniversalTime();
		PostID = post.PostID;
		ReferenceID = post.ReferenceID;
		UniqueID = post.UniqueID;
		RootPostID = post.RootPostID;
		RootPostUniqueID = post.RootPostUniqueID;
		MicroBlogType = (int)post.MicroBlogType;
		PostSource = post.PostSource;
		PostSourceUri = MBUtilities.UriToString(post.PostSourceUri);
		Content = post.Content;
		ContentData = ((post.ContentDataCollection.ContentDataCollection.Count == 0) ? string.Empty : Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection>.ToDcsString(post.ContentDataCollection));
		Attributes = (int)post.Attributes;
		ReplyCount = post.ReplyCount;
		PeopleCount = post.PeopleCount;
		PeopleList = post.PeopleList;
		MediaLink = post.MediaLink;
		DefinitionID = post.DefinitionId;
		EMailSubscribers = (string.IsNullOrWhiteSpace(post.EMailSubscribers) ? string.Empty : post.EMailSubscribers);
		EMailUnsubscribed = (string.IsNullOrWhiteSpace(post.EMailUnsubscribed) ? string.Empty : post.EMailUnsubscribed);
		AuthorID = ((post.Author.EntityType == MicroBlogEntityType.User) ? post.Author.AccountName : post.Author.Identifier);
		RootPostOwnerID = ((post.RootPostOwner.EntityType == MicroBlogEntityType.User) ? post.RootPostOwner.AccountName : post.RootPostOwner.Identifier);
	}

	internal MicrofeedData(Microsoft.Office.Server.Microfeed.SPMicrofeedData postData)
	{
		if (postData == null)
		{
			throw new ArgumentNullException("postData");
		}
		checked
		{
			using (new SPMonitoredScope("MicrofeedData(SPMicrofeedData postData)"))
			{
				RootPostID = (int)postData["RootPostID"];
				RootPostUniqueID = new Guid((string)postData["RootPostUniqueID"]);
				MicroBlogType = (int)postData["MicroBlogType"];
				PostSource = (string)postData["PostSource"];
				PostSourceUri = (string)postData["PostSourceUri"];
				Content = (string)postData["Content"];
				ContentData = (string)postData["ContentData"];
				Attributes = (int)postData["Attributes"];
				ReplyCount = (int)postData["ReplyCount"];
				PeopleCount = (int)postData["PeopleCount"];
				PeopleList = (string)postData["PeopleList"];
				EMailSubscribers = (string)postData["eMailSubscribers"];
				EMailUnsubscribed = (string)postData["eMailUnsubscribed"];
				AuthorID = (string)postData["PostAuthor"];
				RootPostOwnerID = (string)postData["RootPostOwnerID"];
				ReferenceID = (string)postData["ReferenceID"];
				RemoteLocation = (string)postData["RemoteLocation"];
				_ = postData.Modified;
				Modified = new DateTime(postData.Modified.Ticks, DateTimeKind.Utc);
				_ = postData.Created;
				Created = new DateTime(postData.Created.Ticks, DateTimeKind.Utc);
				EntrySecondaryData1 = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.FromDcsString((string)postData["RefRoot"]);
				EntrySecondaryData2 = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.FromDcsString((string)postData["RefReply"]);
				if (postData["MediaLinkType"] != null && (SPMicrofeedLinkType)postData["MediaLinkType"] != SPMicrofeedLinkType.None)
				{
					string fieldValue = (string)postData["MediaLinkURI"];
					MediaLink = new SPMicrofeedLink((SPMicrofeedLinkType)postData["MediaLinkType"], new SPFieldUrlValue(fieldValue));
					MediaLink.Description = (string)postData["MediaLinkDescription"];
					string text = (string)postData["MediaLinkUISnippet"];
					if (!string.IsNullOrWhiteSpace(text))
					{
						SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(text);
						MediaLink.PreviewPictureUrl = new Uri(sPFieldUrlValue.Url);
					}
					string text2 = (string)postData["MediaLinkContentURI"];
					if (!string.IsNullOrWhiteSpace(text2))
					{
						SPFieldUrlValue sPFieldUrlValue2 = new SPFieldUrlValue(text2);
						MediaLink.ContentUri = new Uri(sPFieldUrlValue2.Url);
					}
					MediaLink.Length = (uint)(int)postData["MediaLength"];
					MediaLink.Width = (uint)(int)postData["MediaWidth"];
					MediaLink.Height = (uint)(int)postData["MediaHeight"];
					MediaLink.PreviewWidth = SafeGetUIntField(postData, "MediaPreviewWidth");
					MediaLink.PreviewHeight = SafeGetUIntField(postData, "MediaPreviewHeight");
					object obj = postData["MediaActionClickKind"];
					if (obj != null)
					{
						MediaLink.ClickAction = new SPMicrofeedLinkAction();
						MediaLink.ClickAction.Kind = (SPMicrofeedLinkActionKind)obj;
						MediaLink.ClickAction.Width = SafeGetUIntField(postData, "MediaActionWidth");
						MediaLink.ClickAction.Height = SafeGetUIntField(postData, "MediaActionHeight");
						string text3 = (string)postData["MediaActionClickUrl"];
						if (!string.IsNullOrWhiteSpace(text3))
						{
							SPFieldUrlValue sPFieldUrlValue3 = new SPFieldUrlValue(text3);
							MediaLink.ClickAction.ActionUri = new Uri(sPFieldUrlValue3.Url);
						}
					}
				}
				Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = postData.StoreIdentifier;
				if (storeIdentifier != null)
				{
					PostID = storeIdentifier.PostId;
					UniqueID = storeIdentifier.UniqueId;
					if ((MicroBlogType & 0x1FA) != 0)
					{
						RootPostID = PostID;
						RootPostUniqueID = UniqueID;
					}
					DefinitionID = (int)postData["DefinitionId"];
					return;
				}
				ULS.SendTraceTag(2476243u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicrofeedData(SPMicrofeedData postData) null postData.StoreIdentifier: AuthorId - [{0}], MicroBlogType - [{1}]", AuthorID, MicroBlogType);
				throw new InvalidDataException("Null StoreIdentifier found: AuthorId - " + AuthorID + ", MicroBlogType - " + MicroBlogType);
			}
		}
	}

	private static uint SafeGetUIntField(Microsoft.Office.Server.Microfeed.SPMicrofeedData postData, string name)
	{
		object obj = postData[name];
		if (obj == null)
		{
			return 0u;
		}
		return checked((uint)(int)obj);
	}

	internal void AddPostParticipantsToCacheEntry(Microsoft.Office.Server.FeedCache.FeedCacheEntry cacheEntry)
	{
		if ((MicroBlogType & 0x46) != 0)
		{
			cacheEntry.AddParticipants(AuthorID);
			cacheEntry.AddParticipants(RootPostOwnerID);
			cacheEntry.AddParticipants(ParticipantList);
		}
		checked
		{
			if (!string.IsNullOrWhiteSpace(ContentData))
			{
				Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection sPMicrofeedContentDataCollection = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection>.FromDcsString(ContentData);
				if (sPMicrofeedContentDataCollection.ContentDataCollection.Count > 0)
				{
					cacheEntry.AddParticipants(sPMicrofeedContentDataCollection.AccountNames());
					cacheEntry.SecurityTrim += sPMicrofeedContentDataCollection.TrimmableContentData().Count;
				}
			}
		}
	}

	public override bool Equals(object obj)
	{
		if (!(obj is Microsoft.Office.Server.Microfeed.MicrofeedData microfeedData))
		{
			return false;
		}
		if (base.Equals(obj))
		{
			return UniqueID == microfeedData.UniqueID;
		}
		return false;
	}

	public bool Equals(Microsoft.Office.Server.Microfeed.MicrofeedData p)
	{
		if (base.Equals(p))
		{
			return UniqueID == p.UniqueID;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return UniqueID.GetHashCode();
	}

	public static bool operator ==(Microsoft.Office.Server.Microfeed.MicrofeedData a, Microsoft.Office.Server.Microfeed.MicrofeedData b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return true;
		}
		if ((object)a == null || (object)b == null)
		{
			return false;
		}
		return a.UniqueID == b.UniqueID;
	}

	public static bool operator !=(Microsoft.Office.Server.Microfeed.MicrofeedData a, Microsoft.Office.Server.Microfeed.MicrofeedData b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return false;
		}
		if ((object)a == null || (object)b == null)
		{
			return true;
		}
		return !(a.UniqueID == b.UniqueID);
	}
}
