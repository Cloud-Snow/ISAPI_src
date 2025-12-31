using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "UserData", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class UserData : Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem, IDisposable, IExtensibleDataObject
{
	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart("PartitionID")]
	public Guid PartitionID { get; internal set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart("RecordID")]
	internal long RecordID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("UserID")]
	internal Guid UserID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("NTName")]
	internal string NTName { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("Email")]
	internal string Email { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("SID")]
	internal byte[] SID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("SipAddress")]
	internal string SipAddress { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("PreferredName")]
	internal string PreferredName { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("PictureUrl")]
	internal string PictureUrl { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("MasterRecordID")]
	internal long MasterRecordID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("ProfileSubtypeID")]
	internal int ProfileSubtypeID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("LastUpdate")]
	internal DateTime LastUpdate { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("Title")]
	internal string Title { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("Department")]
	internal string Department { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("PersonalSpace")]
	internal string PersonalSpace { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-FeedIdentifier")]
	internal string FeedIdentifier { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PrivacyActivity")]
	internal int FeedPrivacyActivity { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PrivacyPeople")]
	internal bool IsPeopleListPublic { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-EmailOptin")]
	internal int EmailOptin { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-StatusNotes")]
	internal string StatusNote { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PersonalSiteCapabilities")]
	internal int PersonalSiteCapabilities { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-O15FirstRunExperience")]
	internal int O15FirstRunExperience { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PersonalSiteInstantiationState")]
	internal int PersonalSiteInstantiationState { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PictureTimestamp")]
	internal string PictureTimestamp { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PicturePlaceholderState")]
	internal int PicturePlaceholderState { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PictureExchangeSyncState")]
	internal int PictureExchangeSyncState { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PersonalSiteFirstCreationTime")]
	internal DateTime PersonalSiteFirstCreationTime { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PersonalSiteLastCreationTime")]
	internal DateTime PersonalSiteLastCreationTime { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PersonalSiteNumberOfRetries")]
	internal int PersonalSiteNumberOfRetries { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-PersonalSiteFirstCreationError")]
	internal string PersonalSiteFirstCreationError { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("OfficeGraphEnabled")]
	internal bool OfficeGraphEnabled { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-UserType")]
	internal int UserType { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-HideFromAddressLists")]
	internal bool HideFromAddressLists { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("SPS-RecipientTypeDetails")]
	internal long RecipientTypeDetails { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("DelveFlags")]
	internal int DelveFlags { get; set; }

	[DataMember(Order = 2)]
	[Microsoft.Office.Server.UserProfiles.Cache.ExtendedProperty("PulseMRUPeople")]
	internal string PulseMRUPeople { get; set; }

	object Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem.OtherPrimaryKey => RecordID;

	object Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem.PrimaryKey => new object[2]
	{
		PartitionID,
		((Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem)this).OtherPrimaryKey.ToString()
	};

	public void Dispose()
	{
	}

	void Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem.InitializeAfterEmptyCreate(Microsoft.Office.Server.UserProfiles.Cache.IDBCache idbCache)
	{
	}
}
