using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "UserMembershipData", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class UserMembershipData : Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem, IDisposable, IExtensibleDataObject
{
	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart("PartitionID")]
	public Guid PartitionID { get; internal set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart("ID")]
	internal long ID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("RecordID")]
	internal long RecordID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.SecondaryKey("MemberGroupID")]
	internal long MemberGroupID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("GroupType")]
	internal int GroupType { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("GroupTitle")]
	internal string GroupTitle { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("ItemSecurity")]
	internal int ItemSecurity { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("IsExpanded")]
	internal bool IsExpanded { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.UserProfiles.Cache.MemberGroupData MemberGroupData { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.UserProfiles.Cache.UserData UserData { get; set; }

	object Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem.OtherPrimaryKey => ID;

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
