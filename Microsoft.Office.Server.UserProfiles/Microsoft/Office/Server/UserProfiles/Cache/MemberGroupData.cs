using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "MemberGroupData", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class MemberGroupData : Microsoft.Office.Server.UserProfiles.Cache.IDBCacheItem, IDisposable, IExtensibleDataObject
{
	private const char SourceAndSourceReferenceSeparator = ' ';

	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart("PartitionID")]
	public Guid PartitionID { get; internal set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.PrimaryKeyPart("ID")]
	internal long ID { get; set; }

	[Microsoft.Office.Server.UserProfiles.Cache.SecondarySearchOnlyKey("SourceAndSourceReference")]
	internal string SourceAndSourceReference => MergeSourceAndSourceReference(Source, SourceReference);

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("SID")]
	internal byte[] SID { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("Url")]
	internal string Url { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("DisplayName")]
	internal string DisplayName { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("MailNickName")]
	internal string MailNickName { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("Description")]
	internal string Description { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("Source")]
	internal Guid Source { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("SourceReference")]
	internal string SourceReference { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("MemberCount")]
	internal long MemberCount { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("LastUpdate")]
	internal DateTime LastUpdate { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("UserCreated")]
	internal bool UserCreated { get; set; }

	[DataMember]
	[Microsoft.Office.Server.UserProfiles.Cache.NonKey("DSGroupType")]
	internal long DSGroupType { get; set; }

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

	internal static string MergeSourceAndSourceReference(Guid source, string sourceReference)
	{
		return source.ToString() + ' ' + sourceReference;
	}

	internal static bool SplitSourceAndSourceReference(string sourceAndSourceReference, out Guid source, out string sourceReference)
	{
		source = Guid.Empty;
		sourceReference = string.Empty;
		try
		{
			int num = sourceAndSourceReference.IndexOf(' ');
			if (num > 0)
			{
				source = new Guid(sourceAndSourceReference.Substring(0, num));
			}
			sourceReference = sourceAndSourceReference.Substring(checked(num + 1));
			return true;
		}
		catch (Exception ex)
		{
			if (ex is ArgumentOutOfRangeException || ex is FormatException || ex is OverflowException)
			{
				return false;
			}
			throw;
		}
	}
}
