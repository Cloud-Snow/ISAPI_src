using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "UserSearchCriteria", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class UserSearchCriteria : Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria, IDisposable, IExtensibleDataObject
{
	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember]
	public string SearchColumn { get; private set; }

	[DataMember]
	public Guid PartitionID { get; private set; }

	[DataMember]
	internal bool AllowAlternateAccountName { get; set; }

	[DataMember]
	public Guid CorrelationID { get; private set; }

	public IList SearchList => SearchColumn switch
	{
		"RecordID" => RecordIDCollection, 
		"Email" => EmailCollection, 
		"UserID" => UserIDCollection, 
		"NTName" => NTNameCollection, 
		"SID" => SIDCollection, 
		_ => null, 
	};

	[DataMember]
	private List<Guid> UserIDCollection { get; set; }

	[DataMember]
	private List<string> NTNameCollection { get; set; }

	[DataMember]
	private List<byte[]> SIDCollection { get; set; }

	[DataMember]
	private List<long> RecordIDCollection { get; set; }

	[DataMember]
	private List<string> EmailCollection { get; set; }

	internal UserSearchCriteria(string searchColumn, Guid partitionID, Guid correlationID, IList searchList)
	{
		PartitionID = partitionID;
		CorrelationID = correlationID;
		SearchColumn = searchColumn;
		switch (SearchColumn)
		{
		case "RecordID":
			if (!searchList.GetType().Equals(typeof(List<long>)))
			{
				throw new ArgumentException(null, "searchList");
			}
			RecordIDCollection = (List<long>)searchList;
			break;
		case "UserID":
			if (!searchList.GetType().Equals(typeof(List<Guid>)))
			{
				throw new ArgumentException(null, "searchList");
			}
			UserIDCollection = (List<Guid>)searchList;
			break;
		case "NTName":
			if (!searchList.GetType().Equals(typeof(List<string>)))
			{
				throw new ArgumentException(null, "searchList");
			}
			NTNameCollection = (List<string>)searchList;
			break;
		case "Email":
			if (!searchList.GetType().Equals(typeof(List<string>)))
			{
				throw new ArgumentException(null, "searchList");
			}
			EmailCollection = (List<string>)searchList;
			break;
		case "SID":
			if (!searchList.GetType().Equals(typeof(List<byte[]>)))
			{
				throw new ArgumentException(null, "searchList");
			}
			SIDCollection = (List<byte[]>)searchList;
			break;
		default:
			throw new ArgumentException(null, "searchColumn");
		}
		AllowAlternateAccountName = true;
	}

	public void Dispose()
	{
		if (RecordIDCollection != null)
		{
			RecordIDCollection.Clear();
		}
		if (NTNameCollection != null)
		{
			NTNameCollection.Clear();
		}
		if (EmailCollection != null)
		{
			EmailCollection.Clear();
		}
		if (UserIDCollection != null)
		{
			UserIDCollection.Clear();
		}
		if (SIDCollection != null)
		{
			SIDCollection.Clear();
		}
	}
}
