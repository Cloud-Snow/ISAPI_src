using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "MemberGroupSearchCriteria", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class MemberGroupSearchCriteria : Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria, IDisposable, IExtensibleDataObject
{
	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember]
	internal List<long> GroupIDList { get; private set; }

	[DataMember]
	internal List<string> SourceReferenceList { get; private set; }

	[DataMember]
	internal Guid Source { get; private set; }

	[DataMember]
	public string SearchColumn { get; private set; }

	[DataMember]
	public Guid PartitionID { get; private set; }

	[DataMember]
	public Guid CorrelationID { get; private set; }

	public IList SearchList => SearchColumn switch
	{
		"ID" => GroupIDList, 
		"SourceAndSourceReference" => MakeSourceAndSourceReferenceList(), 
		_ => null, 
	};

	private MemberGroupSearchCriteria(string searchColumn, Guid partitionID, Guid correlationID)
	{
		PartitionID = partitionID;
		CorrelationID = correlationID;
		SearchColumn = searchColumn;
	}

	internal MemberGroupSearchCriteria(List<long> groupIDList, Guid partitionID, Guid correlationID)
		: this("ID", partitionID, correlationID)
	{
		GroupIDList = groupIDList;
	}

	internal MemberGroupSearchCriteria(Guid source, List<string> sourceReferenceList, Guid partitionID, Guid correlationID)
		: this("SourceAndSourceReference", partitionID, correlationID)
	{
		Source = source;
		SourceReferenceList = sourceReferenceList;
	}

	private List<string> MakeSourceAndSourceReferenceList()
	{
		List<string> list = new List<string>();
		foreach (string sourceReference in SourceReferenceList)
		{
			if (string.IsNullOrEmpty(sourceReference))
			{
				list.Add(null);
			}
			else
			{
				list.Add(Microsoft.Office.Server.UserProfiles.Cache.MemberGroupData.MergeSourceAndSourceReference(Source, sourceReference));
			}
		}
		return list;
	}

	public void Dispose()
	{
	}
}
