using System;
using System.Collections;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract(Name = "UserMembershipSearchCriteria", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal sealed class UserMembershipSearchCriteria : Microsoft.Office.Server.UserProfiles.Cache.IDBCacheSearchCriteria, IDisposable, IExtensibleDataObject
{
	internal const int UnlimitedResults = 0;

	public ExtensionDataObject ExtensionData { get; set; }

	[DataMember]
	internal long LookupID { get; private set; }

	[DataMember]
	internal long MaxResults { get; private set; }

	[DataMember]
	public string SearchColumn { get; private set; }

	[DataMember]
	public Guid PartitionID { get; private set; }

	[DataMember]
	public Guid CorrelationID { get; private set; }

	public IList SearchList => null;

	internal UserMembershipSearchCriteria(string searchColumn, Guid partitionID, Guid correlationID, long lookupID, int maxResults)
	{
		if (searchColumn != "RecordID" || searchColumn != "MemberGroupID")
		{
			throw new ArgumentException(null, "searchColumn");
		}
		PartitionID = partitionID;
		CorrelationID = correlationID;
		SearchColumn = searchColumn;
		LookupID = lookupID;
		MaxResults = maxResults;
	}

	internal UserMembershipSearchCriteria(string searchColumn, Guid partitionID, Guid correlationID, long lookupID)
		: this(searchColumn, partitionID, correlationID, lookupID, 0)
	{
	}

	public void Dispose()
	{
	}
}
