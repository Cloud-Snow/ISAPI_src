using System;
using System.Collections;

namespace Microsoft.Office.Server.UserProfiles.Cache;

internal class PartitionData
{
	internal Hashtable m_PropertyIdToNameMapForPartition;

	internal Hashtable m_PropertyNameToIdMapForPartition;

	internal string m_ExtendedPropertyIDs;

	internal string m_AllPropertyIDs;

	internal DateTime m_TimeOfLatestChangeSeenUTC;

	internal long m_TokenOfLatestChangeSeen;

	internal PartitionData()
	{
		m_PropertyIdToNameMapForPartition = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_PropertyNameToIdMapForPartition = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_TimeOfLatestChangeSeenUTC = DateTime.UtcNow;
	}
}
