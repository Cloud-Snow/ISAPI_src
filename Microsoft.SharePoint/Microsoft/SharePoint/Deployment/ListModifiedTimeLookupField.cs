using System;

namespace Microsoft.SharePoint.Deployment;

internal sealed class ListModifiedTimeLookupField : ListLookupField
{
	private DateTime m_lastTimeModified;

	internal DateTime LastTimeModified
	{
		get
		{
			return m_lastTimeModified;
		}
		set
		{
			m_lastTimeModified = value;
		}
	}

	internal ListModifiedTimeLookupField(Guid webId, Guid listId, DateTime lastModified)
		: base(webId, listId, Guid.Empty, null, null)
	{
		LastTimeModified = lastModified;
	}
}
