using System.Collections.Generic;
using System.Collections.ObjectModel;

namespace Microsoft.SharePoint.Client;

public sealed class SimpleDataTable
{
	private Collection<Dictionary<string, object>> m_rows;

	public Collection<Dictionary<string, object>> Rows
	{
		get
		{
			if (m_rows == null)
			{
				m_rows = new Collection<Dictionary<string, object>>();
			}
			return m_rows;
		}
	}
}
