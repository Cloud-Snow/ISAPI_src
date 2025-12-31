using System.Collections;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileResultEnumerable : IEnumerable
{
	private Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization m_node;

	public ProfileResultEnumerable(Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization node)
	{
		m_node = node;
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		ArrayList arrayList = new ArrayList();
		if (m_node.SearchResult != null && m_node.SearchResult.Count > 0)
		{
			foreach (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase item in m_node.SearchResult)
			{
				arrayList.Add(item);
			}
		}
		return arrayList.GetEnumerator();
	}
}
