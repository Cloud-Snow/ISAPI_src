using System.Collections;
using System.Web.UI;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileHierarchicalEnumerable : IHierarchicalEnumerable, IEnumerable
{
	private ArrayList m_profileList;

	public ProfileHierarchicalEnumerable(ArrayList profileList)
	{
		m_profileList = profileList;
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return m_profileList.GetEnumerator();
	}

	IHierarchyData IHierarchicalEnumerable.GetHierarchyData(object item)
	{
		return (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase)item;
	}
}
