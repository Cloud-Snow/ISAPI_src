using System.Collections;

namespace Microsoft.Office.Server.UserProfiles;

internal abstract class ProfileTreeBase
{
	protected Hashtable m_htProfileTreeNodes;

	public abstract Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase this[long recordId] { get; }

	public ProfileTreeBase()
	{
		Hashtable table = new Hashtable();
		m_htProfileTreeNodes = Hashtable.Synchronized(table);
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase GetNodeFromTree(long recordId)
	{
		return m_htProfileTreeNodes[recordId] as Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase;
	}

	public void Clear()
	{
		m_htProfileTreeNodes.Clear();
	}

	public abstract bool Add(long recordId);
}
