using System.Collections.Generic;
using Microsoft.Office.Server.Microfeed;

namespace Microsoft.Office.Server.Social;

internal class SPSocialActorArrayBuilder
{
	private Dictionary<string, int> m_IndexMap = new Dictionary<string, int>();

	private List<SPSocialActor> m_ActorList = new List<SPSocialActor>();

	public int GetOrAdd(MicroBlogEntity mbEntity)
	{
		string key = (mbEntity.IsIdentifierEmptyOrPlaceholder() ? (mbEntity.EntityType.ToString() + ":" + mbEntity.UniqueID.ToString()) : mbEntity.Identifier);
		if (!m_IndexMap.TryGetValue(key, out var value))
		{
			value = m_ActorList.Count;
			m_ActorList.Add(new SPSocialActor(mbEntity));
			m_IndexMap.Add(key, value);
		}
		return value;
	}

	public SPSocialActor[] ToArray()
	{
		return m_ActorList.ToArray();
	}
}
