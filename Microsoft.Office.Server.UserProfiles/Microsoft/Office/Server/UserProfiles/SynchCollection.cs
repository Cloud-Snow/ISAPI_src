namespace Microsoft.Office.Server.UserProfiles;

internal class SynchCollection<T, U>
{
	protected T[] m_rgObjs;

	protected int m_nAdds;

	protected Microsoft.Office.Server.UserProfiles.FlushDelegate<T, U> m_flush;

	protected U m_target;

	protected int m_batchSize;

	internal U Target
	{
		get
		{
			return m_target;
		}
		set
		{
			m_target = value;
		}
	}

	internal SynchCollection(Microsoft.Office.Server.UserProfiles.FlushDelegate<T, U> flush, U target, int batchSize = 10)
	{
		m_flush = flush;
		m_target = target;
		m_batchSize = batchSize;
		m_rgObjs = new T[batchSize];
	}

	internal virtual void Add(T objAdd)
	{
		m_rgObjs[checked(m_nAdds++)] = objAdd;
		if (m_nAdds == m_batchSize)
		{
			FlushAdds();
		}
	}

	internal virtual void FlushAdds()
	{
		if (m_nAdds > 0)
		{
			m_flush(m_rgObjs, m_nAdds, m_target);
			m_nAdds = 0;
		}
	}
}
