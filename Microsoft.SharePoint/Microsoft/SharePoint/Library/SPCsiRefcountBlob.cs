using System;
using System.Collections;

namespace Microsoft.SharePoint.Library;

internal class SPCsiRefcountBlob
{
	private CsiRefBlob m_refBlob;

	public CsiRefBlob RefBlob => m_refBlob;

	internal SPCsiRefcountBlob()
	{
		m_refBlob = default(CsiRefBlob);
		m_refBlob.clientTable = new Hashtable();
		m_refBlob.fEndingSession = false;
		m_refBlob.dtEndingSessionTimeout = new DateTime(0L);
		m_refBlob.fDocumentCoauthored = false;
	}

	internal SPCsiRefcountBlob(CsiRefBlob refBlob)
	{
		m_refBlob = refBlob;
	}

	public bool AddClient(Guid clientID, uint nTimeout)
	{
		try
		{
			DateTime dateTime = DateTime.UtcNow.AddSeconds(nTimeout);
			if (m_refBlob.clientTable.ContainsKey(clientID))
			{
				if (dateTime.CompareTo(m_refBlob.clientTable[clientID]) > 0)
				{
					m_refBlob.clientTable[clientID] = dateTime;
				}
			}
			else
			{
				m_refBlob.clientTable.Add(clientID, dateTime);
			}
			return true;
		}
		catch
		{
			return false;
		}
	}

	public bool RemoveClient(Guid clientID)
	{
		try
		{
			m_refBlob.clientTable.Remove(clientID);
			return true;
		}
		catch
		{
			return false;
		}
	}

	public bool IsClientPresent(Guid clientID)
	{
		if (!m_refBlob.clientTable.ContainsKey(clientID))
		{
			return false;
		}
		return DateTime.UtcNow.CompareTo(m_refBlob.clientTable[clientID]) < 0;
	}

	public int CountClients()
	{
		int num = 0;
		if (m_refBlob.clientTable.Count > 0)
		{
			foreach (DictionaryEntry item in m_refBlob.clientTable)
			{
				if (DateTime.UtcNow.CompareTo(item.Value) < 0)
				{
					num++;
				}
			}
		}
		return num;
	}

	public void PurgeExpiredClients()
	{
		ArrayList arrayList = new ArrayList();
		foreach (DictionaryEntry item in m_refBlob.clientTable)
		{
			if (DateTime.UtcNow.CompareTo(item.Value) >= 0)
			{
				arrayList.Add(item.Key);
			}
		}
		for (int i = 0; i < arrayList.Count; i++)
		{
			m_refBlob.clientTable.Remove(arrayList[i]);
		}
	}

	public bool IsEndingSession()
	{
		if (DateTime.UtcNow.CompareTo(m_refBlob.dtEndingSessionTimeout) > 0)
		{
			m_refBlob.fEndingSession = false;
		}
		return m_refBlob.fEndingSession;
	}

	public void SetEndingSessionFlag()
	{
		DateTime dtEndingSessionTimeout = DateTime.UtcNow.AddSeconds(60.0);
		m_refBlob.dtEndingSessionTimeout = dtEndingSessionTimeout;
		m_refBlob.fEndingSession = true;
	}

	public bool FDocumentCoauthored()
	{
		return m_refBlob.fDocumentCoauthored;
	}

	public void SetFDocumentCoauthored(bool fDocumentCoauthored)
	{
		m_refBlob.fDocumentCoauthored = fDocumentCoauthored;
	}
}
