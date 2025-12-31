using System;
using System.Collections;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Library;

internal class RefcountBlob : CobaltTransientDataBlob
{
	[Serializable]
	private struct RefBlob
	{
		internal Hashtable clientTable;

		internal bool fEndingSession;

		internal DateTime dtEndingSessionTimeout;

		internal bool fDocumentCoauthored;
	}

	internal static readonly Guid s_refcountPartitionId = SPFileFragmentManager.s_Partition3;

	private RefBlob m_refBlob;

	internal override Guid PartitionId => s_refcountPartitionId;

	public RefcountBlob()
	{
		m_refBlob = new RefBlob
		{
			clientTable = new Hashtable(),
			fEndingSession = false,
			dtEndingSessionTimeout = new DateTime(0L),
			fDocumentCoauthored = false
		};
	}

	internal override void SerializeBlob(Stream serializeTo)
	{
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		binaryFormatter.Serialize(serializeTo, m_refBlob);
	}

	internal override void DeserializeBlob(Stream serializeFrom)
	{
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		m_refBlob = (RefBlob)binaryFormatter.Deserialize(serializeFrom);
	}

	public void AddClient(Guid clientID, uint nTimeout, out bool alreadyExisted)
	{
		string text = clientID.ToString("B");
		DateTime dateTime = DateTime.Now.AddSeconds(nTimeout);
		alreadyExisted = false;
		if (m_refBlob.clientTable.ContainsKey(text))
		{
			if (DateTime.Now.CompareTo(m_refBlob.clientTable[text]) > 0)
			{
				m_refBlob.clientTable[text] = dateTime;
				alreadyExisted = true;
				ULS.SendTraceTag(6940577u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Client timeout updated in refcount blob: clientId: {0} Timeout: {1}", text, dateTime.ToString());
			}
		}
		else
		{
			m_refBlob.clientTable.Add(text, dateTime);
			ULS.SendTraceTag(6940578u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Client added to refcount blob: clientId: {0} Timeout: {1}", text, dateTime.ToString());
		}
	}

	public void RemoveClient(Guid clientID)
	{
		string text = clientID.ToString("B");
		m_refBlob.clientTable.Remove(text);
		ULS.SendTraceTag(6940579u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Client removed from refcount blob: clientId: {0}", text);
	}

	public bool IsClientPresent(Guid clientID)
	{
		string key = clientID.ToString("B");
		if (!m_refBlob.clientTable.ContainsKey(key))
		{
			return false;
		}
		return DateTime.Now.CompareTo(m_refBlob.clientTable[key]) < 0;
	}

	public int CountClients()
	{
		int num = 0;
		if (m_refBlob.clientTable.Count > 0)
		{
			foreach (DictionaryEntry item in m_refBlob.clientTable)
			{
				if (DateTime.Now.CompareTo(item.Value) < 0)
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
			if (DateTime.Now.CompareTo(item.Value) >= 0)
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
		if (DateTime.Now.CompareTo(m_refBlob.dtEndingSessionTimeout) > 0)
		{
			m_refBlob.fEndingSession = false;
		}
		return m_refBlob.fEndingSession;
	}

	public void SetEndingSessionFlag()
	{
		DateTime dtEndingSessionTimeout = DateTime.Now.AddSeconds(60.0);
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
