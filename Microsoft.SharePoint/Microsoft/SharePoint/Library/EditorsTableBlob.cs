using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using Cobalt;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Library;

internal class EditorsTableBlob : CobaltTransientDataBlob
{
	[Serializable]
	private struct EditorsBlob
	{
		internal Dictionary<Guid, EditorsTableEntry> clientTable;

		internal Dictionary<Guid, Tuple<long, string>> clientUpdates;

		internal bool fEndingSession;

		internal DateTime dtEndingSessionTimeout;

		internal bool fDocumentCoauthored;

		internal ulong waterlineKnowledge;

		internal Random randomSaltGenerator;
	}

	private const ulong s_waterlineIncrement = 16777216uL;

	private const ulong s_waterlineMask = 18446744073692774400uL;

	private const int s_waterlineShift = 24;

	private const long s_waterlineTimeBaseInTicks = 619820479200000000L;

	internal static readonly Guid s_EditorsPartitionId = SPFileFragmentManager.s_Partition2;

	private EditorsBlob m_serverEdTabBlob;

	private static int s_maxClientProperties = 12;

	private static int s_maxClientKeyLength = 64;

	private static int s_maxClientValueLength = 1024;

	private List<Guid> m_editorsUpdated = new List<Guid>();

	private long halfSecondInTicks = 5000000L;

	internal override Guid PartitionId => s_EditorsPartitionId;

	public ulong Waterline => m_serverEdTabBlob.waterlineKnowledge;

	public Dictionary<Guid, EditorsTableEntry> EditorsTableAsDictionary => m_serverEdTabBlob.clientTable;

	public string RoundtripId { get; set; }

	public EditorsTableBlob()
	{
		m_serverEdTabBlob = new EditorsBlob
		{
			randomSaltGenerator = new Random(),
			clientTable = new Dictionary<Guid, EditorsTableEntry>(),
			clientUpdates = new Dictionary<Guid, Tuple<long, string>>(),
			fEndingSession = false,
			dtEndingSessionTimeout = new DateTime(0L),
			fDocumentCoauthored = false,
			waterlineKnowledge = (ulong)((DateTime.UtcNow.Ticks - 619820479200000000L) / 10000000 << 24)
		};
		IncrementWaterline();
	}

	internal override void SerializeBlob(Stream serializeTo)
	{
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		binaryFormatter.Serialize(serializeTo, m_serverEdTabBlob);
	}

	internal override void DeserializeBlob(Stream serializeFrom)
	{
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		m_serverEdTabBlob = (EditorsBlob)binaryFormatter.Deserialize(serializeFrom);
	}

	internal override void OnWriteBlob()
	{
		IncrementWaterline();
		foreach (Guid item in m_editorsUpdated)
		{
			m_serverEdTabBlob.clientUpdates[item] = new Tuple<long, string>(DateTime.UtcNow.Ticks, RoundtripId);
		}
	}

	private ulong IncrementWaterline()
	{
		m_serverEdTabBlob.waterlineKnowledge += 16777216uL;
		m_serverEdTabBlob.waterlineKnowledge &= 18446744073692774400uL;
		m_serverEdTabBlob.waterlineKnowledge += (uint)m_serverEdTabBlob.randomSaltGenerator.Next(16777216);
		return Waterline;
	}

	public void AddClient(Guid clientID, SPFile spfile, bool hasEditPermission, uint nTimeout)
	{
		string userName = null;
		string userLogin = null;
		string sipAddress = null;
		string emailAddress = null;
		nTimeout = Math.Min(nTimeout, 43200u);
		try
		{
			SPUser currentUser = spfile.Web.CurrentUser;
			userName = currentUser.Name;
			userLogin = currentUser.LoginName;
			emailAddress = currentUser.Email;
			try
			{
				sipAddress = currentUser.SipAddress;
			}
			catch (SystemException)
			{
			}
			catch (ApplicationException)
			{
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(6940569u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "AddClient threw error: {0}. ERROR HANDLED and IGNORED.", ex3.Message.ToString());
		}
		AddClient(clientID, userName, userLogin, sipAddress, emailAddress, hasEditPermission, nTimeout, spfile);
	}

	public void AddClient(Guid clientID, string userName, string userLogin, string sipAddress, string emailAddress, bool hasEditPermission, uint nTimeout, SPFile spFile)
	{
		DateTime dtTimeout = DateTime.UtcNow.AddSeconds(nTimeout);
		if (m_serverEdTabBlob.clientTable.ContainsKey(clientID))
		{
			CheckClientNotUpdatedTooRecently(clientID);
			if (dtTimeout.CompareTo(m_serverEdTabBlob.clientTable[clientID].DtTimeout) > 0)
			{
				ImmutableDictionary<string, Atom> properties = m_serverEdTabBlob.clientTable[clientID].Properties;
				EditorsTableEntry value = new EditorsTableEntry(dtTimeout, clientID, userName, userLogin, sipAddress, emailAddress, hasEditPermission, properties);
				m_serverEdTabBlob.clientTable[clientID] = value;
				m_editorsUpdated.Add(clientID);
			}
		}
		else
		{
			EditorsTableEntry value2 = new EditorsTableEntry(dtTimeout, clientID, userName, userLogin, sipAddress, emailAddress, hasEditPermission, ImmutableDictionary<string, Atom>.Empty);
			m_serverEdTabBlob.clientTable.Add(clientID, value2);
			m_editorsUpdated.Add(clientID);
		}
		ULS.SendTraceTag(6940570u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Editors Table: Client added [File={0}] [ClientId={1}] [Username={2}] [HasEditorPermission={3}] [TotalEditors={4}] [Timeout={5}]", spFile.Url, clientID, userName, hasEditPermission.ToString(), CountClients(), dtTimeout.ToString());
	}

	private void CheckClientNotUpdatedTooRecently(Guid clientID)
	{
		if (DateTime.UtcNow.Ticks < m_serverEdTabBlob.clientUpdates[clientID].Item1 + halfSecondInTicks && m_serverEdTabBlob.clientUpdates[clientID].Item2 != RoundtripId)
		{
			throw new ErrorException(new Error(ErrorValue.CoauthRefBlobConcurrencyViolation));
		}
	}

	public void AddProperty(Guid clientID, SPFile spfile, string clientKey, Atom clientValue)
	{
		if (!m_serverEdTabBlob.clientTable.ContainsKey(clientID))
		{
			throw new ErrorException(ErrorValue.EditorClientIdNotFound);
		}
		EditorsTableEntry editorsTableEntry = m_serverEdTabBlob.clientTable[clientID];
		ImmutableDictionary<string, Atom> properties = editorsTableEntry.Properties;
		if (editorsTableEntry.Properties.Count >= s_maxClientProperties)
		{
			throw new ErrorException(ErrorValue.EditorMetadataQuotaReached);
		}
		if (clientKey.Length >= s_maxClientKeyLength || clientValue.Length >= s_maxClientValueLength)
		{
			throw new ErrorException(ErrorValue.EditorMetadataStringExceedsLengthLimit);
		}
		if (properties.ContainsKey(clientKey))
		{
			CheckClientNotUpdatedTooRecently(clientID);
			EditorsTableEntry value = EditorsTableEntry.CreateFromCopy(editorsTableEntry, null, null, null, null, null, null, false, editorsTableEntry.Properties.SetItemX(clientKey, clientValue));
			m_serverEdTabBlob.clientTable[clientID] = value;
			m_editorsUpdated.Add(clientID);
		}
		else
		{
			m_serverEdTabBlob.clientTable[clientID] = EditorsTableEntry.CreateFromCopy(editorsTableEntry, null, null, null, null, null, null, false, properties.AddX(clientKey, clientValue));
			m_editorsUpdated.Add(clientID);
		}
		ULS.SendTraceTag(6940571u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Editors Table: Property added [File={0}] [ClientId={1}] [Username={2}] [Property key={3} value={4}]", spfile.Url, clientID, spfile.Web.CurrentUser.Name, clientKey, clientValue);
	}

	public void RemoveClient(Guid clientID, SPFile spfile)
	{
		m_serverEdTabBlob.clientTable.Remove(clientID);
		m_serverEdTabBlob.clientUpdates.Remove(clientID);
		ULS.SendTraceTag(6940572u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Editors Table: Client removed [File={0}] [ClientId={1}] [Username={2}] [TotalEditors={3}]", spfile.Url, clientID, spfile.Web.CurrentUser.Name, CountClients());
	}

	public void ClearProperty(Guid clientID, SPFile spfile, string clientKey)
	{
		CheckClientNotUpdatedTooRecently(clientID);
		EditorsTableEntry editorsTableEntry = m_serverEdTabBlob.clientTable[clientID];
		ImmutableDictionary<string, Atom> properties = editorsTableEntry.Properties;
		m_serverEdTabBlob.clientTable[clientID] = EditorsTableEntry.CreateFromCopy(editorsTableEntry, null, null, null, null, null, null, false, properties.RemoveX(clientKey));
		m_editorsUpdated.Add(clientID);
		ULS.SendTraceTag(6940573u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Editors Table: Property removed [File={0}] [ClientId={1}] [Username={2}] [Property key={3} value={4}]", spfile.Url, clientID, spfile.Web.CurrentUser.Name, clientKey);
	}

	public bool IsClientPresent(Guid clientID)
	{
		if (!m_serverEdTabBlob.clientTable.ContainsKey(clientID))
		{
			return false;
		}
		return DateTime.UtcNow.CompareTo(m_serverEdTabBlob.clientTable[clientID].DtTimeout) < 0;
	}

	public int CountClients()
	{
		int num = 0;
		if (m_serverEdTabBlob.clientTable.Count > 0)
		{
			foreach (EditorsTableEntry value in m_serverEdTabBlob.clientTable.Values)
			{
				if (DateTime.UtcNow.CompareTo(value.DtTimeout) < 0)
				{
					num++;
				}
			}
		}
		return num;
	}

	public void PurgeExpiredClients()
	{
		List<Guid> list = new List<Guid>();
		foreach (EditorsTableEntry value in m_serverEdTabBlob.clientTable.Values)
		{
			if (DateTime.UtcNow.CompareTo(value.DtTimeout) >= 0)
			{
				list.Add(value.ClientId);
			}
		}
		if (list.Count > 0)
		{
			for (int i = 0; i < list.Count; i++)
			{
				m_serverEdTabBlob.clientTable.Remove(list[i]);
			}
		}
	}

	public bool IsEndingSession()
	{
		if (DateTime.UtcNow.CompareTo(m_serverEdTabBlob.dtEndingSessionTimeout) > 0)
		{
			m_serverEdTabBlob.fEndingSession = false;
		}
		return m_serverEdTabBlob.fEndingSession;
	}

	public void SetEndingSessionFlag()
	{
		DateTime dtEndingSessionTimeout = DateTime.UtcNow.AddSeconds(60.0);
		m_serverEdTabBlob.dtEndingSessionTimeout = dtEndingSessionTimeout;
		m_serverEdTabBlob.fEndingSession = true;
	}

	public bool FDocumentCoauthored()
	{
		return m_serverEdTabBlob.fDocumentCoauthored;
	}

	public void SetFDocumentCoauthored(bool fDocumentCoauthored)
	{
		m_serverEdTabBlob.fDocumentCoauthored = fDocumentCoauthored;
	}
}
