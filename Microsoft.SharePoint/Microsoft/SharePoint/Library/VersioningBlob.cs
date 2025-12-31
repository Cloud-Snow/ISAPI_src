using System;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;

namespace Microsoft.SharePoint.Library;

internal class VersioningBlob : CobaltTransientDataBlob
{
	[Serializable]
	private struct VerBlob
	{
		internal bool fCreateNewVersionFromCrossSave;

		internal DateTime dtNextNewVersionTime;

		internal bool fFirstSave;
	}

	private VerBlob m_verBlob;

	internal static readonly Guid s_VersioningPartitionId = SPFileFragmentManager.s_Partition6;

	internal override Guid PartitionId => s_VersioningPartitionId;

	public bool CreateNewVersionFromCrossSave
	{
		get
		{
			return m_verBlob.fCreateNewVersionFromCrossSave;
		}
		set
		{
			m_verBlob.fCreateNewVersionFromCrossSave = value;
		}
	}

	public DateTime NextNewVersionTime
	{
		get
		{
			return m_verBlob.dtNextNewVersionTime;
		}
		set
		{
			m_verBlob.dtNextNewVersionTime = value;
		}
	}

	public bool FirstSave
	{
		get
		{
			return m_verBlob.fFirstSave;
		}
		set
		{
			m_verBlob.fFirstSave = value;
		}
	}

	public VersioningBlob()
	{
		m_verBlob = new VerBlob
		{
			fCreateNewVersionFromCrossSave = false,
			dtNextNewVersionTime = default(DateTime),
			fFirstSave = true
		};
	}

	internal override void SerializeBlob(Stream serializeTo)
	{
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		binaryFormatter.Serialize(serializeTo, m_verBlob);
	}

	internal override void DeserializeBlob(Stream serializeFrom)
	{
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		m_verBlob = (VerBlob)binaryFormatter.Deserialize(serializeFrom);
	}
}
