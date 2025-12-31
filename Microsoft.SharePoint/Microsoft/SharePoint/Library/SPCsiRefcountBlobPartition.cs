using System;
using System.Runtime.Serialization.Formatters.Binary;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Library;

internal class SPCsiRefcountBlobPartition
{
	internal static Guid s_refBlobPartitionID = SPFileFragmentManager.s_Partition3;

	internal static Guid s_RefBlobFragmentTag = new Guid("B2D17D97-A370-4a01-B00F-0584BFC62A7C");

	private SPFileFragmentManager m_spManager;

	private SPFileFragmentPartition m_spPartition;

	private SPFileFragmentId[] m_spLatestRefBlobIds;

	private SPFileFragmentTag[] m_spRefBlobTags;

	private SPCsiRefcountBlob m_refBlobObj;

	internal SPCsiRefcountBlobPartition(SPFile spFile)
	{
		m_spManager = spFile.FileFragmentManager;
		m_spPartition = m_spManager.GetFileFragmentPartition(s_refBlobPartitionID.ToString("D"));
		byte[] array = new byte[SPFileFragmentTag.MaxSize];
		byte[] array2 = s_RefBlobFragmentTag.ToByteArray();
		for (int i = 0; i < array2.Length; i++)
		{
			array[i] = array2[i];
		}
		for (int j = array2.Length; j < SPFileFragmentTag.MaxSize; j++)
		{
			array[j] = 0;
		}
		m_spRefBlobTags = new SPFileFragmentTag[1];
		m_spRefBlobTags[0] = new SPFileFragmentTag(array);
		m_spLatestRefBlobIds = new SPFileFragmentId[1];
		m_refBlobObj = null;
	}

	public SPCsiRefcountBlob GetRefBlob(bool fCreateIfNotExists)
	{
		CsiRefBlob refBlob;
		try
		{
			using SPFileFragmentCollection sPFileFragmentCollection = m_spManager.GetLatestFragmentsByTag(m_spPartition, m_spRefBlobTags, doColdFileCheck: false);
			if (sPFileFragmentCollection.Count == 0)
			{
				if (fCreateIfNotExists)
				{
					m_refBlobObj = new SPCsiRefcountBlob();
				}
				else
				{
					m_refBlobObj = null;
				}
				return m_refBlobObj;
			}
			for (int i = 0; i < sPFileFragmentCollection.Count; i++)
			{
				m_spLatestRefBlobIds[i] = sPFileFragmentCollection[i].Id;
			}
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			refBlob = (CsiRefBlob)binaryFormatter.Deserialize(sPFileFragmentCollection[0].Data);
		}
		catch (AccessViolationException ex)
		{
			throw new SPCsiColdStoreConcurrencyViolationException(ex.Message);
		}
		m_refBlobObj = new SPCsiRefcountBlob(refBlob);
		if (m_refBlobObj != null && m_refBlobObj.CountClients() == 0)
		{
			DeleteMetadataBlobs();
			m_refBlobObj.PurgeExpiredClients();
		}
		return m_refBlobObj;
	}

	public bool WriteRefBlob(SPCsiRefcountBlob refBlob)
	{
		try
		{
			SPFileFragment[] array = new SPFileFragment[1];
			using (SPChunkedStream sPChunkedStream = new SPChunkedStream())
			{
				BinaryFormatter binaryFormatter = new BinaryFormatter();
				binaryFormatter.Serialize(sPChunkedStream, refBlob.RefBlob);
				using (array[0] = new SPFileFragment(m_spLatestRefBlobIds[0], m_spRefBlobTags[0], m_spPartition, sPChunkedStream, (int)sPChunkedStream.Length, 0))
				{
					SPFileFragmentOperation[] saveOps = new SPFileFragmentOperation[1] { SPFileFragmentOperation.SaveByTag };
					SPFileFragmentId sPFileFragmentId = m_spLatestRefBlobIds[0];
					m_spLatestRefBlobIds = m_spManager.SaveFragments(array, saveOps);
					try
					{
						if (sPFileFragmentId != null)
						{
							m_spManager.DeleteFragmentsByTagUntilId(m_spPartition, m_spRefBlobTags[0], sPFileFragmentId);
						}
					}
					catch (InvalidOperationException ex)
					{
						ULS.SendTraceTag(6940574u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "Deleting latest refcount blob threw error: {0}. ERROR HANDLED and IGNORED.", ex.Message.ToString());
					}
				}
			}
			m_refBlobObj = refBlob;
			return true;
		}
		catch (AccessViolationException ex2)
		{
			throw new SPCsiColdStoreConcurrencyViolationException(ex2.Message);
		}
		catch (BadImageFormatException)
		{
			return false;
		}
	}

	public void DeleteRefBlobAndOtherNonDefaultPartitionBlobs()
	{
		DeleteMetadataBlobs();
		try
		{
			m_spManager.DeleteFragmentsByTag(m_spPartition, m_spRefBlobTags);
			m_refBlobObj = null;
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(6940575u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "Deleting all refcount blobs threw error: {0}. ERROR HANDLED and IGNORED.", ex.Message.ToString());
		}
	}

	public void DeleteMetadataBlobs()
	{
		if (m_refBlobObj == null || !m_refBlobObj.FDocumentCoauthored())
		{
			return;
		}
		SPFileFragmentPartition fileFragmentPartition = m_spManager.GetFileFragmentPartition(SPFileFragmentManager.s_Partition1.ToString("D"));
		try
		{
			m_spManager.DeleteAllFragments(fileFragmentPartition);
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(6940576u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "Deleting all secondary metadata blobs threw error: {0}. ERROR HANDLED and IGNORED.", ex.Message.ToString());
		}
	}
}
