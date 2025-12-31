using System;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPSiteStreamBackup
{
	private static int FileReadChunkSize
	{
		get
		{
			SPWebService contentService = SPWebService.ContentService;
			if (contentService != null)
			{
				return contentService.FileReadChunkSize;
			}
			return 64320;
		}
	}

	internal static void Backup(SPContentDatabase cdb, Guid siteId, bool keepABSId, BinaryWriter bw)
	{
		using (SPMonitoredScopeFactory.Create(374291u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Medium, "SPSiteStream Backup", SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, new SPExecutionTimeCounter(300000u)))
		{
			Guid value = Guid.Empty;
			byte value2 = 0;
			long value3 = 0L;
			while (true)
			{
				int num = 0;
				using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetStreamsForSitePaged(FileReadChunkSize, 10, siteId, value, value2, value3, true, true, true);
				using (SqlDataReader sqlDataReader = cdb.SqlSession.ExecuteReader(sPSqlCommand))
				{
					while (sqlDataReader.Read())
					{
						num++;
						value3 = (long)sqlDataReader[4];
						value = (Guid)sqlDataReader[1];
						value2 = (byte)sqlDataReader[3];
						Guid? guid = null;
						byte[] array = null;
						if (sqlDataReader.FieldCount > 10)
						{
							object obj = sqlDataReader[10];
							guid = ((obj is DBNull) ? ((Guid?)null) : ((Guid?)obj));
							object obj2 = sqlDataReader[11];
							if (obj2 is DBNull)
							{
								array = null;
							}
							else
							{
								array = obj2 as byte[];
								if (array == null)
								{
									array = ((SPChunkedArray<byte>)obj2).ToArray();
								}
							}
						}
						if (!guid.HasValue || !keepABSId)
						{
							bw.Write((byte)1);
							BackupSqlDataToBinaryWriter(sqlDataReader, cdb, bw);
						}
						else
						{
							bw.Write((byte)2);
							BackupSqlDataWithABSIdToBinaryWriter(sqlDataReader, guid.Value, array, cdb, bw);
						}
					}
				}
				if (num == 0)
				{
					break;
				}
			}
			bw.Write((byte)0);
		}
	}

	private static void BackupSqlDataToBinaryWriter(SqlDataReader dr, SPContentDatabase cdb, BinaryWriter bw)
	{
		SPDocumentStreamResult stmResult;
		SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateFromStreamRowset(cdb.SqlSession, dr, startFilling: true, out stmResult);
		bw.Write(stmResult.cbContent);
		bw.Write(stmResult.docId.ToByteArray());
		bw.Write(stmResult.bsn);
		bw.Write(stmResult.streamId);
		bw.Write(stmResult.partition);
		bw.Write(stmResult.type);
		bw.Write(stmResult.expiryUTC);
		using (Stream stm = sPCoordinatedStreamBuffer.GetStream())
		{
			CopyStreamToWriter(bw, stm);
		}
		sPCoordinatedStreamBuffer.Shutdown();
	}

	private static void BackupSqlDataWithABSIdToBinaryWriter(SqlDataReader streamRow, Guid guidAbsId, byte[] rgbAbsInfo, SPContentDatabase cdb, BinaryWriter bw)
	{
		bw.Write((int)streamRow[7]);
		bw.Write(((Guid)streamRow[1]).ToByteArray());
		bw.Write((long)streamRow[4]);
		object obj = streamRow[5];
		if (obj is DBNull)
		{
			bw.Write(-1L);
		}
		else
		{
			bw.Write((long)obj);
		}
		bw.Write((byte)streamRow[3]);
		bw.Write((byte)streamRow[6]);
		object obj2 = streamRow[0];
		if (obj2 is DBNull)
		{
			bw.Write(-1L);
		}
		else
		{
			bw.Write(((DateTime)obj2).Ticks);
		}
		bw.Write(guidAbsId.ToByteArray());
		if (rgbAbsInfo == null)
		{
			bw.Write(0);
			return;
		}
		bw.Write(rgbAbsInfo.Length);
		bw.Write(rgbAbsInfo);
	}

	internal static void Restore(SPContentDatabase cdb, Guid siteId, Guid SiteIdFromBackupFile, SeekableBinaryReader br)
	{
		using (SPMonitoredScopeFactory.Create(1701589618u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Medium, "SPSiteStream Restore", SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, new SPExecutionTimeCounter(300000u)))
		{
			SPRbsCollectionId rbsCollectionId = EnsureSiteRbsCollection(cdb, siteId, fForce: false);
			while (true)
			{
				SPStreamRecordType sPStreamRecordType = (SPStreamRecordType)br.ReadByte();
				switch (sPStreamRecordType)
				{
				case SPStreamRecordType.DocStream:
					RestoreSqlDataFromSeekableBinaryReaderForDocStreams(br, cdb, siteId, rbsCollectionId);
					break;
				case SPStreamRecordType.DocStreamWithABSId:
					RestoreSqlAbsDataFromSeekableBinaryReaderForDocStreams(br, cdb, siteId, SiteIdFromBackupFile);
					break;
				default:
					ULS.SendTraceTag(5834309u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Invalid stream record {0}.", sPStreamRecordType);
					break;
				case SPStreamRecordType.End:
					return;
				}
			}
		}
	}

	private static void RestoreSqlDataFromSeekableBinaryReaderForDocStreams(SeekableBinaryReader br, SPContentDatabase cdb, Guid siteId, SPRbsCollectionId rbsCollectionId)
	{
		int num = br.ReadInt32();
		Guid guid = new Guid(br.ReadBytes(16));
		long num2 = br.ReadInt64();
		long streamId = br.ReadInt64();
		byte b = br.ReadByte();
		SPFileStreamType type = (SPFileStreamType)br.ReadByte();
		long num3 = br.ReadInt64();
		DateTime? expiryUTC = ((num3 != -1) ? new DateTime?(new DateTime(num3)) : ((DateTime?)null));
		try
		{
			SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateEmptyRaw(num);
			sPCoordinatedStreamBuffer.SetFullFileFilled();
			using (Stream stm = sPCoordinatedStreamBuffer.GetStream())
			{
				CopyReaderToStream(stm, br, num);
				SPCoordinatedStreamBufferFactory.WriteStream(sPCoordinatedStreamBuffer, cdb, num, siteId, guid, num2, streamId, b, type, expiryUTC, ContentStorage.AutoDetect, rbsCollectionId, overwrite: false);
			}
			sPCoordinatedStreamBuffer.Shutdown();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5834310u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Could not deserialize or write stream (SiteId={0}, DocId={1}, Partition={2}, BSN={3}) {4}.", siteId, guid, b, num2, ex);
			throw;
		}
	}

	private static void RestoreSqlAbsDataFromSeekableBinaryReaderForDocStreams(SeekableBinaryReader br, SPContentDatabase cdb, Guid siteId, Guid SiteIdFromBackupFile)
	{
		int value = br.ReadInt32();
		Guid guid = new Guid(br.ReadBytes(16));
		long num = br.ReadInt64();
		br.ReadInt64();
		byte b = br.ReadByte();
		byte value2 = br.ReadByte();
		long num2 = br.ReadInt64();
		DateTime? expiration = ((num2 != -1) ? new DateTime?(new DateTime(num2)) : ((DateTime?)null));
		Guid guid2 = new Guid(br.ReadBytes(16));
		int num3 = br.ReadInt32();
		if (num3 > 0)
		{
			byte[] absInfo = br.ReadBytes(num3);
			if (SiteIdFromBackupFile != siteId)
			{
				string text = string.Format(CultureInfo.InvariantCulture, "Restore changed the siteid, yet there are absid info in the backup file.(SiteId={0}, OldSiteId {1}, DocId={2}, Partition={3}, BSN={4}, absId = {5}).", siteId, SiteIdFromBackupFile, guid, b, num, guid2);
				ULS.SendTraceTag(7909858u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
				throw new SPException(text);
			}
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_WriteStreamToABS(siteId, guid, b, num, value, value2, expiration, guid2, absInfo);
			cdb.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue != 0)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Restore proc_WriteStreamToABS return failure with return value {0} .(SiteId={1}, DocId={2}, Partition={3}, BSN={4}, absId = {5}).", sPSqlCommand.ReturnValue, siteId, guid, b, num, guid2);
				ULS.SendTraceTag(7909859u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text2);
				throw new SPException(text2);
			}
			return;
		}
		string text3 = string.Format(CultureInfo.InvariantCulture, "find empty absinfo for  (SiteId={0}, DocId={1}, Partition={2}, BSN={3}, absId = {4}).", siteId, guid, b, num, guid2);
		ULS.SendTraceTag(7909888u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text3);
		throw new SPException(text3);
	}

	private static void CopyStreamToWriter(BinaryWriter bw, Stream stm)
	{
		byte[] array = new byte[64320];
		while (true)
		{
			int num = stm.Read(array, 0, array.Length);
			if (num == 0)
			{
				break;
			}
			bw.Write(array, 0, num);
		}
	}

	private static void CopyReaderToStream(Stream stm, SeekableBinaryReader br, long cb)
	{
		while (cb > 0)
		{
			int num = (int)((64320 > cb) ? cb : 64320);
			byte[] array = br.ReadBytes(num);
			if (array.Length < num)
			{
				throw new EndOfStreamException(string.Format(CultureInfo.InvariantCulture, "Expected {0} bytes but read {1}", new object[2] { num, array.Length }));
			}
			cb -= array.Length;
			stm.Write(array, 0, array.Length);
		}
	}

	internal static SPRbsCollectionId EnsureSiteRbsCollection(SPContentDatabase cdb, Guid siteId, bool fForce)
	{
		SPRbsCollectionId result = SPRbsCollectionId.Invalid;
		SPRemoteBlobStorageSettings remoteBlobStorageSettings = cdb.RemoteBlobStorageSettings;
		if (remoteBlobStorageSettings.Enabled || fForce)
		{
			SqlParameter RbsCollectionId;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_EnsureSiteRbsCollection(siteId, fForce, out RbsCollectionId);
			cdb.SqlSession.ExecuteNonQuery(sPSqlCommand);
			int id = (int)RbsCollectionId.Value;
			result = new SPRbsCollectionId(id);
		}
		return result;
	}
}
