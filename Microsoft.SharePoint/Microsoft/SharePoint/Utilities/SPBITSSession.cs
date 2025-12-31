using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Cobalt;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.Utilities;

internal class SPBITSSession : IDisposable
{
	public class UploadStatus
	{
		public readonly DateTime ExpirationDateTime;

		public readonly IReadOnlyList<Range> NextExpectedRanges;

		public readonly ulong? ExpectedFinalLength;

		public static UploadStatus Create(DateTime expirationDateTime, IReadOnlyList<Range> nextExpectedRanges, ulong? expectedFinalLength)
		{
			return new UploadStatus(expirationDateTime, nextExpectedRanges, expectedFinalLength);
		}

		private UploadStatus(DateTime expirationDateTime, IReadOnlyList<Range> nextExpectedRanges, ulong? expectedFinalLength)
		{
			ExpirationDateTime = expirationDateTime;
			NextExpectedRanges = nextExpectedRanges;
			ExpectedFinalLength = expectedFinalLength;
		}
	}

	public class Range
	{
		public readonly ulong Min;

		public readonly ulong Max;

		public static Range Create(ulong min, ulong max)
		{
			return new Range(min, max);
		}

		private Range(ulong min, ulong max)
		{
			Min = min;
			Max = max;
		}
	}

	private class ControlBlobPayload
	{
		private const byte c_version = 0;

		private const int c_cbBlob = 33;

		public Guid SessionId { get; private set; }

		public long LengthSoFar { get; set; }

		public bool Expired { get; private set; }

		private ControlBlobPayload()
		{
		}

		public static ControlBlobPayload NewControlBlob(Guid sessionId)
		{
			ControlBlobPayload controlBlobPayload = new ControlBlobPayload();
			controlBlobPayload.SessionId = sessionId;
			controlBlobPayload.LengthSoFar = 0L;
			controlBlobPayload.Expired = false;
			return controlBlobPayload;
		}

		public static ControlBlobPayload FromAtom(Atom atom)
		{
			ControlBlobPayload controlBlobPayload = new ControlBlobPayload();
			using (BinaryReader binaryReader = new BinaryReader(new StreamFromBytes(atom, 0uL)))
			{
				byte b = binaryReader.ReadByte();
				if (b != 0)
				{
					ULS.SendTraceTag(4264649u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Unable to understand version {1} Control Blob Payload.", b);
					throw new InvalidDataException("version");
				}
				controlBlobPayload.SessionId = new Guid(binaryReader.ReadBytes(16));
				controlBlobPayload.LengthSoFar = binaryReader.ReadInt64();
				DateTime dateTime = new DateTime(binaryReader.ReadInt64(), DateTimeKind.Utc);
				controlBlobPayload.Expired = DateTime.UtcNow > dateTime;
				if (controlBlobPayload.Expired)
				{
					ULS.SendTraceTag(5629399u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Stale Control Blob Payload found [Age={0:c}], session {1}", DateTime.UtcNow - dateTime, controlBlobPayload.SessionId);
				}
			}
			return controlBlobPayload;
		}

		public Atom AsAtom()
		{
			byte[] array = new byte[33];
			DateTime dateTime = DateTime.UtcNow + Timeout;
			using (BinaryWriter binaryWriter = new BinaryWriter(new MemoryStream(array)))
			{
				binaryWriter.Write((byte)0);
				binaryWriter.Write(SessionId.ToByteArray());
				binaryWriter.Write(LengthSoFar);
				binaryWriter.Write(dateTime.Ticks);
			}
			return Atom.CreateFromArray(array);
		}
	}

	private class ExtraDisposalStream : SPWrapperStream
	{
		private IDisposable m_disposable;

		public ExtraDisposalStream(Stream stream, IDisposable disposable)
			: base(stream, ownStream: true)
		{
			m_disposable = disposable;
		}

		protected override void Dispose(bool disposing)
		{
			try
			{
				if (disposing)
				{
					m_disposable.Dispose();
				}
			}
			finally
			{
				base.Dispose(disposing);
			}
		}
	}

	private const byte c_BITSPartition = 7;

	private const long c_controlBlobId = 2L;

	public static readonly TimeSpan Timeout;

	private SPFile m_file;

	private SPHostBlobStore m_hostBlobStore;

	private DisposalEscrow m_disposalEscrow;

	public static bool CobaltBitsEnabled
	{
		get
		{
			bool flag = false;
			if (SPContext.IsCurrentContextInitialized && SPContext.Current != null)
			{
				flag = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DisableCobaltBITS);
			}
			if (!flag)
			{
				return !SPFarm.CheckFlag(ServerDebugFlags.DisableCobaltBITS);
			}
			return false;
		}
	}

	static SPBITSSession()
	{
		Timeout = TimeSpan.FromSeconds(900.0);
		if (HostServices.Singleton == null)
		{
			HostServices.Singleton = CobaltCoreHostServices.Instance;
		}
	}

	public static Guid Create(SPFile file, Guid sessionId)
	{
		try
		{
			if (CobaltBitsEnabled)
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					using (new PushDisposalEscrow(disposalEscrow))
					{
						RequestBatch requestBatch = new RequestBatch();
						CreateStreamUpdateSessionRequest createStreamUpdateSessionRequest = requestBatch.CreateRequest<CreateStreamUpdateSessionRequest>();
						createStreamUpdateSessionRequest.Input = new CreateStreamUpdateSessionRequest.InputType
						{
							SessionId = sessionId
						};
						SPUtility.ExecuteCobaltRequestBatch(requestBatch, disposalEscrow, file);
						requestBatch.ThrowIfAnyError();
						return sessionId;
					}
				}
			}
			ControlBlobPayload controlBlobPayload = ControlBlobPayload.NewControlBlob(sessionId);
			using (SPBITSSession sPBITSSession = new SPBITSSession(file))
			{
				bool assertCanWrite = true;
				ControlBlobPayload controlBlob = sPBITSSession.GetControlBlob();
				if (controlBlob != null)
				{
					if (controlBlob.SessionId == sessionId)
					{
						controlBlobPayload = controlBlob;
					}
					else
					{
						if (!controlBlob.Expired)
						{
							throw new SPBITSSessionInProgressException();
						}
						HostBlobStore.Update update = sPBITSSession.CreateUpdate(assertCanWrite);
						assertCanWrite = false;
						update.DeleteAllExistingState();
						update.Commit();
					}
				}
				HostBlobStore.Update update2 = sPBITSSession.CreateUpdate(assertCanWrite);
				Atom data = controlBlobPayload.AsAtom();
				update2.PutBlob(2uL, data, BlobChangeFrequency.Frequent, BlobTag.General);
				update2.Commit();
			}
			return controlBlobPayload.SessionId;
		}
		catch (ErrorException e)
		{
			RethrowWrappedCobaltErrorException(e);
			throw;
		}
	}

	public static long AddFragment(SPFile file, Guid sessionId, long startFile, long count, Stream content, ulong? expectedFinalLength = null)
	{
		try
		{
			if (CobaltBitsEnabled)
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					using (new PushDisposalEscrow(disposalEscrow))
					{
						AtomBuilder atomBuilder = new AtomBuilder();
						content.OurCopyTo(atomBuilder, count);
						Atom data = atomBuilder.FinishBuild();
						RequestBatch requestBatch = new RequestBatch();
						StreamFragmentUpdateRequest streamFragmentUpdateRequest = requestBatch.CreateRequest<StreamFragmentUpdateRequest>();
						streamFragmentUpdateRequest.Input = new StreamFragmentUpdateRequest.InputType
						{
							SessionId = sessionId,
							StreamRange = Cobalt.Range.CreateFromFirstAndSize((ulong)startFile, (ulong)count),
							Data = data,
							ExpectedFinalLength = expectedFinalLength
						};
						SPUtility.ExecuteCobaltRequestBatch(requestBatch, disposalEscrow, file);
						requestBatch.ThrowIfAnyError();
						return (long)streamFragmentUpdateRequest.Output.StreamLengthSoFar;
					}
				}
			}
			using SPBITSSession sPBITSSession = new SPBITSSession(file);
			ControlBlobPayload andValidateControlBlob = sPBITSSession.GetAndValidateControlBlob(sessionId);
			long num = andValidateControlBlob.LengthSoFar - startFile;
			if (num < 0)
			{
				ULS.SendTraceTag(4264642u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: AddFragment called for session {0} but LengthSoFar ({1}) < startFile ({2}).", sessionId, andValidateControlBlob.LengthSoFar, startFile);
				SPForwardOnlySubstream.AdvanceStreamNoSeek(content, count);
				throw new SPBITSMissingRangeException(andValidateControlBlob.LengthSoFar);
			}
			if (startFile + count <= andValidateControlBlob.LengthSoFar)
			{
				ULS.SendTraceTag(4264643u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: AddFragment called for session {0} but LengthSoFar ({1}) > startFile ({2}) + count ({3}).", sessionId, andValidateControlBlob.LengthSoFar, startFile, count);
				SPForwardOnlySubstream.AdvanceStreamNoSeek(content, count);
				return andValidateControlBlob.LengthSoFar;
			}
			SPForwardOnlySubstream.AdvanceStreamNoSeek(content, num);
			using DisposalEscrow escrow = new DisposalEscrow();
			using (new PushDisposalEscrow(escrow))
			{
				using SPForwardOnlySubstream sPForwardOnlySubstream = new SPForwardOnlySubstream(content, count - num);
				HostBlobStore.Update update = sPBITSSession.CreateUpdate(assertCanWrite: true);
				HostBlobStore.HostBlobAllocation hostBlobAllocation = update.AllocateBlob(BlobChangeFrequency.Frequent, BlobTag.General);
				SPContentDatabase contentDatabase = file.Web.Site.ContentDatabase;
				Atom data2;
				if (contentDatabase.SupportsNonContentDirectWriteToAzure && contentDatabase.EnableNonContentDirectWriteToAbs)
				{
					AtomBuilder atomBuilder2 = new AtomBuilder();
					sPForwardOnlySubstream.OurCopyTo(atomBuilder2, sPForwardOnlySubstream.Length, mustCopyExactCountOfBytes: true);
					data2 = atomBuilder2.FinishBuild();
				}
				else
				{
					data2 = Atom.CreateFromStream(sPForwardOnlySubstream);
				}
				update.PutBlob(hostBlobAllocation.BlobId, data2, hostBlobAllocation.ChangeFrequency, hostBlobAllocation.Tag);
				andValidateControlBlob.LengthSoFar += count - num;
				Atom data3 = andValidateControlBlob.AsAtom();
				update.PutBlob(2uL, data3, BlobChangeFrequency.Frequent, BlobTag.General);
				update.Commit();
				return andValidateControlBlob.LengthSoFar;
			}
		}
		catch (ErrorException e)
		{
			RethrowWrappedCobaltErrorException(e);
			throw;
		}
	}

	public static Stream Close(SPFile file, Guid sessionId)
	{
		if (CobaltBitsEnabled)
		{
			throw new InvalidOperationException();
		}
		try
		{
			using SPBITSSession sPBITSSession = new SPBITSSession(file);
			sPBITSSession.GetAndValidateControlBlob(sessionId);
			HostBlobStore.ChangesQuery changesQuery = new HostBlobStore.ChangesQuery();
			sPBITSSession.ExecuteQuery(changesQuery);
			List<HostBlobStore.Blob> list = new List<HostBlobStore.Blob>(changesQuery.QueriedBlobs);
			list.Sort((HostBlobStore.Blob b1, HostBlobStore.Blob b2) => b1.Bsn.CompareTo(b2.Bsn));
			List<Atom> list2 = new List<Atom>(list.Count - 1);
			foreach (HostBlobStore.Blob item in list)
			{
				if (item.HostBlobId != 2)
				{
					list2.Add(item.Data);
				}
			}
			Atom bytes = CreateAtomFromAtoms(list2);
			return new ExtraDisposalStream(new StreamFromBytes(bytes, 0uL), sPBITSSession.TakeDisposalEscrow());
		}
		catch (ErrorException e)
		{
			RethrowWrappedCobaltErrorException(e);
			throw;
		}
	}

	public static void CloseAndCommit(SPFile file, Guid sessionId, long? expectedLength, SPFileSaveBinaryParameters saveBinaryParams)
	{
		if (!CobaltBitsEnabled)
		{
			throw new InvalidOperationException();
		}
		try
		{
			using DisposalEscrow disposalEscrow = new DisposalEscrow();
			using (new PushDisposalEscrow(disposalEscrow))
			{
				RequestBatch requestBatch = new RequestBatch();
				CommitStreamUpdateRequest commitStreamUpdateRequest = requestBatch.CreateRequest<CommitStreamUpdateRequest>();
				commitStreamUpdateRequest.Input = new CommitStreamUpdateRequest.InputType
				{
					SessionId = sessionId,
					ExpectedLength = (expectedLength.HasValue ? new ulong?((ulong)expectedLength.Value) : ((ulong?)null))
				};
				SPUtility.ExecuteCobaltRequestBatch(requestBatch, disposalEscrow, file, null, saveBinaryParams);
				requestBatch.ThrowIfAnyError();
			}
		}
		catch (ErrorException e)
		{
			RethrowWrappedCobaltErrorException(e);
			throw;
		}
	}

	public static void CloseAndCommit(SPFile file, Guid sessionId, long? expectedLength)
	{
		CloseAndCommit(file, sessionId, expectedLength, null);
	}

	private static Atom CreateAtomFromAtoms(List<Atom> atoms)
	{
		if (atoms.Count > 1)
		{
			return Atom.CreateFromAtoms(atoms);
		}
		if (atoms.Count == 1)
		{
			return atoms[0];
		}
		return Atom.Empty;
	}

	public static void Cancel(SPFile file, Guid sessionId)
	{
		try
		{
			if (CobaltBitsEnabled)
			{
				bool flag = false;
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					using (new PushDisposalEscrow(disposalEscrow))
					{
						RequestBatch requestBatch = new RequestBatch();
						GetStreamUpdateStatusRequest getStreamUpdateStatusRequest = requestBatch.CreateRequest<GetStreamUpdateStatusRequest>();
						getStreamUpdateStatusRequest.Input = new GetStreamUpdateStatusRequest.InputType
						{
							SessionId = sessionId
						};
						SPUtility.ExecuteCobaltRequestBatch(requestBatch, disposalEscrow, file);
						requestBatch.ThrowIfAnyError();
					}
				}
				try
				{
					if (file.Properties.ContainsKey("vti_bitsstubfile") && file.Length == 0 && IsDeleteOnCancelEnabled())
					{
						ULS.SendTraceTag(8757774u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Cobalt Upload: Deleting stub file on cancel operation. Session: {0} File: {1}", sessionId, file.UniqueId);
						file.Delete(file.ETag);
						flag = true;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8757775u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, ex.Message);
				}
				if (flag)
				{
					return;
				}
				using DisposalEscrow disposalEscrow2 = new DisposalEscrow();
				using (new PushDisposalEscrow(disposalEscrow2))
				{
					RequestBatch requestBatch2 = new RequestBatch();
					AbortStreamUpdateRequest abortStreamUpdateRequest = requestBatch2.CreateRequest<AbortStreamUpdateRequest>();
					abortStreamUpdateRequest.Input = new AbortStreamUpdateRequest.InputType
					{
						SessionId = sessionId
					};
					SPUtility.ExecuteCobaltRequestBatch(requestBatch2, disposalEscrow2, file);
					requestBatch2.ThrowIfAnyError();
					return;
				}
			}
			using SPBITSSession sPBITSSession = new SPBITSSession(file);
			try
			{
				sPBITSSession.GetAndValidateControlBlob(sessionId);
			}
			catch (SPBITSSessionNotFoundException)
			{
				ULS.SendTraceTag(4264644u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Cancel called for session {0} but no session exists. (Ignoring exception.)", sessionId);
				return;
			}
			bool flag2 = false;
			try
			{
				if (file.Properties.ContainsKey("vti_bitsstubfile") && file.Length == 0 && IsDeleteOnCancelEnabled())
				{
					ULS.SendTraceTag(5633546u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Deleting stub file on cancel operation. Session: {0} File: {1}", sessionId, file.UniqueId);
					file.Delete(file.ETag);
					flag2 = true;
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(5633547u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, ex3.Message);
			}
			if (!flag2)
			{
				HostBlobStore.Update update = sPBITSSession.CreateUpdate(assertCanWrite: false);
				update.DeleteAllExistingState();
				update.Commit();
			}
		}
		catch (ErrorException e)
		{
			RethrowWrappedCobaltErrorException(e);
			throw;
		}
	}

	public static UploadStatus GetStatus(SPFile file, Guid sessionId)
	{
		try
		{
			if (CobaltBitsEnabled)
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow())
				{
					using (new PushDisposalEscrow(disposalEscrow))
					{
						RequestBatch requestBatch = new RequestBatch();
						GetStreamUpdateStatusRequest getStreamUpdateStatusRequest = requestBatch.CreateRequest<GetStreamUpdateStatusRequest>();
						getStreamUpdateStatusRequest.Input = new GetStreamUpdateStatusRequest.InputType
						{
							SessionId = sessionId
						};
						SPUtility.ExecuteCobaltRequestBatch(requestBatch, disposalEscrow, file);
						requestBatch.ThrowIfAnyError();
						return UploadStatus.Create(getStreamUpdateStatusRequest.Output.ExpirationDateTime, getStreamUpdateStatusRequest.Output.NextExpectedRanges.Select((Cobalt.Range r) => Range.Create(r.Min, r.Max)).ToList(), getStreamUpdateStatusRequest.Output.ExpectedFinalLength);
					}
				}
			}
			throw new NotSupportedException();
		}
		catch (ErrorException e)
		{
			RethrowWrappedCobaltErrorException(e);
			throw;
		}
	}

	private static bool IsDeleteOnCancelEnabled()
	{
		SPFarm local = SPFarm.Local;
		bool result = true;
		if (local != null)
		{
			ISet<int> serverDebugFlags = local.ServerDebugFlags;
			if (serverDebugFlags.Contains(1008))
			{
				result = false;
			}
		}
		return result;
	}

	private static void RethrowWrappedCobaltErrorException(ErrorException e)
	{
		switch (e.Error.ErrorValue)
		{
		case ErrorValue.StreamUpdateSessionAlreadyInProgress:
			throw new SPBITSSessionInProgressException();
		case ErrorValue.StreamUpdateSessionNotFound:
			throw new SPBITSSessionNotFoundException();
		case ErrorValue.StreamUpdateSessionIncomplete:
			throw new SPBITSSessionIncompleteException();
		case ErrorValue.FileAlreadyLockedOnServer:
			throw new SPException(SPResource.GetString("SPFileExclusiveLock"), -2147018887);
		case ErrorValue.StoreBusyRetryLater:
		case ErrorValue.FileTooLarge:
			return;
		}
		ULS.SendTraceTag(4264645u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "BITS Upload: Unexpected ErrorException: {0}", e.ToString());
	}

	private SPBITSSession(SPFile file)
	{
		m_disposalEscrow = new DisposalEscrow();
		m_file = file;
		SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(7, m_file.Web.Site.ContentDatabase.Id);
		m_disposalEscrow.Add(sPFileStreamManager);
		SPFileStreamStore spFileStreamStore = sPFileStreamManager.CreateStoreForDoc(m_file);
		m_hostBlobStore = new SPFileStreamHostBlobStore(spFileStreamStore, m_disposalEscrow);
	}

	void IDisposable.Dispose()
	{
		if (m_disposalEscrow != null)
		{
			m_disposalEscrow.Dispose();
			m_disposalEscrow = null;
		}
	}

	private HostBlobStore.Update CreateUpdate(bool assertCanWrite)
	{
		if (assertCanWrite)
		{
			AssertCanWrite();
		}
		return m_hostBlobStore.CreateUpdate();
	}

	private void ExecuteQuery(HostBlobStore.Query query)
	{
		m_hostBlobStore.ExecuteQuery(query);
	}

	private ControlBlobPayload GetControlBlob()
	{
		HostBlobStore.BlobQuery blobQuery = new HostBlobStore.BlobQuery();
		blobQuery.HostBlobId = 2uL;
		ExecuteQuery(blobQuery);
		HostBlobStore.Blob queriedBlob = blobQuery.QueriedBlob;
		if (queriedBlob == null)
		{
			return null;
		}
		Atom data = queriedBlob.Data;
		try
		{
			return ControlBlobPayload.FromAtom(data);
		}
		catch (InvalidDataException)
		{
			ULS.SendTraceTag(4264646u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Unable to parse control blob. Clearing BITS partition.");
			HostBlobStore.Update update = CreateUpdate(assertCanWrite: false);
			update.DeleteAllExistingState();
			update.Commit();
			return null;
		}
	}

	private ControlBlobPayload GetAndValidateControlBlob(Guid sessionId)
	{
		ControlBlobPayload controlBlob = GetControlBlob();
		if (controlBlob == null)
		{
			ULS.SendTraceTag(4264647u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Client is using session  {0} but no session exists.", sessionId);
			throw new SPBITSSessionNotFoundException();
		}
		if (controlBlob.SessionId != sessionId)
		{
			ULS.SendTraceTag(4264648u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "BITS Upload: Client is using session  {0} but session {1} is in progress.", sessionId, controlBlob.SessionId);
			throw new SPBITSSessionInProgressException();
		}
		return controlBlob;
	}

	private void AssertCanWrite()
	{
		switch (m_file.LockType)
		{
		case SPFile.SPLockType.Exclusive:
			if (m_file.LockedByUser.ID != m_file.Web.CurrentUser.ID)
			{
				throw SPFileLockException.MakeGenericException(m_file, SPFileLockExceptionType.ExclusiveLockExists);
			}
			break;
		case SPFile.SPLockType.Shared:
			throw SPFileLockException.MakeGenericException(m_file, SPFileLockExceptionType.SharedLockExists);
		}
	}

	private DisposalEscrow TakeDisposalEscrow()
	{
		DisposalEscrow disposalEscrow = m_disposalEscrow;
		m_disposalEscrow = null;
		return disposalEscrow;
	}
}
