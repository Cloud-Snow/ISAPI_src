using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.Utilities;

internal class SandboxServerBigBridge : IDisposable
{
	private IServerStorageBridge m_serverStorageBridge;

	private List<IStreamBridge> m_streamList;

	private byte[] m_ReadBufferSize;

	internal List<IStreamBridge> StreamList => m_streamList;

	internal SandboxServerBigBridge(SPFile spFile)
	{
		m_serverStorageBridge = new SPServerStorageBridge(spFile);
		m_streamList = new List<IStreamBridge>();
		m_ReadBufferSize = new byte[65536];
	}

	private void CallServerStorageBridge_GetFileAndMetaDataReadStreams(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string bstrEtagMatch = communicator.UnmarshalString();
		IStreamBridge ppistmbFile = null;
		IStreamBridge ppistmbMetaData = null;
		string pbstrEtag = null;
		string pbstrContentTag = null;
		bool pfContentTagDirty = false;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetFileAndMetaDataReadStreams(bstrEtagMatch, out ppistmbFile, out ppistmbMetaData, out pbstrEtag, out pbstrContentTag, out pfContentTagDirty);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalIStreamBridge(ppistmbFile, m_streamList);
		communicator.MarshalIStreamBridge(ppistmbMetaData, m_streamList);
		communicator.MarshalString(pbstrEtag);
		communicator.MarshalString(pbstrContentTag);
		communicator.MarshalBool(pfContentTagDirty);
	}

	private void CallServerStorageBridge_PutStreams(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge pistmbFile = communicator.UnmarshalIStreamBridge(this);
		IStreamBridge pistmbMetaData = communicator.UnmarshalIStreamBridge(this);
		string bstrEtagMatch = communicator.UnmarshalString();
		bool fMatchLastFileFragmentId = communicator.UnmarshalBool();
		ulong lastFileFragmentIdMatch = communicator.UnmarshalUInt64();
		string bstrContentChangeUnit = communicator.UnmarshalString();
		string clientFileID = communicator.UnmarshalString();
		string bstrBypassSchemaID = communicator.UnmarshalString();
		int nLockType = communicator.UnmarshalInt32();
		string bstrLockID = communicator.UnmarshalString();
		int minTimeout = communicator.UnmarshalInt32();
		bool fCreateparentFolder = communicator.UnmarshalBool();
		bool fMakeNewVersion = communicator.UnmarshalBool();
		bool fTakeExclusiveLockAsSystem = communicator.UnmarshalBool();
		string pbstrEtagReturn = null;
		bool pfRequiredFieldsIgnored = false;
		string pbstrExceptionErrMsg = null;
		uint phrException = 2147500037u;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.PutStreams(pistmbFile, pistmbMetaData, bstrEtagMatch, fMatchLastFileFragmentId, lastFileFragmentIdMatch, bstrContentChangeUnit, clientFileID, bstrBypassSchemaID, nLockType, bstrLockID, minTimeout, fCreateparentFolder, fMakeNewVersion, fTakeExclusiveLockAsSystem, out pbstrEtagReturn, out pfRequiredFieldsIgnored, out pbstrExceptionErrMsg, out phrException);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalString(pbstrEtagReturn);
		communicator.MarshalBool(pfRequiredFieldsIgnored);
		communicator.MarshalString(pbstrExceptionErrMsg);
		communicator.MarshalUInt32(phrException);
	}

	private void CallServerStorageBridge_PutMetaDataStream(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge pistmbMetaData = communicator.UnmarshalIStreamBridge(this);
		string bstrEtagMatch = communicator.UnmarshalString();
		string bstrContentTagMatch = communicator.UnmarshalString();
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.PutMetaDataStream(pistmbMetaData, bstrEtagMatch, bstrContentTagMatch);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
	}

	private void CallServerStorageBridge_GetExpectedAccess(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		uint phrRead = 2147500037u;
		uint phrWrite = 2147500037u;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetExpectedAccess(out phrRead, out phrWrite);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalUInt32(phrRead);
		communicator.MarshalUInt32(phrWrite);
	}

	private void CallServerStorageBridge_ReleaseSystemExclusiveLock(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string bstrLockID = communicator.UnmarshalString();
		bool pfLockReleased = false;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.ReleaseSystemExclusiveLock(bstrLockID, out pfLockReleased);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalBool(pfLockReleased);
	}

	private void CallServerStorageBridge_GetEtag(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string pbstrEtag = null;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetEtag(out pbstrEtag);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalString(pbstrEtag);
	}

	private void CallServerStorageBridge_GetContentTagAndDirtyState(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string pbstrContentTagCurrent = null;
		bool pfContentTagDirty = false;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetContentTagAndDirtyState(out pbstrContentTagCurrent, out pfContentTagDirty);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalString(pbstrContentTagCurrent);
		communicator.MarshalBool(pfContentTagDirty);
	}

	private void CallServerStorageBridge_GetNextContentTag(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string bstrContentTagCurrent = communicator.UnmarshalString();
		string pbstrContentTagNext = null;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetNextContentTag(bstrContentTagCurrent, out pbstrContentTagNext);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalString(pbstrContentTagNext);
	}

	private void CallServerStorageBridge_CompareContentTags(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string bstrContentTag = communicator.UnmarshalString();
		string bstrContentTag2 = communicator.UnmarshalString();
		bool fStrictEquality = communicator.UnmarshalBool();
		int piMatch = 0;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.CompareContentTags(bstrContentTag, bstrContentTag2, fStrictEquality, out piMatch);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalInt32(piMatch);
	}

	private void CallServerStorageBridge_CompareEtags(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string bstrEtagMatch = communicator.UnmarshalString();
		bool pfMatching = false;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.CompareEtags(bstrEtagMatch, out pfMatching);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalBool(pfMatching);
	}

	private void CallServerStorageBridge_GetMaximumFileSize(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		uint pcbMaximumFileSize = 0u;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetMaximumFileSize(out pcbMaximumFileSize);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalUInt32(pcbMaximumFileSize);
	}

	private void CallServerStorageBridge_GetFileID(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		Guid pguidFileID = Guid.Empty;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.GetFileID(out pguidFileID);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalGuid(pguidFileID);
	}

	private void CallServerStorageBridge_MarkFileDirty(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			m_serverStorageBridge.MarkFileDirty();
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
	}

	private void CallServerStorageBridge_ExecuteHotStorageRequest(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge pistmbRequest = communicator.UnmarshalIStreamBridge(this);
		object[] array;
		if (!communicator.UnmarshalBool())
		{
			array = null;
		}
		else
		{
			int num = communicator.UnmarshalInt32();
			array = new object[num];
			if (num > 0)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox ServerStorageBridge_ExecuteHotStorageRequest has {0} safearray input parameters.", num);
			}
			for (int i = 0; i < num; i++)
			{
				array[i] = communicator.UnmarshalIStreamBridge(this);
			}
		}
		IStreamBridge ppistmbResponse = null;
		object[] ppsaReferences = null;
		bool callFailed = true;
		uint num2 = 2147500037u;
		try
		{
			m_serverStorageBridge.ExecuteHotStorageRequest(pistmbRequest, array, out ppistmbResponse, out ppsaReferences);
			callFailed = false;
			num2 = 0u;
		}
		catch (Exception e)
		{
			num2 = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num2);
		communicator.MarshalIStreamBridge(ppistmbResponse, m_streamList);
		if (ppsaReferences == null)
		{
			communicator.MarshalBool(arg: false);
			return;
		}
		communicator.MarshalBool(arg: true);
		communicator.MarshalInt32(ppsaReferences.Length);
		if (ppsaReferences.Length > 0)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox ServerStorageBridge_ExecuteHotStorageRequest has {0} safearray output parameters.", ppsaReferences.Length);
		}
		for (int j = 0; j < ppsaReferences.Length; j++)
		{
			communicator.MarshalIStreamBridge((IStreamBridge)ppsaReferences[j], m_streamList);
		}
	}

	private void CallServerStorageBridge_ExecuteColdStorageRequest(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge pistmbRequest = communicator.UnmarshalIStreamBridge(this);
		object[] array;
		if (!communicator.UnmarshalBool())
		{
			array = null;
		}
		else
		{
			int num = communicator.UnmarshalInt32();
			array = new object[num];
			if (num > 0)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox ServerStorageBridge_ExecuteColdStorageRequest has {0} safearray input parameters.", num);
			}
			for (int i = 0; i < num; i++)
			{
				array[i] = communicator.UnmarshalIStreamBridge(this);
			}
		}
		string bstrThicketFolderSuffix = communicator.UnmarshalString();
		IStreamBridge ppistmbResponse = null;
		object[] ppsaReferences = null;
		bool callFailed = true;
		uint num2 = 2147500037u;
		try
		{
			m_serverStorageBridge.ExecuteColdStorageRequest(pistmbRequest, array, bstrThicketFolderSuffix, out ppistmbResponse, out ppsaReferences);
			callFailed = false;
			num2 = 0u;
		}
		catch (Exception e)
		{
			num2 = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num2);
		communicator.MarshalIStreamBridge(ppistmbResponse, m_streamList);
		if (ppsaReferences == null)
		{
			communicator.MarshalBool(arg: false);
			return;
		}
		communicator.MarshalBool(arg: true);
		communicator.MarshalInt32(ppsaReferences.Length);
		if (ppsaReferences.Length > 0)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox ServerStorageBridge_ExecuteColdStorageRequest  has {0} safearray output parameters.", ppsaReferences.Length);
		}
		for (int j = 0; j < ppsaReferences.Length; j++)
		{
			communicator.MarshalIStreamBridge((IStreamBridge)ppsaReferences[j], m_streamList);
		}
	}

	private unsafe void CallStreamBridge_Read(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge streamBridge = communicator.UnmarshalIStreamBridgeIfItMustExist(this);
		uint num = 0u;
		uint num2 = communicator.UnmarshalUInt32();
		ULS.SendTraceTag(874007u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox requested to read {0} bytes from a IStreamBridge.", num2);
		if (num2 > m_ReadBufferSize.Length)
		{
			throw new InvalidOperationException();
		}
		bool callFailed = true;
		uint num3 = 2147500037u;
		try
		{
			fixed (byte* readBufferSize = m_ReadBufferSize)
			{
				IntPtr pv = new IntPtr(readBufferSize);
				num = streamBridge.Read(pv, num2);
			}
			callFailed = false;
			num3 = 0u;
		}
		catch (Exception e)
		{
			num3 = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num3);
		communicator.MarshalUInt32(num);
		communicator.MarshalBytes(m_ReadBufferSize, 0, (int)num);
	}

	private void CallStreamBridge_Size(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge streamBridge = communicator.UnmarshalIStreamBridgeIfItMustExist(this);
		bool callFailed = true;
		uint num = 2147500037u;
		ulong arg = 0uL;
		try
		{
			arg = streamBridge.Size();
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalUInt64(arg);
	}

	private void CallStreamBridge_CanSeek(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge streamBridge = communicator.UnmarshalIStreamBridgeIfItMustExist(this);
		bool callFailed = true;
		uint num = 2147500037u;
		bool arg = false;
		try
		{
			arg = streamBridge.CanSeek();
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalBool(arg);
	}

	private void CallStreamBridge_Seek(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge streamBridge = communicator.UnmarshalIStreamBridgeIfItMustExist(this);
		long cbDistance = communicator.UnmarshalInt64();
		tagSeekOrigin soOrigin = (tagSeekOrigin)communicator.UnmarshalInt32();
		ulong arg = 0uL;
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			arg = streamBridge.Seek(cbDistance, soOrigin);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
		communicator.MarshalUInt64(arg);
	}

	private void CallStreamBridge_PrefetchRange(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge streamBridge = communicator.UnmarshalIStreamBridgeIfItMustExist(this);
		long offset = communicator.UnmarshalInt64();
		long cb = communicator.UnmarshalInt64();
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			streamBridge.PrefetchRange(offset, cb);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
	}

	private void CallStreamBridge_Close(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		IStreamBridge streamBridge = communicator.UnmarshalIStreamBridgeIfItMustExist(this);
		bool callFailed = true;
		uint num = 2147500037u;
		try
		{
			StreamBridgeProxyOnHost streamBridgeProxyOnHost = streamBridge as StreamBridgeProxyOnHost;
			streamBridgeProxyOnHost?.Close();
			CleanupHelper.CloseOrDispose(streamBridgeProxyOnHost, releaseComObject: false);
			callFailed = false;
			num = 0u;
		}
		catch (Exception e)
		{
			num = SPServerStorageBridge.hrResultFromException(e);
		}
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed, num);
	}

	private void CallSandboxLogVerbose(SandboxMessageType messageType, SandboxCommunicator communicator)
	{
		string text = communicator.UnmarshalString();
		ULS.SendTraceTag(874008u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "csi server sandbox SandboxLogVerbose: {0}", text);
		communicator.StartSendMessage();
		communicator.MarshalSandboxMessageTypeEnd(messageType, callFailed: false, 0u);
	}

	internal bool EventLoopFor(SandboxMessageType sandboxMessageType, SandboxCommunicator communicator)
	{
		while (true)
		{
			MessageType messageType = communicator.StartGetMessage();
			ULS.SendTraceTag(874009u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox Host executing message type {0}_{1}", messageType.type, messageType.isStart ? "Start" : "End");
			if (messageType.type == sandboxMessageType && !messageType.isStart)
			{
				return !messageType.isCallFailed;
			}
			if (!messageType.isStart)
			{
				break;
			}
			switch (messageType.type)
			{
			case SandboxMessageType.ServerStorageBridge_GetFileAndMetaDataReadStreams:
				CallServerStorageBridge_GetFileAndMetaDataReadStreams(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_GetExpectedAccess:
				CallServerStorageBridge_GetExpectedAccess(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_ReleaseSystemExclusiveLock:
				CallServerStorageBridge_ReleaseSystemExclusiveLock(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_GetEtag:
				CallServerStorageBridge_GetEtag(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_GetContentTagAndDirtyState:
				CallServerStorageBridge_GetContentTagAndDirtyState(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_GetNextContentTag:
				CallServerStorageBridge_GetNextContentTag(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_CompareContentTags:
				CallServerStorageBridge_CompareContentTags(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_CompareEtags:
				CallServerStorageBridge_CompareEtags(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_GetMaximumFileSize:
				CallServerStorageBridge_GetMaximumFileSize(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_GetFileID:
				CallServerStorageBridge_GetFileID(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_MarkFileDirty:
				CallServerStorageBridge_MarkFileDirty(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_ExecuteHotStorageRequest:
				CallServerStorageBridge_ExecuteHotStorageRequest(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_ExecuteColdStorageRequest:
				CallServerStorageBridge_ExecuteColdStorageRequest(messageType.type, communicator);
				break;
			case SandboxMessageType.StreamBridge_Read:
				CallStreamBridge_Read(messageType.type, communicator);
				break;
			case SandboxMessageType.StreamBridge_Size:
				CallStreamBridge_Size(messageType.type, communicator);
				break;
			case SandboxMessageType.StreamBridge_CanSeek:
				CallStreamBridge_CanSeek(messageType.type, communicator);
				break;
			case SandboxMessageType.StreamBridge_Seek:
				CallStreamBridge_Seek(messageType.type, communicator);
				break;
			case SandboxMessageType.StreamBridge_PrefetchRange:
				CallStreamBridge_PrefetchRange(messageType.type, communicator);
				break;
			case SandboxMessageType.StreamBridge_Close:
				CallStreamBridge_Close(messageType.type, communicator);
				break;
			case SandboxMessageType.SandboxLogVerbose:
				CallSandboxLogVerbose(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_PutStreams:
				CallServerStorageBridge_PutStreams(messageType.type, communicator);
				break;
			case SandboxMessageType.ServerStorageBridge_PutMetaDataStream:
				CallServerStorageBridge_PutMetaDataStream(messageType.type, communicator);
				break;
			default:
				throw new InvalidOperationException();
			}
			ULS.SendTraceTag(874010u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.VerboseEx, "csi server sandbox Host finished executing message type {0}", messageType.type);
		}
		throw new InvalidOperationException();
	}

	public void Dispose()
	{
		foreach (IStreamBridge stream in m_streamList)
		{
			CleanupHelper.CloseOrDispose(stream, releaseComObject: true);
		}
	}
}
