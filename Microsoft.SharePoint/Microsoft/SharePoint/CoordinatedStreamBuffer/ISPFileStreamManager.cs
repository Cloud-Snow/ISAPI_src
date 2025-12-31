using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Library;

namespace Microsoft.SharePoint.CoordinatedStreamBuffer;

[ComImport]
[ComVisible(true)]
[Guid("87650EFB-3FD9-4E5F-8326-12B07E5868AB")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface ISPFileStreamManager
{
	ILockBytes CreateOutputLockBytes(long cbContentHint);

	ILockBytes GetOutputLockBytes();

	ILockBytes GetInputLockBytes();

	ILockBytes SetOutputLockBytes(ILockBytes ilbIn);

	unsafe void SetInputLockBytes(bool bCopy, byte* pbData, int cbData);

	void SetUserAgent(string userAgent);

	void XferOutputToInput();

	void StartCoherencyCheckOnInput(bool persistBITSInfo, Guid parentDocId, string serverRelUrl, Guid BITSSessionId, string oldETag, string newETag, out string BITSInfo, bool recalculateHash);

	void RevokeInputOwnership();

	void ComputeStreamsToWrite(long putDocOpt, Guid databaseId, ref SPFileInfo pTargetFileInfo, out bool useTVP, out bool doBatchedWrite, out byte newStreamSchema, out long newBSNBump, out int newNumStreams, out long totalStreamLength, out bool doFullStreamBind, IntPtr pbStreamHash, out int cbStreamHash);

	void BindAllStreamsToTVP(ref SPFileInfo fileInfo, int tvpParamStreamData, int tvpParamBSNData);

	void BindDataChunk(bool bindFullStream, int streamOrd, long offset, int dataParamOrd, out int bytesRead);

	void GetStreamInfo(ref SPFileInfo fileInfo, IntPtr pbExternalId, int streamOrd, out long newBSN, out byte newType, out long newSize, out bool isRbs, out int cbExternalId, out Guid absId, IntPtr pbAbsInfo, out int cbAbsInfo, out bool isInAzure);

	bool ShouldUseTVPForSetStreams();

	void SetStreams(int tvpParamAddBlobs, int tvpParamDelBlobs, int paramDelAllStreams, int tvpParamMoveBlobsFromContentAlloc);

	void SetStreamsNoTVP(int streamOrdParam);

	void BindFileInfoToInput(ref SPFileInfo pfileInfo);

	void GenerateStreamHashFromInput(IntPtr pbStreamHash, out int cbStreamHash);
}
