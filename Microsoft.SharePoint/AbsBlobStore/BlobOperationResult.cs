using System;

namespace AbsBlobStore;

internal class BlobOperationResult
{
	public ErrorCodes ErrorCode { get; set; }

	public ErrorCodes ChainedErrorCode { get; set; }

	public ErrorCodes PreExecuteErrorCode { get; set; }

	public Exception Exception { get; set; }

	public string ContentMD5 { get; set; }

	internal bool ReadFromFarContainer { get; set; }

	internal BlobOperationResult()
	{
		ErrorCode = ErrorCodes.OperationPending;
	}
}
