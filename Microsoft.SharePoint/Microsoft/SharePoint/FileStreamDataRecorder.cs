using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

internal class FileStreamDataRecorder
{
	private const ulong m_bytesPerTallyingUnit = 1024uL;

	internal static void RecordFileReadData(long readFileByteCount)
	{
		SPAggregateResourceTally.ChargeCurrent(SPResourceKind.FileStreamBytesRead, ConvertBytesToTallyingUnits((ulong)readFileByteCount));
		ULS.SendTraceTag(5888217u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.VerboseEx, "Reading '{0}' byteCount.", readFileByteCount);
	}

	internal static void RecordFileWriteData(ulong writtenFileByteCount)
	{
		SPAggregateResourceTally.ChargeCurrent(SPResourceKind.FileStreamBytesWritten, ConvertBytesToTallyingUnits(writtenFileByteCount));
		ULS.SendTraceTag(5888218u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.VerboseEx, "Writing '{0}' byteCount.", writtenFileByteCount);
	}

	private static int ConvertBytesToTallyingUnits(ulong byteCount)
	{
		int result = 0;
		if (byteCount != 0)
		{
			result = 1 + (int)byteCount;
		}
		return result;
	}
}
