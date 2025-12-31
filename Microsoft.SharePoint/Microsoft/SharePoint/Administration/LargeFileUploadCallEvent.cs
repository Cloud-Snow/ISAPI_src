using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class LargeFileUploadCallEvent : SPSimpleUsageEvent
{
	internal string Method;

	internal Guid UploadId;

	internal long FileOffset;

	internal long Length;

	public LargeFileUploadCallEvent(string pMethod, Guid pUploadId, long pFileOffset, long pLength)
	{
		Method = pMethod;
		UploadId = pUploadId;
		FileOffset = pFileOffset;
		Length = pLength;
	}

	internal LargeFileUploadCallEvent()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Method", Method);
		dictionary.Add("UploadId", UploadId);
		dictionary.Add("FileOffset", FileOffset);
		dictionary.Add("Length", Length);
		SPSimpleUsageEventLog.WriteLog("LargeFileUploadCallEvent", dictionary);
	}

	public static void WriteLog(string pMethod, Guid pUploadId, long pFileOffset, long pLength)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Method", pMethod);
		dictionary.Add("UploadId", pUploadId);
		dictionary.Add("FileOffset", pFileOffset);
		dictionary.Add("Length", pLength);
		SPSimpleUsageEventLog.WriteLog("LargeFileUploadCallEvent", dictionary);
	}
}
