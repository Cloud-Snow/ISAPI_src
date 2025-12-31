using System;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal sealed class SPFileBITSStreamInfo
{
	private const int StreamInfoCurrentVersion = 1;

	public Guid ParentDocId { get; private set; }

	public string Name { get; private set; }

	public Guid BITSSessionID { get; private set; }

	public string OriginalETag { get; private set; }

	public string FinalETag { get; private set; }

	public byte[] StreamHash { get; private set; }

	public long OriginalLength { get; private set; }

	public byte[] Sha1Hash => SPFile.GetHashFromStreamHash(StreamHash, 0);

	public byte[] XorHash => SPFile.GetHashFromStreamHash(StreamHash, 2);

	public SPFileBITSStreamInfo(Guid ParentDocId, string Name, Guid BITSSessionID, string OriginalETag, string FinalETag, byte[] StreamHash, long OriginalLength)
	{
		this.ParentDocId = ParentDocId;
		this.Name = Name;
		this.BITSSessionID = BITSSessionID;
		this.OriginalETag = OriginalETag;
		this.FinalETag = FinalETag;
		this.StreamHash = StreamHash;
		this.OriginalLength = OriginalLength;
	}

	public static SPFileBITSStreamInfo FromString(string propStr)
	{
		string[] array = propStr.Split(new string[1] { ";#" }, 8, StringSplitOptions.None);
		if (array.Length != 8)
		{
			ULS.SendTraceTag(9188443u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFileBITSStreamInfo::FromString - old version");
			return null;
		}
		if (!int.TryParse(array[0], out var result) || result != 1)
		{
			ULS.SendTraceTag(9188444u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFileBITSStreamInfo::FromString version read: {0} Current: {1}", array[0], 1);
			return null;
		}
		if (!Guid.TryParse(array[1], out var result2))
		{
			ULS.SendTraceTag(9188445u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFileBITSStreamInfo::FromString failed to parse the ParentId: {0}", array[1]);
			return null;
		}
		string name = array[2];
		if (!Guid.TryParse(array[3], out var result3))
		{
			ULS.SendTraceTag(9188446u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFileBITSStreamInfo::FromString failed to parse the BITSSessionId: {0}", array[3]);
			return null;
		}
		string originalETag = array[4];
		string finalETag = array[5];
		byte[] streamHash = SPUtility.HexStringToByteArray(array[6]);
		if (!long.TryParse(array[7], out var result4))
		{
			ULS.SendTraceTag(9188447u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFileBITSStreamInfo::FromString failed to parse the file length: {0}", array[7]);
			return null;
		}
		return new SPFileBITSStreamInfo(result2, name, result3, originalETag, finalETag, streamHash, result4);
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "{0};#{1};#{2};#{3};#{4};#{5};#{6};#{7}", 1, ParentDocId, Name, BITSSessionID, OriginalETag, FinalETag, SPUtility.HexStringFromBytes(StreamHash), OriginalLength);
	}
}
