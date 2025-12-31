using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class LightboxView : SPSimpleUsageEvent
{
	internal string MediaUrl;

	internal string FileExtension;

	public LightboxView(string pMediaUrl, string pFileExtension)
	{
		MediaUrl = pMediaUrl;
		FileExtension = pFileExtension;
	}

	internal LightboxView()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("MediaUrl", MediaUrl);
		dictionary.Add("FileExtension", FileExtension);
		SPSimpleUsageEventLog.WriteLog("LightboxView", dictionary);
	}

	public static void WriteLog(string pMediaUrl, string pFileExtension)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("MediaUrl", pMediaUrl);
		dictionary.Add("FileExtension", pFileExtension);
		SPSimpleUsageEventLog.WriteLog("LightboxView", dictionary);
	}
}
