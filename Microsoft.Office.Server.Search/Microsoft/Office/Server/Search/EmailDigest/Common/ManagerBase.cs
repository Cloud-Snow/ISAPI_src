using System;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Delve;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.Server.Search.EmailDigest.Common;

internal class ManagerBase
{
	private const string ColorCSS = "<a style='color:#999;' href={0}>";

	private const string AnchorTag = "</a>";

	private readonly string ULSPrefix;

	internal ManagerBase()
	{
	}

	internal ManagerBase(string ULSPrefix)
	{
		this.ULSPrefix = ULSPrefix;
	}

	protected bool IsCurrentUserOptedOut(string personEmail, UserProfileManager profileManger)
	{
		try
		{
			UserProfile userProfileByEmail = profileManger.GetUserProfileByEmail(personEmail);
			return Microsoft.Office.Server.Search.Delve.DelveSettings.GetFlag(userProfileByEmail, Microsoft.Office.Server.Search.Delve.DelveSettings.Flag.EmailDigestOptOut);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644048u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, ULSPrefix + "Cannot get profile or delve settings for the user. Will consider it opted out. Exception: {0}", ex);
			return true;
		}
	}

	protected void PopulateDelveIcon(Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase content, TenantCacheBase tenantCache, string delveIconName, string iconFileExtension)
	{
		if (tenantCache.DelveIconCache.Data == null)
		{
			tenantCache.DelveIconCache = Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.GetDelveIcon(delveIconName, iconFileExtension);
			ULS.SendTraceTag(7644049u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, ULSPrefix + "loaded Delve icon");
		}
		content.DelveIcon = tenantCache.DelveIconCache;
	}

	protected void PopulateContentId(Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase content)
	{
		content.Id = Guid.NewGuid();
	}

	protected void PopulateLinkToUnsubscribe(Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase content, TenantCacheBase tenantCache)
	{
		content.LinkToUnsubscribe = Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.GetUnsubscribeLink(tenantCache.DelveUserPath, content.Id);
	}

	protected void PopulateUnsubscribeText(Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase content, string unsubscribeString)
	{
		try
		{
			content.UnsubscribeText = unsubscribeString.Replace("{0}", string.Format(CultureInfo.InvariantCulture, "<a style='color:#999;' href={0}>", new object[1] { content.LinkToUnsubscribe })).Replace("{1}", "</a>");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644050u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, ULSPrefix + "Failed to extract Unsubscribe Text {0}", ex);
		}
	}

	protected string GenerateHtml(Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase content, Microsoft.Office.Server.Search.EmailDigest.Common.IEmailXslt emailXslt)
	{
		DataContractSerializer dataContractSerializer = new DataContractSerializer(content.GetType(), Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.KnownXsltTypes);
		using SPChunkedStream sPChunkedStream = new SPChunkedStream();
		dataContractSerializer.WriteObject(sPChunkedStream, content);
		sPChunkedStream.Position = 0L;
		ULS.SendTraceTag(7644051u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "serialized content length: {0}", sPChunkedStream.Length);
		return emailXslt.GetHtml(sPChunkedStream);
	}
}
