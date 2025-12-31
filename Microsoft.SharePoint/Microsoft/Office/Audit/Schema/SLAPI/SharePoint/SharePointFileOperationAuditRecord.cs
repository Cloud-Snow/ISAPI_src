using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Audit.Schema.SLAPI.SharePoint;

[DataContract]
public class SharePointFileOperationAuditRecord : SharePointBaseAuditRecord
{
	private readonly char[] SpDirectorySeparatorChars = new char[2] { '/', '\\' };

	[DataMember(EmitDefaultValue = false, IsRequired = true, Name = "<SiteUrl>")]
	public string SiteUrl { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<SourceRelativeUrl>")]
	public string SourceRelativeUrl { get; set; }

	[DataMember(EmitDefaultValue = false, IsRequired = true, Name = "<SourceFileName>")]
	public string SourceFileName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SourceFileExtension { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<DestinationRelativeUrl>")]
	public string DestinationRelativeUrl { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<DestinationFileName>")]
	public string DestinationFileName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string DestinationFileExtension { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<UserSharedWith>")]
	public string UserSharedWith { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SharingType { get; set; }

	public void SetObjectInfoFromNativePath(Guid siteId, string srcRelUrl)
	{
		if (string.IsNullOrEmpty(srcRelUrl))
		{
			ULS.SendTraceTag(8185869u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "Empty srcRelUrl in Operation={0}.", base.Operation);
			return;
		}
		base.Site = siteId;
		SiteUrl = srcRelUrl;
		SourceFileName = SPUtility.GetUrlFileName(srcRelUrl.TrimEnd(SpDirectorySeparatorChars));
		SourceFileExtension = SPUtility.GetUrlLeafExtension(srcRelUrl);
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			ULS.SendTraceTag(9226186u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "Could not retrive SPFarm.Local in Operation={0}.", base.Operation);
			return;
		}
		ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupById(siteId, local);
		if (iSPSiteLookupInfo == null)
		{
			ULS.SendTraceTag(9226187u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "Could not retrive SPSiteLookupInfo in Operation={0}.", base.Operation);
			return;
		}
		Uri uri;
		string text;
		if (iSPSiteLookupInfo.HostHeaderIsSiteName)
		{
			SiteUrl = SPHostHeaderSiteUri.GetSchemeString(iSPSiteLookupInfo.HostHeaderSiteUriScheme) + Uri.SchemeDelimiter + iSPSiteLookupInfo.Path;
			if (!SiteUrl.EndsWith("/", StringComparison.Ordinal))
			{
				SiteUrl += "/";
			}
			uri = new Uri(SiteUrl);
			text = SPHostHeaderSiteUri.GetSchemeString(iSPSiteLookupInfo.HostHeaderSiteUriScheme) + Uri.SchemeDelimiter + uri.Host;
		}
		else
		{
			text = ((SPWebApplication)SPFarm.Local.GetObject(iSPSiteLookupInfo.ApplicationId)).GetResponseUri(SPUrlZone.Default).ToString();
			uri = new Uri(text.Substring(0, text.Length - 1) + (iSPSiteLookupInfo.Path.EndsWith("/", StringComparison.Ordinal) ? iSPSiteLookupInfo.Path : (iSPSiteLookupInfo.Path + "/")));
			SiteUrl = uri.ToString();
		}
		base.ObjectId = SPUrlUtility.CombineUrl(text, srcRelUrl);
		Uri uri2 = new Uri(base.ObjectId);
		string url = Utility.CanonicalizeFullOrRelativeUrl(uri.MakeRelativeUri(uri2).ToString(), includeQueryString: true);
		SourceRelativeUrl = SPUtility.GetUrlDirectory(url);
	}

	public void SetObjectInfoFromManagedPath(SPWeb spWeb, string parentFolderName, string srcFile, string fileActivity, string dstRelUrl)
	{
		if (spWeb != null)
		{
			SPSite site = spWeb.Site;
			base.Site = site.ID;
			Uri uri = new Uri(site.Url.EndsWith("/") ? site.Url : (site.Url + "/"));
			SiteUrl = uri.ToString();
			Uri uri2 = new Uri(spWeb.Url.EndsWith("/") ? spWeb.Url : (spWeb.Url + "/"));
			string text = uri.MakeRelativeUri(uri2).ToString();
			string a = srcFile;
			if (!string.IsNullOrEmpty(parentFolderName))
			{
				a = SPUrlUtility.CombineUrl(parentFolderName, a);
			}
			if (!string.IsNullOrEmpty(text))
			{
				a = SPUrlUtility.CombineUrl(text, a);
			}
			if (string.Compare(fileActivity, SharePointAuditOperation.FileMoved.ToString()) == 0)
			{
				SPUtility.Swap(ref a, ref dstRelUrl);
			}
			base.ObjectId = SPUrlUtility.CombineUrl(SiteUrl, a);
			SourceRelativeUrl = SPUtility.GetUrlDirectory(a);
			SourceFileName = SPUtility.GetUrlFileName(a.TrimEnd(SpDirectorySeparatorChars));
			SourceFileExtension = SPUtility.GetUrlLeafExtension(a);
			if (dstRelUrl != null)
			{
				DestinationRelativeUrl = SPUtility.GetUrlDirectory(dstRelUrl);
				DestinationFileName = SPUtility.GetUrlFileName(dstRelUrl.TrimEnd(SpDirectorySeparatorChars));
				DestinationFileExtension = SPUtility.GetUrlLeafExtension(dstRelUrl);
			}
		}
	}

	public SharePointFileOperationAuditRecord()
	{
		base.RecordType = AuditLogRecordType.SharePointFileOperation;
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
		if (string.IsNullOrEmpty(SiteUrl))
		{
			throw new ExpectedValueException("SharePointFileOperationAuditRecord", "SiteUrl");
		}
		if (string.IsNullOrEmpty(SourceFileName))
		{
			throw new ExpectedValueException("SharePointFileOperationAuditRecord", "SourceFileName");
		}
	}

	[OnDeserializing]
	private void OnDeserializing(StreamingContext context)
	{
		Initialize();
	}
}
