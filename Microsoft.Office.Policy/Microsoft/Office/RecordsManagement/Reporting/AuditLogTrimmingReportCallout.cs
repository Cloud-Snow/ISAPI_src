using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.Reporting;

public sealed class AuditLogTrimmingReportCallout : IAuditLogTrimmingCallout
{
	private const string s_AuditLogReportStorageLocation = "_AuditLogReportStorageLocation";

	private const string s_strAuditReportExtension = ".xlsx";

	private const string s_strAuditReportTemplateFileName = "audit.xlsx";

	private static ExcelTemplateReport GetAuditReport(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return new ExcelTemplateReport(site, Path.Combine(ReportingFeatureReceiver.GetReportTemplatesDirectory(site.CompatibilityLevel), "audit.xlsx"), typeof(AuditReport).FullName, typeof(AuditReportGenerator).FullName);
	}

	private static string GetAuditReportName(SPSite site, DateTime deleteEndDate, int reportNo)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return ReportBase.GenerateReportFileName(PolicyResourceManager.Ids.AuditReportDefaultReportName, site.RootWeb.Title, deleteEndDate, reportNo);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	bool IAuditLogTrimmingCallout.AuditLogTrimming(SPSite site, DateTime deleteEndDate)
	{
		bool fContinueTrimming = false;
		CultureUtility.RunWithWebCulture(site.RootWeb, delegate
		{
			SPFolder auditReportStorageLocation = GetAuditReportStorageLocation(site, fThrowIfNotExists: true);
			if (auditReportStorageLocation != null)
			{
				string text = deleteEndDate.ToString(CultureInfo.InvariantCulture);
				ULS.SendTraceTag(830039922u, ULSCat.msoulscat_DLC_Reporting, ULSTraceLevel.High, "Generating audit log report for site {0} of entries that occurred before {1}.", site.Url, text);
				ExcelTemplateReport auditReport = GetAuditReport(site);
				int num = auditReport.AggregateReports(new Hashtable { ["RangeEnd"] = deleteEndDate }, auditReportStorageLocation, (int reportNo) => GetAuditReportName(site, deleteEndDate, reportNo));
				ULS.SendTraceTag(830039923u, ULSCat.msoulscat_DLC_Reporting, ULSTraceLevel.High, "Generated {0} audit log reports for site {1} of entries that occurred before {2}.", num, site.Url, text);
				if (num > 0)
				{
					fContinueTrimming = true;
				}
			}
			else
			{
				ULS.SendTraceTag(830039924u, ULSCat.msoulscat_DLC_Reporting, ULSTraceLevel.Medium, "Audit log reports are not being generated for site {0}.", site.Url);
				fContinueTrimming = true;
			}
		});
		return fContinueTrimming;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IAuditLogTrimmingCallout.AuditLogTrimmed(SPSite site, DateTime deleteEndDate)
	{
	}

	public static string GetAuditReportStorageLocationUrl(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return site.RootWeb.Properties["_AuditLogReportStorageLocation"];
	}

	public static SPFolder GetAuditReportStorageLocation(SPSite site, bool fThrowIfNotExists)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPFolder folder = null;
		string auditReportStorageLocationUrl = GetAuditReportStorageLocationUrl(site);
		if (!string.IsNullOrEmpty(auditReportStorageLocationUrl) && SPFolderHierarchy.TryGetFolderByUrl(site.RootWeb, auditReportStorageLocationUrl, out folder) && !folder.Exists)
		{
			folder = null;
			if (fThrowIfNotExists)
			{
				ULSEvent.eventDlcRptInvalidStgLoc_ss.Send(site.Url, auditReportStorageLocationUrl);
				throw new DirectoryNotFoundException(Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportInvalidRptStgLoc, auditReportStorageLocationUrl));
			}
		}
		return folder;
	}

	public static void SetAuditReportStorageLocation(SPSite site, string strFolder)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		string auditReportStorageLocationUrl = GetAuditReportStorageLocationUrl(site);
		if (CaseInsensitiveComparer.DefaultInvariant.Compare(auditReportStorageLocationUrl, strFolder) != 0)
		{
			if (string.IsNullOrEmpty(strFolder))
			{
				site.RootWeb.Properties["_AuditLogReportStorageLocation"] = string.Empty;
			}
			else
			{
				if (!SPFolderHierarchy.TryGetFolderByUrl(site.RootWeb, strFolder, out var folder) || !folder.Exists)
				{
					throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.AuditReportInvalidRptStgLoc, strFolder));
				}
				site.RootWeb.Properties["_AuditLogReportStorageLocation"] = folder.ServerRelativeUrl;
			}
			site.RootWeb.Properties.Update();
		}
		if (!string.IsNullOrEmpty(strFolder) && string.IsNullOrEmpty(site.AuditLogTrimmingCallout))
		{
			site.AuditLogTrimmingCallout = typeof(AuditLogTrimmingReportCallout).AssemblyQualifiedName;
		}
	}

	public AuditLogTrimmingReportCallout()
	{
	}
}
