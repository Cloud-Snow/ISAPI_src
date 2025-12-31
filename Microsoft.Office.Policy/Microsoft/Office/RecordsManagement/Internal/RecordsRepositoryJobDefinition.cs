using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.RecordsManagement.Internal;

[Guid("FCD14F7A-E0EE-4CA4-992E-AA3D14AF3C4A")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class RecordsRepositoryJobDefinition : SPAllSitesJobDefinition
{
	public const string JobName = "RouterProcessingJob";

	public override bool EnableBackup => true;

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepositoryJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.RecordsRepositoryJobDescription);

	public RecordsRepositoryJobDefinition()
	{
	}

	public RecordsRepositoryJobDefinition(SPWebApplication webApp)
		: base("RouterProcessingJob", webApp)
	{
	}

	[Obsolete("Please use RecordsRepositoryJobDefinition(SPWebApplication).")]
	public RecordsRepositoryJobDefinition(string name, SPService service, SPServer server, SPJobLockType lockType)
	{
		throw new InvalidOperationException();
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		DateTime now = DateTime.Now;
		ULS.SendTraceTag(1952608611u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Medium, "Content Organizer Processing has started");
		base.Execute(contentDatabase, jobState);
		DateTime now2 = DateTime.Now;
		ULS.SendTraceTag(1952608614u, ULSCat.msoulscat_DLC_OfficialFile, ULSTraceLevel.Medium, "Content Organizer Processing has finished.\nTime Spent: {0}. Database: {1}.", now2.Subtract(now).ToString(), contentDatabase.Name);
	}

	public override void ProcessSite(SPSite siteToProcess, SPJobState jobState)
	{
		if (siteToProcess == null)
		{
			throw new ArgumentNullException("siteToProcess");
		}
		try
		{
			TimerJobUtility tju = new TimerJobUtility("RouterProcessingJob", jobState);
			tju.CancellationGranularity = IterationGranularity.Item;
			tju.ResumeGranularity = IterationGranularity.Web;
			tju.ProcessSite(siteToProcess, delegate(SPSite site)
			{
				tju.ProcessSite(site, delegate(SPWeb web)
				{
					EcmDocumentRoutingWeb ecmDocumentRoutingWeb = new EcmDocumentRoutingWeb(web);
					if (ecmDocumentRoutingWeb.IsRoutingEnabled)
					{
						if (ecmDocumentRoutingWeb.IsEmailRoutingEnabled)
						{
							EmailRecordsHandler.ProcessEmailRecords(web, tju);
						}
						ecmDocumentRoutingWeb.SyncAllShadowContentTypes();
						ecmDocumentRoutingWeb.ProcessWaitingFiles(tju);
					}
				}, delegate(SPWeb web, Exception e)
				{
					ULSEvent.eventDlcRtgProcessingFailedWeb_ss.Send(web.Url, e.ToString());
					return false;
				});
			});
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcRtgProcessingFailedSite_ss.Send(siteToProcess.Url, ex.ToString());
		}
	}
}
