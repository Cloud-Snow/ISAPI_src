using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPTenantSiteCollectionIterator
{
	public delegate void SiteProcessor(SPSite site);

	public delegate bool SiteProcessorErrorCallout(SPSite site, Exception e);

	private bool m_cancel;

	private bool m_cancelled;

	public bool Cancel
	{
		get
		{
			return m_cancel;
		}
		set
		{
			m_cancel = value;
		}
	}

	public bool Cancelled => m_cancelled;

	public bool ShouldCancel()
	{
		if (!Cancelled)
		{
			m_cancelled = Cancel;
		}
		return Cancelled;
	}

	protected virtual void ResumeProcessSites(SPSiteSubscriptionSiteCollection sites, out int cSites, out int iSite)
	{
		if (sites == null)
		{
			throw new ArgumentNullException("sites");
		}
		cSites = sites.Count;
		iSite = 0;
	}

	protected virtual void OnProcessedSite(SPSite site, string strSiteName)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (string.IsNullOrEmpty(strSiteName))
		{
			strSiteName = "(root site collection)";
		}
		if (!Cancelled)
		{
			ULS.SendTraceTag(6094947u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "SPTenantSiteCollectionIterator - Processed site: {0}", strSiteName);
		}
		else
		{
			ULS.SendTraceTag(6094976u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "SPTenantSiteCollectionIterator - Paused processing site: {0}", strSiteName);
		}
	}

	public void ProcessSites(SPSiteSubscriptionSiteCollection sites, SiteProcessor siteProcessor, SiteProcessorErrorCallout errorCallout)
	{
		if (sites == null)
		{
			throw new ArgumentNullException("sites");
		}
		if (siteProcessor == null)
		{
			throw new ArgumentNullException("siteProcessor");
		}
		ResumeProcessSites(sites, out var cSites, out var i);
		for (; i < cSites; i++)
		{
			SPSite sPSite = sites.ItemAtIndex(i) as SPSite;
			try
			{
				using (new SPMonitoredScope("Process Site : " + sPSite.ID))
				{
					siteProcessor(sPSite);
					OnProcessedSite(sPSite, sPSite.ID.ToString());
				}
			}
			catch (Exception e)
			{
				if (errorCallout == null || errorCallout(sPSite, e))
				{
					throw;
				}
			}
			finally
			{
				sPSite.Close();
			}
			if (ShouldCancel())
			{
				break;
			}
		}
	}
}
