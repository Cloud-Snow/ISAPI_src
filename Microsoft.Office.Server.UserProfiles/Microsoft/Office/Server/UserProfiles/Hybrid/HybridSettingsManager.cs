using System;
using System.Globalization;
using System.Linq;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles.Hybrid;

public sealed class HybridSettingsManager
{
	private readonly SPServiceContext m_serviceContext;

	private readonly Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_upaProxy;

	private readonly Guid m_partitionId;

	private readonly AudienceManager m_audienceManager;

	private readonly SPO365LinkSettings m_hybridPersonalSiteLinksConfiguration;

	public SPO365LinkSettings PersonalSiteLinkConfiguration => m_hybridPersonalSiteLinksConfiguration;

	public HybridSettingsManager()
	{
		if (ServerApplication.IsSPO)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Exception_Hybrid_SPONotSupported));
		}
		SPFarm local = SPFarm.Local;
		SPSiteSubscriptionCollection siteSubscriptions = local.SiteSubscriptions;
		if (siteSubscriptions.Count > 1)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_MultiTenantNotSupported), new object[1] { siteSubscriptions.Count }));
		}
		SPSiteSubscriptionIdentifier sPSiteSubscriptionIdentifier;
		if (siteSubscriptions.Count == 1)
		{
			SPSiteSubscription sPSiteSubscription = siteSubscriptions.First();
			sPSiteSubscriptionIdentifier = sPSiteSubscription.Id;
		}
		else
		{
			sPSiteSubscriptionIdentifier = SPSiteSubscriptionIdentifier.Default;
		}
		m_serviceContext = SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, sPSiteSubscriptionIdentifier);
		m_upaProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_serviceContext);
		Initialize(out m_partitionId, out m_hybridPersonalSiteLinksConfiguration, out m_audienceManager);
		ULS.SendTraceTag(7914455u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Initialized using local farm for site subscription ID {0}", sPSiteSubscriptionIdentifier);
	}

	public HybridSettingsManager(SPServiceContext context)
	{
		if (ServerApplication.IsSPO)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Exception_Hybrid_SPONotSupported));
		}
		if (null == context)
		{
			throw new ArgumentNullException("context");
		}
		m_serviceContext = context;
		m_upaProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(m_serviceContext);
		Initialize(out m_partitionId, out m_hybridPersonalSiteLinksConfiguration, out m_audienceManager);
		ULS.SendTraceTag(7914456u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Initialized using current service context {0}", m_serviceContext);
	}

	private void Initialize(out Guid partitionId, out SPO365LinkSettings hybridPersonalSiteLinksConfiguration, out AudienceManager audienceManager)
	{
		if (null == m_upaProxy || m_upaProxy.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Exception_UserProfileGlobal_ApplicationNotAvailable));
		}
		partitionId = m_upaProxy.GetRawPartitionID(m_serviceContext.SiteSubscriptionId);
		audienceManager = new AudienceManager(m_upaProxy, partitionId);
		hybridPersonalSiteLinksConfiguration = new SPO365LinkSettings(m_upaProxy, audienceManager, m_partitionId);
	}
}
