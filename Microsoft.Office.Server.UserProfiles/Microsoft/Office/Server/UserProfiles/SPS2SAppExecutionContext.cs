using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SPS2SAppExecutionContext : Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase
{
	private UserProfile m_profile;

	private Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextSource m_source;

	private SPSite m_site;

	private SPWeb m_web;

	private bool m_usingSPContext;

	internal SPSite Site
	{
		get
		{
			ThrowIfRemoteOrUninitialized();
			return m_site;
		}
	}

	internal SPWeb Web
	{
		get
		{
			ThrowIfRemoteOrUninitialized();
			return m_web;
		}
	}

	protected SPS2SAppExecutionContext(bool appOnly = false)
		: this(SPServiceContext.Current, null, appOnly)
	{
	}

	protected SPS2SAppExecutionContext(SPServiceContext serviceContext, SPUserToken userToken, bool appOnly = false)
		: base(serviceContext, userToken, appOnly)
	{
	}

	public SPS2SAppExecutionContext(bool state, bool appOnly = false)
		: this(state, SPServiceContext.Current, null, appOnly)
	{
	}

	public SPS2SAppExecutionContext(bool state, SPServiceContext serviceContext, SPUserToken userToken, bool appOnly = false)
		: base(serviceContext, userToken, appOnly)
	{
		m_isLocal = state;
		m_initialized = true;
	}

	public SPS2SAppExecutionContext(Uri url, bool appOnly = false)
		: this(url, SPServiceContext.Current, null, appOnly)
	{
	}

	public SPS2SAppExecutionContext(Uri url, SPServiceContext serviceContext, SPUserToken userToken, bool appOnly = false)
		: base(serviceContext, userToken, appOnly)
	{
		m_url = url;
		m_source = Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextSource.Url;
	}

	public SPS2SAppExecutionContext(UserProfile profile, SPWeb web = null, bool appOnly = false)
		: this(profile, web, SPServiceContext.Current, null, appOnly)
	{
	}

	public SPS2SAppExecutionContext(UserProfile profile, SPWeb web, SPServiceContext serviceContext, SPUserToken userToken, bool appOnly = false)
		: base(serviceContext, userToken, appOnly)
	{
		m_profile = profile;
		m_source = Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextSource.Profile;
		if (web != null)
		{
			m_web = web;
			m_site = web.Site;
		}
	}

	public override void EnsureInitialized()
	{
		if (m_initialized)
		{
			return;
		}
		using (new SPMonitoredScope("SPS2SAppExecutionContext.EnsureInitialized"))
		{
			m_initialized = true;
			switch (m_source)
			{
			case Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextSource.Url:
				m_isLocal = InitializeForSite();
				break;
			case Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextSource.Profile:
				m_isLocal = InitializeForProfile();
				break;
			}
			OnAfterInitialized();
			ULS.SendTraceTag(1578593u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPS2SAppExecutionContext: Target is " + base.DisplayValue);
		}
	}

	private bool InitializeForSite()
	{
		ULS.SendTraceTag(1578594u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPS2SAppExecutionContext: Determining location based on site URL: " + m_url.ToString());
		bool flag = Microsoft.Office.Server.UserProfiles.SPS2SAppUtility.TryOpenWeb(m_url, out m_site, out m_web, out m_usingSPContext);
		if (m_serviceContext == null)
		{
			if (flag)
			{
				m_serviceContext = SPServiceContext.GetContext(m_site);
			}
			else
			{
				m_serviceContext = SPServiceContext.Current;
			}
		}
		return flag;
	}

	private bool InitializeForProfile()
	{
		ULS.SendTraceTag(1578595u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPS2SAppExecutionContext: Determining location based on: " + m_profile.AccountName);
		m_url = Microsoft.Office.Server.UserProfiles.SPS2SAppUtility.GetPersonalUrl(ref m_profile);
		if (m_profile.IsPersonalSiteRemote)
		{
			ULS.SendTraceTag(1958546u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPS2SAppExecutionContext: InitializeForProfile - User '{0}' is remote, personal site is at: '{1}'", m_profile.AccountName, m_url);
			return false;
		}
		return InitializeForSite();
	}

	public override void Dispose()
	{
		base.Dispose();
		if (!m_usingSPContext)
		{
			if (m_site != null)
			{
				m_site.Dispose();
			}
			if (m_web != null)
			{
				m_web.Dispose();
			}
		}
	}
}
