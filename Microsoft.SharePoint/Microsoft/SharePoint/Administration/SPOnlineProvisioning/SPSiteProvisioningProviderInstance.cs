using System;
using System.Reflection;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

internal sealed class SPSiteProvisioningProviderInstance : IDisposable
{
	public const string siteProvisionProviderTypeStr = "Microsoft.SharePointGrid.SiteProvisioningProvider, Microsoft.SharePointGrid.SiteProvisioningProvider, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	private static Type m_SiteProvisioningProviderType;

	private static SPSiteProvisioningProvider m_SiteProvisioningProviderInstance;

	internal static SPSiteProvisioningProvider SiteProvisioningProvider
	{
		get
		{
			if (m_SiteProvisioningProviderInstance == null)
			{
				InitializeSiteProvisioningProvider();
			}
			return m_SiteProvisioningProviderInstance;
		}
	}

	internal static void ConfigureGridSiteProvisioningProvider()
	{
		if (!(m_SiteProvisioningProviderType == null))
		{
			return;
		}
		try
		{
			Type type = Type.GetType("Microsoft.SharePointGrid.SiteProvisioningProvider, Microsoft.SharePointGrid.SiteProvisioningProvider, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c");
			if (type != null)
			{
				m_SiteProvisioningProviderType = type;
				ULS.SendTraceTag(6154183u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SPSiteProvisioningProviderInstance: Set SiteProvisioningProvider with provider type: [{0}]", "Microsoft.SharePointGrid.SiteProvisioningProvider, Microsoft.SharePointGrid.SiteProvisioningProvider, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6154184u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "SPSiteProvisioningProviderInstance: Set SiteProvisioningProvider failed with the following exception thrown: [{0}]", ex.ToString());
			throw;
		}
	}

	private static void InitializeSiteProvisioningProvider()
	{
		if (null != m_SiteProvisioningProviderType)
		{
			ULS.SendTraceTag(6154185u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SPSiteProvisioningProviderInstance: InitializeSiteProvisioningProvider");
			ConstructorInfo constructor = m_SiteProvisioningProviderType.GetConstructor(new Type[0]);
			ULS.SendTraceTag(6154186u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SPSiteProvisioningProviderInstance: InitializeSiteProvisioningProvider - constructor - [{0}]", (constructor != null) ? "Ok" : "NULL !!!");
			if (constructor == null)
			{
				throw new MissingMethodException(SPResource.GetString("DefaultConstructorRequired", m_SiteProvisioningProviderType.FullName));
			}
			m_SiteProvisioningProviderInstance = (SPSiteProvisioningProvider)constructor.Invoke(new object[0]);
			ULS.SendTraceTag(6154187u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SPSiteProvisioningProviderInstance: InitializeSiteProvisioningProvider - Instance [{0}]", (m_SiteProvisioningProviderInstance != null) ? "Ok" : "NULL !!!");
		}
		else
		{
			ULS.SendTraceTag(6154188u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "SPSiteProvisioningProviderInstance: InitializeSiteProvisioningProvider (null == m_SiteProvisioningProviderType) !!!");
			m_SiteProvisioningProviderInstance = null;
		}
	}

	public void Dispose()
	{
		if (m_SiteProvisioningProviderInstance != null)
		{
			m_SiteProvisioningProviderInstance.Dispose();
			m_SiteProvisioningProviderInstance = null;
		}
	}
}
