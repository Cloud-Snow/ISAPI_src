using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Upgrade;

/// <summary>Abstract class that represents the upgrade sequence for an SPIisSite object. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPIisWebSiteSequence : SPActionSequence, IBuildVersioned
{
	private SPWebApplication m_webApp;

	/// <summary>Gets the Internet Information Server (IIS) Web site object of the upgrade sequence. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPIisWebSite" /> object that represents the IIS Web site. </returns>
	public SPIisWebSite IisWebSite => (SPIisWebSite)base.UpgradableObject;

	/// <summary>Gets the Windows SharePoint Services Web application that is served by the Internet Information Services (IIS) Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that represents the Web application.</returns>
	public SPWebApplication WebApplication
	{
		get
		{
			if (m_webApp == null)
			{
				m_webApp = IisWebSite.UpgradeContext[typeof(SPWebApplication)] as SPWebApplication;
			}
			return m_webApp;
		}
	}

	/// <summary>Gets the target binary build version.</summary>
	/// <returns>A System.Version object that represents the build version.</returns>
	public virtual Version TargetBuildVersion => SPUtility.CurrentBuildVersion;

	/// <summary>Gets the Windows SharePoint Services build version of the <see cref="T:Microsoft.SharePoint.Administration.SPIisWebSite" /> object.</summary>
	/// <returns>A System.Version object that represents the build version.</returns>
	public virtual Version BuildVersion
	{
		get
		{
			return SPProvisioningAssistant.GetBuildVersionOnIisWebSite(IisWebSite.InstanceId);
		}
		set
		{
		}
	}

	/// <summary>Gets the earliest build number that upgrade will support on this sequence. </summary>
	/// <returns>A System.Version object that represents the build number.</returns>
	public virtual Version MinSupportedBuildVersion => SPConstant.MinSupportedBuildVersion;

	internal override bool LocalOnly => true;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Upgrade.SPIisWebSiteSequence" /> class.</summary>
	protected SPIisWebSiteSequence()
	{
	}
}
