using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SiteNavigationSettingsWriter : SiteNavigationSettings
{
	private SPSite site;

	/// <summary>true if navigation is enabled; otherwise, false.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public new bool NavigationEnabled
	{
		get
		{
			return base.NavigationEnabled;
		}
		set
		{
			if (NavigationEnabled != value)
			{
				CommonUtilities.SetBooleanProperty(site.RootWeb.AllProperties, "EnableNavigation", value);
			}
		}
	}

	/// <summary>true if security trimming is enabled; otherwise, false.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public new bool SecurityTrimmingEnabled
	{
		get
		{
			return base.SecurityTrimmingEnabled;
		}
		set
		{
			if (SecurityTrimmingEnabled != value)
			{
				CommonUtilities.SetBooleanProperty(site.RootWeb.AllProperties, "EnableSecurityTrimming", value);
			}
		}
	}

	/// <summary>true if audience targeting is enabled; otherwise, false.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public new bool AudienceTargetingEnabled
	{
		get
		{
			return base.AudienceTargetingEnabled;
		}
		set
		{
			if (AudienceTargetingEnabled != value)
			{
				CommonUtilities.SetBooleanProperty(site.RootWeb.AllProperties, "EnableAudienceTargeting", value);
			}
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.Navigation.SiteNavigationSettingsWriter" /> object for the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	/// <param name="site">The target <see cref="T:Microsoft.SharePoint.SPSite" /> object.</param>
	public SiteNavigationSettingsWriter(SPSite site)
		: base(site)
	{
		this.site = site;
	}

	public void Update()
	{
		site.RootWeb.Update();
	}
}
