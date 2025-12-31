using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Administration;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Guid("1C65FF1A-2A7C-45B4-A79B-69D0197715AB")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PortalServiceInstance : SPServiceInstance
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string TypeName => StringResourceManager.GetString(LocStringId.PortalServiceInstanceTypeName);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override SPActionLink ManageLink => new SPActionLink(SPActionLinkType.None);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override SPActionLink ProvisionLink => new SPActionLink(SPActionLinkType.Hidden);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override SPActionLink UnprovisionLink => new SPActionLink(SPActionLinkType.Hidden);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="server"></param>
	/// <param name="service"></param>
	public PortalServiceInstance(SPServer server, PortalService service)
		: base(string.Empty, server, service)
	{
		base.Status = SPObjectStatus.Online;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="server"></param>
	/// <param name="service"></param>
	public PortalServiceInstance(string name, SPServer server, PortalService service)
		: base(name, server, service)
	{
		base.Status = SPObjectStatus.Online;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public PortalServiceInstance()
	{
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole && SPServerRole.Application != serverRole && SPServerRole.WebFrontEnd != serverRole && SPServerRole.DistributedCache != serverRole && SPServerRole.Search != serverRole)
		{
			return SPServerRole.Custom == serverRole;
		}
		return true;
	}
}
