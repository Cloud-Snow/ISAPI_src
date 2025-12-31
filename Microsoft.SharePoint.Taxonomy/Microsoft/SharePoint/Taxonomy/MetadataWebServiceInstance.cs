using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Guid("82ADDB4B-73AC-4e96-8657-0DBA3F7D0400")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class MetadataWebServiceInstance : SPIisWebServiceInstance
{
	public override string TypeName => Resources.GetString("ServiceName");

	public MetadataWebServiceInstance()
	{
	}

	internal MetadataWebServiceInstance(SPServer server, MetadataWebService service)
		: base(server, service)
	{
	}

	internal MetadataWebServiceInstance(string name, SPServer server, MetadataWebService service)
		: base(server, service)
	{
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole && SPServerRole.Application != serverRole)
		{
			return SPServerRole.WebFrontEnd == serverRole;
		}
		return true;
	}
}
