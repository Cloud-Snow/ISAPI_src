using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles.Synchronization;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Defines a connection to a Microsoft SharePoint Server 2010 data source.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MossConnection : Connection
{
	internal override string DisplayNamePrefix => "MOSS-";

	internal MossConnection(ConnectionManager ds, MAConfiguration maConfiguration)
		: base(ds, ConnectionType.Moss, maConfiguration)
	{
	}

	internal override void UpdateInternal()
	{
		throw new NotImplementedException();
	}
}
