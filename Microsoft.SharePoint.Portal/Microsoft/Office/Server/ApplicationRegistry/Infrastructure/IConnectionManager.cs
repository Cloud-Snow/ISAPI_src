using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IConnectionManager
{
	/// <param name="properties"></param>
	void Initialize(NamedPropertyDictionary properties);

	object GetConnection();

	/// <param name="connection"></param>
	void CloseConnection(object connection);

	void FlushConnections();
}
