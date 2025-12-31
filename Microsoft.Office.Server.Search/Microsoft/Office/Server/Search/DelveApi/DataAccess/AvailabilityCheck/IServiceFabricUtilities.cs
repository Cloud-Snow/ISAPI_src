using System;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;

internal interface IServiceFabricUtilities
{
	Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceEnvironment CurrentEnvironment { get; }

	Guid CurrentTenantId { get; }

	string UserPrincipalName { get; }

	string AuthenticationRealm { get; }

	string GetAadGraphEndpoint();
}
