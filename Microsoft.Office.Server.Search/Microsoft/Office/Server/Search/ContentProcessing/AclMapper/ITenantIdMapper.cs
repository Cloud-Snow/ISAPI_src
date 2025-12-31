using System;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

public interface ITenantIdMapper
{
	string Convert(Guid tenantId);
}
