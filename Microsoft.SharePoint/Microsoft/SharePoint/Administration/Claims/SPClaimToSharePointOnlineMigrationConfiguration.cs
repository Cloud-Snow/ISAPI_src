using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration.Claims;

public sealed class SPClaimToSharePointOnlineMigrationConfiguration : SPFormsClaimMigrationConfiguration
{
	private Guid m_TenantId;

	public Guid TenantId => m_TenantId;

	public SPClaimToSharePointOnlineMigrationConfiguration(Guid tenantId, Dictionary<Guid, Guid> farmIdMappings, HashSet<string> sourceEntitiesToSkip, Dictionary<string, SPMigrationMappingData> entityMappingData)
		: base("membership", "rolemanager", farmIdMappings, sourceEntitiesToSkip, entityMappingData)
	{
		if (Guid.Empty == tenantId)
		{
			throw new ArgumentException(null, "tenantId");
		}
		m_TenantId = tenantId;
	}
}
