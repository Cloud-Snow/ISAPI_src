using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class EntityBuilder : DataClassBuilder
{
	private static Type entityType = typeof(Entity);

	private static FieldInfo estimatedInstanceCountField = entityType.GetField("estimatedInstanceCount", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo defaultOperationModeField = entityType.GetField("defaultOperationMode", BindingFlags.Instance | BindingFlags.NonPublic);

	internal EntityBuilder()
	{
	}

	[ReflectionPermission(SecurityAction.Assert, Flags = ReflectionPermissionFlag.MemberAccess)]
	internal override void MaterializeInto(MetadataObject s, MetadataObjectStruct mds)
	{
		EntityStruct entityStruct = mds as EntityStruct;
		base.MaterializeInto(s, (MetadataObjectStruct)entityStruct);
		if (entityStruct.EstimatedInstanceCount < 0)
		{
			throw new InvalidMetadataObjectException(s, "EstimatedInstanceCount", ExceptionHelper.Instance);
		}
		estimatedInstanceCountField.SetValue(s, entityStruct.EstimatedInstanceCount);
		if (entityStruct.CacheUsage == CacheUsage.Default)
		{
			entityStruct.CacheUsage = CacheUsage.Online;
		}
		defaultOperationModeField.SetValue(s, new OperationMode(entityStruct.CacheUsage));
		ULS.SendTraceTag(962998888u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Materialized Entity fields");
	}
}
