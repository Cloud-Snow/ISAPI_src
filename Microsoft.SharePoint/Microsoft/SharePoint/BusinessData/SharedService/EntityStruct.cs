using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SharedService;

[DataContract(Name = "EntityStruct", Namespace = "Microsoft.SharePoint.BusinessData")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class EntityStruct : DataClassStruct
{
	[DataMember]
	private uint estimatedInstanceCount;

	[DataMember]
	private CacheUsage cacheUsage;

	[DataMember]
	private string description;

	public uint EstimatedInstanceCount
	{
		get
		{
			return estimatedInstanceCount;
		}
		set
		{
			estimatedInstanceCount = value;
		}
	}

	public CacheUsage CacheUsage
	{
		get
		{
			return cacheUsage;
		}
		set
		{
			cacheUsage = value;
		}
	}

	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	internal override MetadataObjectAccessor Accessor => EntityAccessor.Value;

	internal EntityStruct()
	{
	}

	public EntityStruct(Entity entity)
		: base(entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		EstimatedInstanceCount = entity.EstimatedInstanceCount;
		CacheUsage = entity.CacheUsage;
		Description = entity.Description;
	}

	public EntityStruct(uint id, string name, bool isCached, int objectVersion, Guid partitionId, string nameSpace, uint estimatedInstanceCount, CacheUsage cacheUsage, string description, Version version, bool active, uint lobSystemId, uint modelId)
		: base(id, name, isCached, objectVersion, partitionId, nameSpace, version, active, lobSystemId, modelId)
	{
		EstimatedInstanceCount = estimatedInstanceCount;
		CacheUsage = cacheUsage;
		Description = description;
	}
}
