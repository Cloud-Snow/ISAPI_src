using System;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class UnboundEntityReference : MarshalByRefObject, IEntityReference
{
	private string name;

	private string @namespace;

	public string Namespace => @namespace;

	public string Name => name;

	public UnboundEntityReference(string @namespace, string name)
	{
		if (@namespace == null)
		{
			throw new ArgumentNullException("namespace");
		}
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		this.name = name;
		this.@namespace = @namespace;
	}

	internal UnboundEntityReference(IEntity entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		name = entity.Name;
		@namespace = entity.Namespace;
	}

	public IEntity Bind(IMetadataCatalog metadataCatalog)
	{
		return metadataCatalog.GetEntity(@namespace, name);
	}

	public bool TryBind(IMetadataCatalog metadataCatalog, out IEntity entity)
	{
		INamedEntityDictionary entities = metadataCatalog.GetEntities(@namespace, name.Replace("\\", "\\\\").Replace("*", "\\*"));
		if (entities.Count == 1)
		{
			entity = entities[0].Value;
			return true;
		}
		entity = null;
		return false;
	}
}
