using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class UnboundIdentifierReference : MarshalByRefObject, IIdentifierReference
{
	private string identifierName;

	private UnboundEntityReference identifierEntityReference;

	private IEntity entity;

	public IEntityReference Entity
	{
		get
		{
			if (entity == null)
			{
				return identifierEntityReference;
			}
			return new UnboundEntityReference(entity);
		}
	}

	public string Name => identifierName;

	public UnboundIdentifierReference(string identifierName, IEntity entity)
	{
		if (identifierName == null)
		{
			throw new ArgumentNullException("identifierName");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		this.identifierName = identifierName;
		this.entity = entity;
	}

	public UnboundIdentifierReference(string identifierName, UnboundEntityReference identifierEntityReference)
	{
		if (identifierName == null)
		{
			throw new ArgumentNullException("identifierName");
		}
		if (identifierEntityReference == null)
		{
			throw new ArgumentNullException("identifierEntityReference");
		}
		this.identifierName = identifierName;
		this.identifierEntityReference = identifierEntityReference;
	}

	public IIdentifier Bind(IMetadataCatalog metadataCatalog)
	{
		IEntity entity = this.entity ?? identifierEntityReference.Bind(metadataCatalog);
		foreach (IIdentifier identifier in entity.GetIdentifiers())
		{
			if (identifier.Name.Equals(identifierName))
			{
				return identifier;
			}
		}
		throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UnboundReference_IdentifierBind"), new object[3] { identifierName, entity.Name, entity.Namespace }), typeof(IIdentifier), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_ByNameAndNamespace"), new object[2] { entity.Name, entity.Namespace }), ExceptionHelper.Instance);
	}

	public bool TryBind(IMetadataCatalog metadataCatalog, out IIdentifier identifier)
	{
		if (entity == null && !identifierEntityReference.TryBind(metadataCatalog, out entity))
		{
			identifier = null;
			return false;
		}
		identifier = Bind(metadataCatalog);
		return true;
	}
}
