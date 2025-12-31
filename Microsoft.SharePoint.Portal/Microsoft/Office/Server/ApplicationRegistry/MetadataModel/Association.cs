using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents a relationship between two or more related entities within a line-of-business (LOB) system.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Association : MethodInstance
{
	/// <summary>A constant that represents a destination entity.</summary>
	public static readonly byte EntityRoleDestination = 1;

	/// <summary>A constant that represents a source entity.</summary>
	public static readonly byte EntityRoleSource = 0;

	private static IEntityMaterializer entityMaterializer = MaterializerFactory.CreateEntityMaterializer();

	private static IAssociationMaterializer associationMaterializer = MaterializerFactory.CreateAssociationMaterializer();

	private object syncRoot1 = new object();

	private uint[] sourceEntityIds;

	private uint sourceEntityCacheInvalidationStamp;

	private uint destinationEntityId;

	private uint destinationEntityCacheInvalidationStamp;

	internal Association()
	{
		Initialize();
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Association" /> object given its ID.</summary>
	/// <returns>An Association object.</returns>
	/// <param name="metadataObjectId">The ID of the Association object.</param>
	public new static Association GetById(uint metadataObjectId)
	{
		return (Association)associationMaterializer.GetById(metadataObjectId);
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Association" /> object given its name.</summary>
	/// <returns>An Association object.</returns>
	/// <param name="associationName">The name of the association.</param>
	/// <param name="lobSystem">The LobSystem object.</param>
	public static Association GetByName(string associationName, LobSystem lobSystem)
	{
		if (string.IsNullOrEmpty(associationName))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_Association_cs0), "associationName");
		}
		if (lobSystem == null)
		{
			throw new ArgumentNullException("lobSystem");
		}
		uint associationIdByNameAndLobSystem = associationMaterializer.GetAssociationIdByNameAndLobSystem(associationName, lobSystem.Id);
		return (Association)associationMaterializer.GetById(associationIdByNameAndLobSystem);
	}

	/// <summary>Gets the destination entity in an association.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Entity" /> object.</returns>
	public Entity GetDestination()
	{
		if (destinationEntityId == 0 || destinationEntityCacheInvalidationStamp != entityMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (destinationEntityId == 0 || destinationEntityCacheInvalidationStamp != entityMaterializer.CacheInvalidationStamp)
				{
					destinationEntityId = entityMaterializer.GetDestinationEntityIdForAssociation(base.Id);
					destinationEntityCacheInvalidationStamp = entityMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return (Entity)entityMaterializer.GetById(destinationEntityId);
	}

	/// <summary>Gets the source entities in an association.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.EntityCollection" /> object.</returns>
	public NamedEntityDictionary GetSources()
	{
		if (sourceEntityIds == null || sourceEntityCacheInvalidationStamp != entityMaterializer.CacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (sourceEntityIds == null || sourceEntityCacheInvalidationStamp != entityMaterializer.CacheInvalidationStamp)
				{
					sourceEntityIds = entityMaterializer.GetSourceEntityIdsForAssociation(base.Id);
					sourceEntityCacheInvalidationStamp = entityMaterializer.CacheInvalidationStamp;
				}
			}
		}
		return entityMaterializer.GetNamedEntityDictionary(sourceEntityIds);
	}

	/// <summary>Initializes an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Association" /> object.</summary>
	protected new void Initialize()
	{
		destinationEntityId = 0u;
		destinationEntityCacheInvalidationStamp = uint.MaxValue;
		sourceEntityIds = null;
		sourceEntityCacheInvalidationStamp = uint.MaxValue;
	}
}
