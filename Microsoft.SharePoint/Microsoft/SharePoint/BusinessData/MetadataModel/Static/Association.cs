using System;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class Association : MethodInstance, IAssociation, IMethodInstance, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct, IAssociationInternal
{
	internal const string AssociationGroupFieldName = "associationGroup";

	private object syncRoot1 = new object();

	private NamespacedEntityDictionaryDictionary sourceEntities;

	private uint sourceEntityRelationshipCacheInvalidationStamp;

	private uint sourceEntityObjectCacheInvalidationStamp;

	private Entity destinationEntity;

	private uint destinationEntityRelationshipCacheInvalidationStamp;

	private uint destinationEntityObjectCacheInvalidationStamp;

	private AssociationTypeEnum? associationType;

	private IEntityReference destinationReference;

	private IEntityReferenceCollection sourceReferences;

	private uint sourceReferencesRelationshipCacheInvalidationStamp;

	private uint destinationReferenceRelationshipCacheInvalidationStamp;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private AssociationGroup associationGroup;

	private uint associationGroupObjectCacheInvalidationStamp;

	public IAssociationGroup AssociationGroup
	{
		get
		{
			if (associationGroup == null)
			{
				return null;
			}
			IAssociationGroupMaterializer associationGroupMaterializer = base.MaterializerFactory.CreateAssociationGroupMaterializer();
			if (associationGroupObjectCacheInvalidationStamp != associationGroupMaterializer.ObjectCacheInvalidationStamp)
			{
				lock (syncRoot1)
				{
					if (associationGroupObjectCacheInvalidationStamp != associationGroupMaterializer.ObjectCacheInvalidationStamp)
					{
						associationGroup = (AssociationGroup)associationGroupMaterializer.GetById(Convert.ToUInt32(associationGroup.Id, CultureInfo.InvariantCulture));
						associationGroupObjectCacheInvalidationStamp = associationGroupMaterializer.ObjectCacheInvalidationStamp;
					}
				}
			}
			return associationGroup;
		}
	}

	public bool IsBound
	{
		get
		{
			if (GetDestinationInternal(throwIfNotFound: false) != 0)
			{
				return SourceReferences.Count == GetSources().EntityCount;
			}
			return false;
		}
	}

	AssociationTypeEnum IAssociationInternal.AssociationType
	{
		get
		{
			if (!associationType.HasValue)
			{
				if (base.MethodInstanceType == MethodInstanceType.AssociationNavigator)
				{
					if (GetReturnTypeDescriptor().IsCollection)
					{
						associationType = AssociationTypeEnum.ToMany;
					}
					else
					{
						bool? flag = null;
						foreach (IParameter parameter in GetMethod().GetParameters())
						{
							if (parameter.Direction != DirectionType.Out && parameter.Direction != DirectionType.Return)
							{
								ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(parameter.GetRootTypeDescriptor());
								if (typeDescriptorsWithIdentifiers.Count != 0)
								{
									ITypeDescriptor typeDescriptor = typeDescriptorsWithIdentifiers[0];
									flag = !typeDescriptor.IsAssociationSet;
									break;
								}
							}
						}
						if (flag.Value)
						{
							associationType = AssociationTypeEnum.ToOneByDestination;
						}
						else
						{
							associationType = AssociationTypeEnum.ToOneBySource;
						}
					}
				}
				else if (base.MethodInstanceType == MethodInstanceType.BulkAssociationNavigator)
				{
					if (AssociationGroup == null)
					{
						throw new MetadataObjectNotFoundException("Bulk navigator has to be in an association Group!");
					}
					INamedAssociationDictionary namedAssociationDictionary = ((!AssociationGroup.IsReverse(this)) ? AssociationGroup.GetNavigators() : AssociationGroup.GetReverseNavigators());
					if (namedAssociationDictionary.Count == 0)
					{
						throw new MetadataObjectNotFoundException("Bulknavigator must always exist with a navigator");
					}
					IAssociationInternal associationInternal = namedAssociationDictionary[0].Value as IAssociationInternal;
					associationType = associationInternal.AssociationType;
				}
				else
				{
					associationType = AssociationTypeEnum.ViewLess;
				}
			}
			return associationType.Value;
		}
	}

	public IEntityReference DestinationReference
	{
		get
		{
			IEntityMaterializer entityMaterializer = base.MaterializerFactory.CreateEntityMaterializer();
			if (destinationReference == null || destinationReferenceRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
			{
				lock (syncRoot1)
				{
					if (destinationReference == null || destinationReferenceRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
					{
						destinationReference = entityMaterializer.GetDestinationReferenceForAssociation((uint)base.Id);
						destinationReferenceRelationshipCacheInvalidationStamp = entityMaterializer.RelationshipCacheInvalidationStamp;
					}
				}
			}
			return destinationReference;
		}
	}

	public IEntityReferenceCollection SourceReferences
	{
		get
		{
			IEntityMaterializer entityMaterializer = base.MaterializerFactory.CreateEntityMaterializer();
			if (sourceReferences == null || sourceReferencesRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
			{
				lock (syncRoot1)
				{
					if (sourceReferences == null || sourceReferencesRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
					{
						sourceReferences = entityMaterializer.GetSourceReferencesForAssociation((uint)base.Id);
						sourceReferencesRelationshipCacheInvalidationStamp = entityMaterializer.RelationshipCacheInvalidationStamp;
					}
				}
			}
			return sourceReferences;
		}
	}

	internal Association(DatabaseBackedMetadataCatalog metadataCatalog)
		: base(metadataCatalog)
	{
		Initialize();
	}

	internal new static Association GetById(uint metadataObjectId, MaterializerFactory materializerFactory)
	{
		return (Association)materializerFactory.CreateAssociationMaterializer().GetById(metadataObjectId);
	}

	public IEntity GetDestination()
	{
		GetDestinationInternal(throwIfNotFound: true);
		return destinationEntity;
	}

	private uint GetDestinationInternal(bool throwIfNotFound)
	{
		uint num = (uint)((destinationEntity != null) ? destinationEntity.Id : 0u);
		IEntityMaterializer entityMaterializer = base.MaterializerFactory.CreateEntityMaterializer();
		if (destinationEntity == null || destinationEntityRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (destinationEntity == null || destinationEntityRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
				{
					num = entityMaterializer.GetDestinationEntityIdForAssociation((uint)base.Id);
					destinationEntityRelationshipCacheInvalidationStamp = entityMaterializer.RelationshipCacheInvalidationStamp;
					destinationEntity = null;
				}
			}
		}
		if (destinationEntity == null || destinationEntityObjectCacheInvalidationStamp != entityMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (destinationEntity == null || destinationEntityObjectCacheInvalidationStamp != entityMaterializer.ObjectCacheInvalidationStamp)
				{
					if (num == 0)
					{
						num = entityMaterializer.GetDestinationEntityIdForAssociation((uint)base.Id);
					}
					if (num != 0 || throwIfNotFound)
					{
						destinationEntity = (Entity)entityMaterializer.GetById(num);
					}
					destinationEntityObjectCacheInvalidationStamp = entityMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return num;
	}

	public INamespacedEntityDictionaryDictionary GetSources()
	{
		uint[] array = null;
		IEntityMaterializer entityMaterializer = base.MaterializerFactory.CreateEntityMaterializer();
		if (sourceEntities == null || sourceEntityRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (sourceEntities == null || sourceEntityRelationshipCacheInvalidationStamp != entityMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = entityMaterializer.GetSourceEntityIdsForAssociation((uint)base.Id);
					sourceEntityRelationshipCacheInvalidationStamp = entityMaterializer.RelationshipCacheInvalidationStamp;
					sourceEntities = null;
				}
			}
		}
		if (sourceEntities == null || sourceEntityObjectCacheInvalidationStamp != entityMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (sourceEntities == null || sourceEntityObjectCacheInvalidationStamp != entityMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = entityMaterializer.GetSourceEntityIdsForAssociation((uint)base.Id);
					}
					sourceEntities = entityMaterializer.GetNamedEntityDictionary(array);
					sourceEntityObjectCacheInvalidationStamp = entityMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return sourceEntities;
	}

	protected new void Initialize()
	{
		destinationEntity = null;
		destinationEntityRelationshipCacheInvalidationStamp = uint.MaxValue;
		destinationEntityObjectCacheInvalidationStamp = uint.MaxValue;
		sourceEntities = null;
		sourceEntityRelationshipCacheInvalidationStamp = uint.MaxValue;
		sourceEntityObjectCacheInvalidationStamp = uint.MaxValue;
	}
}
