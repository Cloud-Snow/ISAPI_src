using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class AssociationGroup : MetadataObject, IAssociationGroup, IMetadataObject, IMetadataStruct
{
	internal const string EntityFieldName = "entity";

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Entity entity;

	private uint entityObjectCacheInvalidationStamp;

	private IList<IAssociation> associationReferences;

	private bool[] associationReverseBits;

	private uint associationRelationshipCacheInvalidationStamp;

	private uint associationObjectCacheInvalidationStamp;

	private HybridDictionary bulkAssociatedIdEnumerators;

	private INamespacedEntityDictionaryDictionary sources;

	private IEntityReferenceCollection sourceReferences;

	public bool IsBound
	{
		get
		{
			EnsureAssociationReferences();
			return SourceReferences.Count == GetSources().EntityCount;
		}
	}

	public IEntityReference DestinationReference => entity;

	public IEntityReferenceCollection SourceReferences
	{
		get
		{
			EnsureAssociationReferences();
			return sourceReferences;
		}
	}

	internal AssociationGroup(DatabaseBackedMetadataCatalog metadataCatalog)
		: base(metadataCatalog)
	{
		Initialize();
	}

	internal static AssociationGroup GetById(uint metadataObjectId, MaterializerFactory materializerFactory)
	{
		return (AssociationGroup)materializerFactory.CreateAssociationGroupMaterializer().GetById(metadataObjectId);
	}

	internal void EnsureAssociationReferences()
	{
		uint[] array = null;
		IAssociationMaterializer associationMaterializer = base.MaterializerFactory.CreateAssociationMaterializer();
		bool[] reverseBits = null;
		if (associationReferences == null || associationRelationshipCacheInvalidationStamp != associationMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (associationReferences == null || associationRelationshipCacheInvalidationStamp != associationMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = associationMaterializer.GetAssociationIdsForAssociationGroupId((uint)base.Id, out reverseBits);
					associationRelationshipCacheInvalidationStamp = associationMaterializer.RelationshipCacheInvalidationStamp;
					associationReferences = null;
				}
			}
		}
		if (associationReferences == null || associationObjectCacheInvalidationStamp != associationMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (associationReferences == null || associationObjectCacheInvalidationStamp != associationMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = associationMaterializer.GetAssociationIdsForAssociationGroupId((uint)base.Id, out reverseBits);
					}
					associationReferences = associationMaterializer.GetAssociationsList(array);
					associationReverseBits = reverseBits;
					associationObjectCacheInvalidationStamp = associationMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		if (sources == null && associationReferences.Count > 0 && associationReverseBits.Length > 0)
		{
			if (associationReverseBits[0])
			{
				IEntityReference destinationReference = associationReferences[0].DestinationReference;
				sourceReferences = new EntityReferenceCollection { destinationReference };
				IEntity destination = associationReferences[0].GetDestination();
				NamespacedEntityDictionaryDictionary namespacedEntityDictionaryDictionary = new NamespacedEntityDictionaryDictionary();
				NamedEntityDictionary namedEntityDictionary = new NamedEntityDictionary();
				namespacedEntityDictionaryDictionary.Set(destination.Namespace, namedEntityDictionary);
				namedEntityDictionary.Set(destination.Name, destination);
				sources = namespacedEntityDictionaryDictionary;
			}
			else
			{
				sourceReferences = associationReferences[0].SourceReferences;
			}
		}
	}

	internal IEntity GetEntity()
	{
		IEntityMaterializer entityMaterializer = base.MaterializerFactory.CreateEntityMaterializer();
		if (entityObjectCacheInvalidationStamp != entityMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (entityObjectCacheInvalidationStamp != entityMaterializer.ObjectCacheInvalidationStamp)
				{
					entity = (Entity)entityMaterializer.GetById(Convert.ToUInt32(entity.Id, CultureInfo.InvariantCulture));
					entityObjectCacheInvalidationStamp = entityMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return entity;
	}

	protected new void Initialize()
	{
		entity = null;
	}

	public IEntity GetDestination()
	{
		return GetEntity();
	}

	public INamespacedEntityDictionaryDictionary GetSources()
	{
		EnsureAssociationReferences();
		return sources;
	}

	public INamedAssociationDictionary GetNavigators()
	{
		return GetAssociations(MethodInstanceType.AssociationNavigator, reverse: false);
	}

	public INamedAssociationDictionary GetReverseNavigators()
	{
		return GetAssociations(MethodInstanceType.AssociationNavigator, reverse: true);
	}

	public IAssociation GetAssociator()
	{
		return TryGetFirstAssociation(MethodInstanceType.Associator, reverse: false);
	}

	public IAssociation GetDisassociator()
	{
		return TryGetFirstAssociation(MethodInstanceType.Disassociator, reverse: false);
	}

	public INamedAssociationDictionary GetBulkNavigators()
	{
		return GetAssociations(MethodInstanceType.BulkAssociationNavigator, reverse: false);
	}

	public INamedAssociationDictionary GetReverseBulkNavigators()
	{
		return GetAssociations(MethodInstanceType.BulkAssociationNavigator, reverse: true);
	}

	public IAssociation GetBulkAssociatedIdEnumerator(IEntity source)
	{
		if (source == null)
		{
			throw new ArgumentNullException("source");
		}
		if (bulkAssociatedIdEnumerators == null)
		{
			CreateBulkAssociatedIdEnumeratorDictionary();
		}
		if (bulkAssociatedIdEnumerators.Contains(source.Id))
		{
			return (IAssociation)bulkAssociatedIdEnumerators[source.Id];
		}
		foreach (IEntity source2 in GetSources())
		{
			if (source2.Id == source.Id)
			{
				throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_EntityDoesNotHaveAssociatedIdEnumerator"), source.Name, source.Namespace, base.Name, GetEntity().Name, GetEntity().Namespace));
			}
		}
		throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_EntityDoesNotBelongToThisGroup"), source.Name, source.Namespace, base.Name, GetEntity().Name, GetEntity().Namespace));
	}

	public IAssociation GetReverseBulkAssociatedIdEnumerator()
	{
		return TryGetFirstAssociation(MethodInstanceType.BulkAssociatedIdEnumerator, reverse: true);
	}

	public bool IsReverse(IAssociation association)
	{
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		EnsureAssociationReferences();
		for (int i = 0; i < associationReferences.Count; i++)
		{
			if (associationReferences[i].Id == association.Id)
			{
				return associationReverseBits[i];
			}
		}
		throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_AssociationDoesNotBelongToThisGroup"), association.Name, association.GetMethod().GetDataClass().Name, association.GetMethod().GetDataClass().Namespace, base.Name, GetEntity().Name, GetEntity().Namespace));
	}

	private INamedAssociationDictionary GetAssociations(MethodInstanceType type, bool reverse)
	{
		EnsureAssociationReferences();
		NamedAssociationDictionary namedAssociationDictionary = new NamedAssociationDictionary();
		for (int i = 0; i < associationReferences.Count; i++)
		{
			IAssociation association = associationReferences[i];
			if (association.MethodInstanceType == type && associationReverseBits[i] == reverse)
			{
				namedAssociationDictionary.Set(association.Name, association);
			}
		}
		return namedAssociationDictionary;
	}

	private IAssociation TryGetFirstAssociation(MethodInstanceType type, bool reverse)
	{
		EnsureAssociationReferences();
		for (int i = 0; i < associationReferences.Count; i++)
		{
			IAssociation association = associationReferences[i];
			if (association.MethodInstanceType == type && associationReverseBits[i] == reverse)
			{
				return association;
			}
		}
		return null;
	}

	private void CreateBulkAssociatedIdEnumeratorDictionary()
	{
		bulkAssociatedIdEnumerators = new HybridDictionary();
		INamedAssociationDictionary associations = GetAssociations(MethodInstanceType.BulkAssociatedIdEnumerator, reverse: false);
		if (sources.EntityCount == 1)
		{
			if (associations.Count == 1)
			{
				bulkAssociatedIdEnumerators.Add(sources[0].Value[0].Value.Id, associations[0].Value);
			}
			return;
		}
		foreach (IAssociation value in associations.Values)
		{
			foreach (IParameter parameter in value.GetMethod().GetParameters())
			{
				if (parameter.Direction == DirectionType.Out || parameter.Direction == DirectionType.Return)
				{
					continue;
				}
				ITypeDescriptor typeDescriptor = parameter.GetRootTypeDescriptor();
				if (!typeDescriptor.ContainsIdentifier)
				{
					continue;
				}
				using (IEnumerator<ITypeDescriptor> enumerator3 = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(typeDescriptor).GetEnumerator())
				{
					if (enumerator3.MoveNext())
					{
						ITypeDescriptor current3 = enumerator3.Current;
						typeDescriptor = current3;
					}
				}
				bulkAssociatedIdEnumerators.Add(typeDescriptor.GetIdentifier().GetEntity().Id, value);
				break;
			}
		}
	}
}
