using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Offlining;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class AssociationGroup : MetadataObject, IAssociationGroup, IMetadataObject, IMetadataStruct
{
	private class AssociationReference
	{
		private IAssociation association;

		private string entityName;

		private string entityNamespace;

		private string associationName;

		private bool reverse;

		public IAssociation Association => association;

		public bool Reverse => reverse;

		public AssociationReference(string entityName, string entityNamespace, string associationName, bool reverse)
		{
			this.entityName = entityName;
			this.entityNamespace = entityNamespace;
			this.associationName = associationName;
			this.reverse = reverse;
		}

		public void EnsureBinding(IMetadataCatalog catalog)
		{
			if (association != null)
			{
				return;
			}
			IEntity entity = null;
			INamedEntityDictionary entities = catalog.GetEntities(entityNamespace, entityName.Replace("\\", "\\\\").Replace("*", "\\*"));
			if (entities.Count == 1)
			{
				entity = entities[0].Value;
			}
			if (entity != null)
			{
				association = entity.GetMethodInstances()[associationName] as IAssociation;
				if (association == null)
				{
					throw new MetadataObjectNotFoundException(typeof(IAssociation), associationName, ExceptionHelper.Instance);
				}
				entityName = null;
				entityNamespace = null;
				associationName = null;
			}
		}
	}

	private IList<AssociationReference> references;

	private IMetadataCatalog catalog;

	private bool bound;

	private HybridDictionary bulkAssociatedIdEnumerators;

	private IEntityReference destination;

	private EntityReferenceCollection sources;

	private object syncRoot = new object();

	public bool IsBound
	{
		get
		{
			foreach (AssociationReference reference in references)
			{
				if (reference.Association != null)
				{
					return true;
				}
			}
			return false;
		}
	}

	public IEntityReference DestinationReference => destination;

	public IEntityReferenceCollection SourceReferences => sources;

	internal AssociationGroup(string name, IEntity entity, IDynamicMetadataProvider provider, IMetadataCatalog catalog)
		: base(name, provider)
	{
		references = new List<AssociationReference>();
		this.catalog = catalog;
		destination = (IEntityReference)entity;
	}

	public IEntity GetDestination()
	{
		EnsureBindAll();
		return destination as IEntity;
	}

	public INamespacedEntityDictionaryDictionary GetSources()
	{
		EnsureBindAll();
		NamespacedEntityDictionaryDictionary namespacedEntityDictionaryDictionary = new NamespacedEntityDictionaryDictionary();
		int num = 0;
		for (num = 0; num < sources.Count; num++)
		{
			IEntityReference entityReference = sources[num];
			IEntity entity = entityReference as IEntity;
			if (entity == null)
			{
				lock (syncRoot)
				{
					entityReference = sources[num];
					if (entityReference is UnboundEntityReference unboundEntityReference)
					{
						entity = unboundEntityReference.Bind(catalog);
						sources[num] = (IEntityReference)entity;
					}
					else
					{
						entity = entityReference as IEntity;
					}
				}
			}
			if (entity == null)
			{
				throw new InvalidProgramException();
			}
			namespacedEntityDictionaryDictionary.AddEntity(entity);
		}
		return namespacedEntityDictionaryDictionary;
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
		foreach (IEntityReference source2 in sources)
		{
			if (source2.Name == source.Name && source2.Namespace == source.Namespace)
			{
				throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_EntityDoesNotHaveAssociatedIdEnumerator"), source.Name, source.Namespace, base.Name, destination.Name, destination.Namespace));
			}
		}
		throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_EntityDoesNotBelongToThisGroup"), source.Name, source.Namespace, base.Name, destination.Name, destination.Namespace));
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
		EnsureBindAll();
		foreach (AssociationReference reference in references)
		{
			if (reference.Association.Id == association.Id)
			{
				return reference.Reverse;
			}
		}
		throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_AssociationDoesNotBelongToThisGroup"), association.Name, association.GetMethod().GetDataClass().Name, association.GetMethod().GetDataClass().Namespace, base.Name, destination.Name, destination.Namespace));
	}

	internal void AddReference(string entityName, string entityNamespace, string associationName, bool reverse)
	{
		references.Add(new AssociationReference(entityName, entityNamespace, associationName, reverse));
	}

	internal void EnsureBindAll()
	{
		if (bound)
		{
			return;
		}
		bool flag = true;
		bool hasAssociator = false;
		bool hasDisassociator = false;
		lock (syncRoot)
		{
			foreach (AssociationReference reference in references)
			{
				reference.EnsureBinding(catalog);
				IAssociation association = reference.Association;
				if (association == null)
				{
					flag = false;
					continue;
				}
				Association association2 = association as Association;
				if (association2.AssociationGroupInternal != null)
				{
					AssociationGroup associationGroup = association2.AssociationGroupInternal as AssociationGroup;
					if (associationGroup.Id != base.Id)
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_AssociationCanBeInOnlyOneGroup"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, base.Name, destination.Namespace, destination.Name, association2.AssociationGroupInternal.Name, associationGroup.destination.Namespace, associationGroup.destination.Name));
					}
				}
				association2.AssociationGroup = this;
				TypeValidations(ref hasAssociator, ref hasDisassociator, reference, association);
				if (sources == null)
				{
					IEntityReference entityReference;
					EntityReferenceCollection entityReferenceCollection;
					if (!reference.Reverse)
					{
						entityReference = association.DestinationReference;
						entityReferenceCollection = new EntityReferenceCollection(association.SourceReferences);
					}
					else
					{
						IEnumerator<IEntityReference> enumerator2 = association.SourceReferences.GetEnumerator();
						enumerator2.MoveNext();
						entityReference = enumerator2.Current;
						if (enumerator2.MoveNext())
						{
							throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_MultiSourceCannotBeReverse"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, base.Name, entityReference.Namespace, entityReference.Name, association.GetSources().EntityCount));
						}
						IEntityReference destinationReference = association.DestinationReference;
						EntityReferenceCollection entityReferenceCollection2 = new EntityReferenceCollection();
						entityReferenceCollection2.Add(destinationReference);
						entityReferenceCollection = entityReferenceCollection2;
					}
					if (destination.Name != entityReference.Name || destination.Namespace != entityReference.Namespace)
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_MustBeOnDestination"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, base.Name, entityReference.Namespace, entityReference.Name, destination.Namespace, destination.Name, association.GetSources().EntityCount));
					}
					sources = entityReferenceCollection;
					continue;
				}
				IEntityReference entityReference2;
				IList<IEntityReference> list2;
				if (reference.Reverse)
				{
					IEnumerator<IEntityReference> enumerator3 = association.SourceReferences.GetEnumerator();
					enumerator3.MoveNext();
					entityReference2 = enumerator3.Current;
					if (enumerator3.MoveNext())
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_MultiSourceCannotBeReverse"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, base.Name, destination.Namespace, destination.Name, association.GetSources().EntityCount));
					}
					IEntityReference destinationReference2 = association.DestinationReference;
					List<IEntityReference> list = new List<IEntityReference>();
					list.Add(destinationReference2);
					list2 = list;
				}
				else
				{
					entityReference2 = association.DestinationReference;
					list2 = new List<IEntityReference>(association.SourceReferences);
				}
				if (entityReference2.Name != destination.Name || entityReference2.Namespace != destination.Namespace)
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_ReferenceDestinationMismatch"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, entityReference2.Namespace, entityReference2.Name, base.Name, destination.Namespace, destination.Name));
				}
				if (list2.Count != sources.Count)
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_ReferenceSourceMismatch"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, base.Name, destination.Namespace, destination.Name));
				}
				foreach (IEntityReference item in list2)
				{
					if (!sources.Contains(item))
					{
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_ReferenceSourceMismatch"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, base.Name, destination.Namespace, destination.Name));
					}
				}
			}
		}
		bound = flag;
		VerifyFKStatus();
	}

	private void VerifyFKStatus()
	{
		bool? flag = null;
		bool? flag2 = null;
		foreach (AssociationReference reference in references)
		{
			if (reference.Association == null || !reference.Association.IsBound)
			{
				continue;
			}
			bool flag3 = ModelHelper.DoesAssociationDestinationHaveFK(reference.Association);
			if (reference.Reverse)
			{
				if (!flag2.HasValue)
				{
					flag2 = flag3;
				}
				else if (flag2 != flag3)
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_FKMismatch"), reference.Association.Name, reference.Association.GetMethod().GetDataClass().Namespace, reference.Association.GetMethod().GetDataClass().Name, base.Name, destination.Namespace, destination.Name));
				}
			}
			else if (!flag.HasValue)
			{
				flag = flag3;
			}
			else if (flag != flag3)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_FKMismatch"), reference.Association.Name, reference.Association.GetMethod().GetDataClass().Namespace, reference.Association.GetMethod().GetDataClass().Name, base.Name, destination.Namespace, destination.Name));
			}
		}
	}

	private void TypeValidations(ref bool hasAssociator, ref bool hasDisassociator, AssociationReference ar, IAssociation association)
	{
		if (association.MethodInstanceType == MethodInstanceType.Associator)
		{
			if (hasAssociator)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_ThereCanBeSingleOfMethodInstanceType"), MethodInstanceType.Associator, base.Name, destination.Namespace, destination.Name, association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name));
			}
			hasAssociator = true;
		}
		if (association.MethodInstanceType == MethodInstanceType.Disassociator)
		{
			if (hasDisassociator)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_ThereCanBeSingleOfMethodInstanceType"), MethodInstanceType.Disassociator, base.Name, destination.Namespace, destination.Name, association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name));
			}
			hasDisassociator = true;
		}
		if (ar.Reverse && association.MethodInstanceType != MethodInstanceType.AssociationNavigator && association.MethodInstanceType != MethodInstanceType.BulkAssociatedIdEnumerator && association.MethodInstanceType != MethodInstanceType.BulkAssociationNavigator)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_StereotypeCannotBeReverse"), association.Name, association.GetMethod().GetDataClass().Namespace, association.GetMethod().GetDataClass().Name, association.MethodInstanceType, base.Name, destination.Namespace, destination.Name));
		}
	}

	private INamedAssociationDictionary GetAssociations(MethodInstanceType type, bool reverse)
	{
		EnsureBindAll();
		NamedAssociationDictionary namedAssociationDictionary = new NamedAssociationDictionary();
		foreach (AssociationReference reference in references)
		{
			IAssociation association = reference.Association;
			if (association != null && association.MethodInstanceType == type && reference.Reverse == reverse)
			{
				namedAssociationDictionary.Set(association.Name, association);
			}
		}
		return namedAssociationDictionary;
	}

	private IAssociation TryGetFirstAssociation(MethodInstanceType type, bool reverse)
	{
		EnsureBindAll();
		foreach (AssociationReference reference in references)
		{
			IAssociation association = reference.Association;
			if (association != null && association.MethodInstanceType == type && reference.Reverse == reverse)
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
		if (sources.Count == 1)
		{
			if (associations.Count != 1)
			{
				return;
			}
			IEntityReference entityReference = sources[0];
			IEntity entity = entityReference as IEntity;
			if (entity == null)
			{
				UnboundEntityReference unboundEntityReference = entityReference as UnboundEntityReference;
				if (unboundEntityReference.TryBind(catalog, out entity))
				{
					sources[0] = (IEntityReference)entity;
				}
			}
			if (entity != null)
			{
				bulkAssociatedIdEnumerators.Add(entity.Id, associations[0].Value);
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

	internal static AssociationGroup ReadXml(XmlReader xmlReader, ParseContext parseContext, Entity entity, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_ReadXml_NeedsModel"), "packageContents");
		}
		return AssociationGroupParser.ReadXml(xmlReader, parseContext, packageContents, delegate(string name, string displayName, bool isCached)
		{
			AssociationGroup associationGroup = new AssociationGroup(name, entity, null, metadataCatalog);
			associationGroup.SetDefaultDisplayName((displayName != null) ? displayName : name);
			return associationGroup;
		}, delegate(AssociationGroup groupToAdd, string entityName, string entityNamespace, string associationName, bool reverse)
		{
			groupToAdd.AddReference(entityName, entityNamespace, associationName, reverse);
			return groupToAdd;
		}, delegate(out string entityName, out string entityNamespace)
		{
			entityName = entity.Name;
			entityNamespace = entity.Namespace;
		}, delegate(AssociationGroup associationGroup)
		{
			associationGroup.ReadResources(xmlReader, parseContext, packageContents);
		});
	}

	internal static AssociationGroup MergeXml(XmlReader xmlReader, ParseContext parseContext, Entity entity, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_ReadXml_NeedsModel"), "packageContents");
		}
		return AssociationGroupParser.MergeXml(xmlReader, parseContext, (string name) => entity.GetAssociationGroups()[name] as AssociationGroup, delegate(AssociationGroup associationGroup)
		{
			associationGroup.ReadResources(xmlReader, parseContext, packageContents);
		}, packageContents);
	}
}
