using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class Association : MethodInstance, IAssociation, IMethodInstance, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct, IAssociationInternal, IAssociationReference
{
	private EntityReferenceCollection sources;

	private IEntityReference destination;

	private IAssociationGroup associationGroup;

	private AssociationTypeEnum? associationType;

	private object syncRoot = new object();

	internal IAssociationGroup AssociationGroupInternal => associationGroup;

	public IAssociationGroup AssociationGroup
	{
		get
		{
			if (IsDestinationBound && associationGroup == null)
			{
				foreach (IAssociationGroup value in GetDestination().GetAssociationGroups().Values)
				{
					value.GetDestination();
				}
			}
			if (AreSourcesBound)
			{
				INamespacedEntityDictionaryDictionary namespacedEntityDictionaryDictionary = GetSources();
				if (namespacedEntityDictionaryDictionary.EntityCount == 1)
				{
					foreach (IEntity item in namespacedEntityDictionaryDictionary)
					{
						foreach (IAssociationGroup value2 in item.GetAssociationGroups().Values)
						{
							value2.GetDestination();
						}
					}
				}
			}
			return associationGroup;
		}
		internal set
		{
			associationGroup = value;
		}
	}

	public bool IsBound
	{
		get
		{
			if (IsDestinationBound)
			{
				return AreSourcesBound;
			}
			return false;
		}
	}

	private bool IsDestinationBound
	{
		get
		{
			if (!(destination is IEntity))
			{
				lock (syncRoot)
				{
					if (destination is UnboundEntityReference unboundEntityReference)
					{
						if (!unboundEntityReference.TryBind(GetMethod().GetDataClass().Catalog, out var entity))
						{
							return false;
						}
						destination = (IEntityReference)entity;
					}
				}
			}
			return true;
		}
	}

	private bool AreSourcesBound
	{
		get
		{
			bool result = true;
			int num = 0;
			for (num = 0; num < sources.Count; num++)
			{
				IEntityReference entityReference = sources[num];
				if (entityReference is IEntity)
				{
					continue;
				}
				lock (syncRoot)
				{
					if (entityReference is UnboundEntityReference unboundEntityReference)
					{
						if (!unboundEntityReference.TryBind(GetMethod().GetDataClass().Catalog, out var entity))
						{
							result = false;
							break;
						}
						sources[num] = (IEntityReference)entity;
					}
				}
			}
			return result;
		}
	}

	public IEntityReference DestinationReference => destination;

	public IEntityReferenceCollection SourceReferences => sources;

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
						throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_BulkNavigatorAlone"), new object[3]
						{
							base.Name,
							GetMethod().GetDataClass().Namespace,
							GetMethod().GetDataClass().Name
						}));
					}
					INamedAssociationDictionary namedAssociationDictionary = ((!AssociationGroup.IsReverse(this)) ? AssociationGroup.GetNavigators() : AssociationGroup.GetReverseNavigators());
					if (namedAssociationDictionary.Count == 0)
					{
						throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_AssociationGroup_BulkNavigatorAlone"), new object[3]
						{
							base.Name,
							GetMethod().GetDataClass().Namespace,
							GetMethod().GetDataClass().Name
						}));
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

	IEntityReference IAssociationReference.Entity => (IEntityReference)GetMethod().GetDataClass();

	string IAssociationReference.Name => base.Name;

	public Association(string name, IDynamicMetadataProvider provider, Method method, MethodInstanceType methodInstanceType, TypeDescriptor returnTypeDescriptor, IEntityReference[] sourceEntities, IEntityReference destinationEntity)
		: base(name, provider, methodInstanceType, method, returnTypeDescriptor, isDefault: false)
	{
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if (sourceEntities == null)
		{
			throw new ArgumentNullException("sourceEntities");
		}
		if (sourceEntities.Length == 0)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Association_NSourceEntities"), "sourceEntities");
		}
		if (destinationEntity == null)
		{
			throw new ArgumentNullException("destinationEntity");
		}
		sources = new EntityReferenceCollection(sourceEntities);
		destination = destinationEntity;
	}

	public IEntity GetDestination()
	{
		if (destination is IEntity result)
		{
			return result;
		}
		lock (syncRoot)
		{
			if (destination is UnboundEntityReference unboundEntityReference)
			{
				IEntity entity = unboundEntityReference.Bind(GetMethod().GetDataClass().Catalog);
				destination = (IEntityReference)entity;
				return entity;
			}
		}
		if (destination is IEntity result2)
		{
			return result2;
		}
		throw new InvalidProgramException();
	}

	public INamespacedEntityDictionaryDictionary GetSources()
	{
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
						entity = unboundEntityReference.Bind(GetMethod().GetDataClass().Catalog);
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

	internal new static Association ReadXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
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
		return AssociationParser.ReadXml<Association, TypeDescriptor, Entity, IEntityReference, Parameter>(xmlReader, parseContext, packageContents, (string entityName, string entityNamespace) => new UnboundEntityReference(entityNamespace, entityName), delegate(string returnParameterName)
		{
			foreach (IParameter parameter in method.GetParameters())
			{
				if (parameter.Name.Equals(returnParameterName))
				{
					return (Parameter)parameter;
				}
			}
			return (Parameter)null;
		}, delegate(string returnTypeDescriptorName, Parameter returnParameter)
		{
			if (string.IsNullOrEmpty(returnTypeDescriptorName))
			{
				return (TypeDescriptor)returnParameter.GetRootTypeDescriptor();
			}
			if (returnTypeDescriptorName[0] == '\0')
			{
				returnTypeDescriptorName = returnTypeDescriptorName.Substring(1);
				ITypeDescriptorCollection typeDescriptorsRecursive = ((ITypeDescriptorInternal)returnParameter.GetRootTypeDescriptor()).GetTypeDescriptorsRecursive((ITypeDescriptor td) => td.Name.Equals(returnTypeDescriptorName));
				if (typeDescriptorsRecursive.Count != 1)
				{
					throw new MetadataObjectNotFoundException(typeof(TypeDescriptor), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptorAdmin_NotFoundByNameAndLevel"), new object[2] { "?", returnTypeDescriptorName }), ExceptionHelper.Instance);
				}
				return (TypeDescriptor)typeDescriptorsRecursive[0];
			}
			ITypeDescriptor typeDescriptorByDotNotation = FieldValueHelpers.GetTypeDescriptorByDotNotation(returnParameter.GetRootTypeDescriptor(), returnTypeDescriptorName, null);
			return typeDescriptorByDotNotation as TypeDescriptor;
		}, delegate(string name, string displayName, bool isCached, MethodInstanceType miType, TypeDescriptor returnTypeDescriptor, IEntityReference destination, IEntityReference[] sources)
		{
			Association association = new Association(name, null, method, miType, returnTypeDescriptor, sources, destination);
			association.SetDefaultDisplayName((displayName != null) ? displayName : name);
			BdcEventBroker.Instance.NotifyDynamicMetadataObjectCreation(association.GetType(), association, parseContext, metadataCatalog);
			return association;
		}, delegate(Association association2, IDictionary locNames, IDictionary props, IAccessControlList acl)
		{
			AppendLocalizedDisplayNamesPropertiesAndSecurity(association2, locNames, props, acl, parseContext);
		});
	}

	internal new static Association MergeXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_MergeXml_CannotHaveModel"), "packageContents");
		}
		return AssociationParser.MergeXml(xmlReader, parseContext, packageContents, (string name) => (Association)method.GetMethodInstances()[name], delegate(Association association)
		{
			association.ReadResources(xmlReader, parseContext, packageContents);
		});
	}

	private static void AppendLocalizedDisplayNamesPropertiesAndSecurity(Association association, IDictionary readLocalizedNames, IDictionary readProperties, IAccessControlList acl, ParseContext context)
	{
		if (readLocalizedNames.Count > 0)
		{
			LocalizedNameDictionary localizedNameDictionary = association.GetLocalizedNames() as LocalizedNameDictionary;
			IDictionary<int, string> dictionary = new Dictionary<int, string>();
			foreach (KeyValuePair<int, string> item in localizedNameDictionary)
			{
				dictionary[item.Key] = item.Value;
			}
			foreach (DictionaryEntry readLocalizedName in readLocalizedNames)
			{
				if (dictionary.ContainsKey((int)readLocalizedName.Key))
				{
					context.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LocalizedNameCollectionAdmin_Exists"), new object[2] { readLocalizedName.Key, readLocalizedName.Value }));
				}
				localizedNameDictionary.Set((int)readLocalizedName.Key, (string)readLocalizedName.Value);
			}
		}
		if (readProperties.Count > 0)
		{
			NamedPropertyDictionary namedPropertyDictionary = association.GetProperties() as NamedPropertyDictionary;
			IDictionary<string, object> dictionary2 = new Dictionary<string, object>();
			foreach (KeyValuePair<string, object> item2 in namedPropertyDictionary)
			{
				dictionary2[item2.Key] = item2.Value;
			}
			if (namedPropertyDictionary.Count == 0)
			{
				namedPropertyDictionary = new NamedPropertyDictionary(dictionary2.Count);
				foreach (KeyValuePair<string, object> property in association.GetProperties())
				{
					namedPropertyDictionary.Set(property.Key, property.Value);
				}
			}
			foreach (DictionaryEntry readProperty in readProperties)
			{
				if (dictionary2.ContainsKey((string)readProperty.Key))
				{
					context.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_PropertyCollectionAdmin_Exists"), new object[3]
					{
						readProperty.Key,
						(readProperty.Value != null) ? readProperty.Value.ToString() : "null",
						association.Name
					}));
				}
				namedPropertyDictionary.Set((string)readProperty.Key, readProperty.Value);
			}
			association.SetProperties(namedPropertyDictionary);
		}
		if (acl != null)
		{
			association.SetAccessControlList(acl);
		}
	}
}
