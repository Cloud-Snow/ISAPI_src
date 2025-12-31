using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class Entity : DataClass, IEntity, IDataClass, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct, IEntityEvents, IEntityInternal, IEntityReference
{
	private uint estimatedInstanceCount;

	private IdentifierCollection identifiers;

	private OperationMode defaultOperationMode;

	private NamedAssociationGroupDictionary associationGroups;

	internal static RuntimeTypeHandle TypeHandle = typeof(Entity).TypeHandle;

	public long EstimatedInstanceCount => estimatedInstanceCount;

	internal Entity(string entityNamespace, string name, Version version, IDynamicMetadataProvider provider, IMetadataCatalog catalog, uint estimatedInstanceCount, LobSystem lobSystem, CacheUsage defaultOperationMode)
		: base(entityNamespace, name, version, provider, catalog, lobSystem)
	{
		if (version == null)
		{
			throw new ArgumentNullException("version");
		}
		this.estimatedInstanceCount = estimatedInstanceCount;
		if (defaultOperationMode == CacheUsage.Default)
		{
			defaultOperationMode = ((base.Catalog is FileBackedMetadataCatalog) ? CacheUsage.Online : CacheUsage.Cached);
		}
		this.defaultOperationMode = new OperationMode(defaultOperationMode);
	}

	public IView GetCreatorView(string constructorName)
	{
		return EntityCommon.Instance.GetCreatorView(this, constructorName);
	}

	public IView GetUpdaterView(string updaterName)
	{
		return EntityCommon.Instance.GetUpdaterView(this, updaterName);
	}

	public IView GetFinderView(string finderName)
	{
		return EntityCommon.Instance.GetFinderView(this, finderName);
	}

	public IView GetSpecificFinderView(string specificFinderName)
	{
		return EntityCommon.Instance.GetSpecificFinderView(this, specificFinderName);
	}

	public IView GetDefaultSpecificFinderView()
	{
		return EntityCommon.Instance.GetDefaultSpecificFinderView(this);
	}

	public IView GetAssociationView(IAssociation association)
	{
		return EntityCommon.Instance.GetAssociationView(this, association);
	}

	public IView GetIdentityEnumeratorView()
	{
		return EntityCommon.Instance.GetIdentityEnumeratorView(this);
	}

	public IView GetChangedIdentityEnumeratorView()
	{
		return EntityCommon.Instance.GetChangedIdentityEnumeratorView(this);
	}

	public IView GetDeletedIdentityEnumeratorView()
	{
		return EntityCommon.Instance.GetDeletedIdentityEnumeratorView(this);
	}

	public IView GetBulkSpecificFinderView(string bulkSpecificFinderName)
	{
		return EntityCommon.Instance.GetBulkSpecificFinderView(this, bulkSpecificFinderName);
	}

	public IView GetDefaultBulkSpecificFinderView()
	{
		return EntityCommon.Instance.GetDefaultBulkSpecificFinderView(this);
	}

	public IView GetBulkIdentityEnumeratorView()
	{
		return EntityCommon.Instance.GetBulkIdentityEnumeratorView(this);
	}

	public INamedAssociationDictionary GetDestinationAssociations()
	{
		NamedAssociationDictionary namedAssociationDictionary = new NamedAssociationDictionary();
		INamespacedEntityDictionaryDictionary entities = base.Catalog.GetEntities("*");
		foreach (IEntity item in (IEnumerable<IEntity>)entities)
		{
			foreach (IMethodInstance value in item.GetMethodInstances().Values)
			{
				if (value is Association association && association.DestinationReference.Name == base.Name && association.DestinationReference.Namespace == Namespace)
				{
					namedAssociationDictionary.Set(association.Name, association);
				}
			}
		}
		return namedAssociationDictionary;
	}

	public INamedAssociationDictionary GetSourceAssociations()
	{
		NamedAssociationDictionary namedAssociationDictionary = new NamedAssociationDictionary();
		INamespacedEntityDictionaryDictionary entities = base.Catalog.GetEntities("*");
		foreach (IEntity item in (IEnumerable<IEntity>)entities)
		{
			foreach (IMethodInstance value in item.GetMethodInstances().Values)
			{
				if (!(value is IAssociation association))
				{
					continue;
				}
				foreach (IEntityReference sourceReference in association.SourceReferences)
				{
					if (sourceReference.Name == base.Name && sourceReference.Namespace == Namespace)
					{
						namedAssociationDictionary.Set(association.Name, association);
						break;
					}
				}
			}
		}
		return namedAssociationDictionary;
	}

	public IIdentifierCollection GetIdentifiers()
	{
		if (identifiers == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				identifiers = base.DynamicMetadataProvider.GetIdentifiers(this);
			}
			else
			{
				identifiers = new IdentifierCollection(1);
			}
		}
		return identifiers;
	}

	public int GetIdentifierCount()
	{
		return GetIdentifiers().Count;
	}

	public OperationMode GetDefaultOperationMode()
	{
		INamedPropertyDictionary namedPropertyDictionary = GetProperties();
		bool flag = false;
		if (namedPropertyDictionary.ContainsKey("DoNotDetectConflicts") && defaultOperationMode != null)
		{
			flag = (bool)namedPropertyDictionary["DoNotDetectConflicts"];
			defaultOperationMode.DoNotDetectConflicts = flag;
		}
		return defaultOperationMode;
	}

	public IEntityInstance FindSpecific(Identity identity, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindSpecific(this, identity, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance)
	{
		return FindSpecific(identity, specificFinderName, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindSpecific(this, identity, specificFinderName, lobSystemInstance, operationMode);
	}

	public IEntityInstance FindSpecific(object identifierValue, string specificFinderName, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindSpecific(this, identifierValue, specificFinderName, lobSystemInstance);
	}

	public IEntityInstance FindSpecific(Identity identity, ILobSystemInstance lobSystemInstance, bool readNow)
	{
		return EntityRuntime.Instance.FindSpecific(this, identity, lobSystemInstance, GetDefaultOperationMode(), readNow);
	}

	public IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance, bool readNow)
	{
		return FindSpecific(identity, specificFinderName, lobSystemInstance, GetDefaultOperationMode(), readNow);
	}

	public IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance, OperationMode operationMode, bool readNow)
	{
		return EntityRuntime.Instance.FindSpecific(this, identity, specificFinderName, lobSystemInstance, operationMode, readNow);
	}

	public IFilterCollection GetDefaultFinderFilters()
	{
		return EntityRuntime.Instance.GetDefaultFinderFilters(this);
	}

	public IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindFiltered(this, filterCollection, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindFiltered(this, filterCollection, finderName, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindFiltered(this, filterCollection, finderName, lobSystemInstance, operationMode);
	}

	public IEntityInstanceEnumerator EnumerateIdentities(IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.EnumerateIdentities(this, filterCollection, lobSystemInstance);
	}

	public IEntityInstanceEnumerator EnumerateChangedIdentities(DateTime timeStamp, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.EnumerateChangedIdentities(this, timeStamp, filterCollection, lobSystemInstance);
	}

	public IEntityInstanceEnumerator EnumerateDeletedIdentities(DateTime timeStamp, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.EnumerateDeletedIdentities(this, timeStamp, filterCollection, lobSystemInstance);
	}

	public object ExecuteScalar(string methodInstanceName, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.ExecuteScalar(this, methodInstanceName, filterCollection, lobSystemInstance);
	}

	public byte[] GetSecurityDescriptor(Identity identity, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.GetSecurityDescriptor(this, identity, lobSystemInstance);
	}

	public Identity Create(IFieldValueDictionary fieldValues, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.Create(this, fieldValues, null, null, lsi);
	}

	public Identity Create(IFieldValueDictionary fieldValues, Identity identity, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.Create(this, fieldValues, identity, null, lsi);
	}

	public Identity Create(IFieldValueDictionary fieldValues, AssociationEntityInstancesDictionary aeid, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.Create(this, fieldValues, null, aeid, lsi);
	}

	public Identity Create(IFieldValueDictionary fieldValues, Identity identity, AssociationEntityInstancesDictionary aeid, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.Create(this, fieldValues, identity, aeid, lsi);
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, null, null, lsi, GetDefaultOperationMode());
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity identity, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, identity, null, lsi, GetDefaultOperationMode());
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, AssociationEntityInstancesDictionary aeid, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, null, aeid, lsi, GetDefaultOperationMode());
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity identity, AssociationEntityInstancesDictionary aeid, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, identity, aeid, lsi, GetDefaultOperationMode());
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, ILobSystemInstance lsi, OperationMode operationMode)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, null, null, lsi, operationMode);
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity identity, ILobSystemInstance lsi, OperationMode operationMode)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, identity, null, lsi, operationMode);
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, AssociationEntityInstancesDictionary aeid, ILobSystemInstance lsi, OperationMode operationMode)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, null, aeid, lsi, operationMode);
	}

	public EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity identity, AssociationEntityInstancesDictionary aeid, ILobSystemInstance lsi, OperationMode operationMode)
	{
		return EntityRuntime.Instance.CreateWithFields(this, fieldValues, identity, aeid, lsi, operationMode);
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, lobSystemInstance);
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, filterCollection, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, filterCollection, lobSystemInstance, operationMode);
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, association, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, association, lobSystemInstance, operationMode);
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, association, filterCollection, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, association, filterCollection, lobSystemInstance, operationMode);
	}

	public void Associate(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.AssociateOrDisassociate(this, sourceEntityInstances, destinationEntityInstance, association, lobSystemInstance);
	}

	public void Disassociate(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.AssociateOrDisassociate(this, sourceEntityInstances, destinationEntityInstance, association, lobSystemInstance);
	}

	public INamedAssociationGroupDictionary GetAssociationGroups()
	{
		if (associationGroups == null && base.DynamicMetadataProvider == null)
		{
			associationGroups = new NamedAssociationGroupDictionary(3);
		}
		return associationGroups;
	}

	public IEntityInstanceEnumerator FindSpecificMultiple(IList<Identity> identities, string bulkSpecificFinderName, ILobSystemInstance lsi, OperationMode mode)
	{
		return EntityRuntime.Instance.FindSpecificMultiple(this, identities, bulkSpecificFinderName, lsi, mode);
	}

	public IEntityInstanceEnumerator FindSpecificMultiple(IList<Identity> identities, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.FindSpecificMultiple(this, identities, lsi);
	}

	public IEntityInstanceEnumerator FindSpecificMultiple(IList<Identity> identities, string bulkSpecificFinderName, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.FindSpecificMultiple(this, identities, bulkSpecificFinderName, lsi, GetDefaultOperationMode());
	}

	public IAssociatedIdSetEnumerator BulkEnumerateAssociatedIds(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation associatedIdEnumerator, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.BulkEnumerateAssociatedIds(this, sourceEntityInstances, associatedIdEnumerator, lsi);
	}

	public IAssociatedIdSetEnumerator BulkEnumerateAssociatedIds(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation associatedIdEnumerator, IFilterCollection filters, ILobSystemInstance lsi)
	{
		return EntityRuntime.Instance.BulkEnumerateAssociatedIds(this, sourceEntityInstances, associatedIdEnumerator, filters, lsi);
	}

	public IEntityInstanceEnumerator FindAssociatedMultiple(IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindAssociatedMultiple(this, sourceEntityInstances, association, lobSystemInstance);
	}

	public IEntityInstanceEnumerator FindAssociatedMultiple(IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindAssociatedMultiple(this, sourceEntityInstances, association, filterCollection, lobSystemInstance, GetDefaultOperationMode());
	}

	public IEntityInstanceEnumerator FindAssociatedMultiple(IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance, OperationMode mode)
	{
		return EntityRuntime.Instance.FindAssociatedMultiple(this, sourceEntityInstances, association, lobSystemInstance, mode);
	}

	public IEntityInstanceEnumerator FindAssociatedMultiple(IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode mode)
	{
		return EntityRuntime.Instance.FindAssociatedMultiple(this, sourceEntityInstances, association, filterCollection, lobSystemInstance, mode);
	}

	public IEntityInstanceEnumerator BulkEnumerateIdentities(IList<Identity> identities, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.BulkEnumerateIds(this, identities, lobSystemInstance);
	}

	public Subscription Subscribe(EntityEventType eventType, NotificationCallback callback, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.Subscribe(this, eventType, callback, lobSystemInstance);
	}

	public Subscription Subscribe(EntityEventType eventType, NotificationCallback callback, string subscriberName, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.Subscribe(this, eventType, callback, subscriberName, lobSystemInstance);
	}

	public Subscription Subscribe(EntityEventType eventType, NotificationCallback notificationCallback, string onBehalfOfUser, string subscriberName, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.Subscribe(this, eventType, notificationCallback, onBehalfOfUser, subscriberName, lobSystemInstance);
	}

	public void Unsubscribe(Subscription subscription, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.Unsubscribe(this, subscription, lobSystemInstance);
	}

	public void Unsubscribe(Subscription subscription, string unsubscriberName, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.Unsubscribe(this, subscription, unsubscriberName, lobSystemInstance);
	}

	public void Unsubscribe(Subscription subscription, string onBehalfOfUser, string unsubscriberName, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.Unsubscribe(this, subscription, onBehalfOfUser, unsubscriberName, lobSystemInstance);
	}

	public long[] CheckAccess(Identity[] entityInstanceIdentityArray, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.CheckAccess(this, entityInstanceIdentityArray, lobSystemInstance);
	}

	public object ExecuteScalar(IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance, ref object[] overrideArgs)
	{
		return EntityRuntime.Instance.Execute(this, methodInstanceToExecute, lobSystemInstance, ref overrideArgs);
	}

	object IEntityInternal.ExecuteInternal(ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, IParameterCollection nonReturnParameters, ref object[] overrideArgs)
	{
		return EntityRuntime.Instance.ExecuteInternal(this, lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, nonReturnParameters, ref overrideArgs, methodInstanceToExecute.GetFilters());
	}

	internal static Entity ReadXml(XmlReader xmlReader, ParseContext parseContext, LobSystem lobSystem, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (lobSystem == null)
		{
			throw new ArgumentNullException("lobSystem");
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
		return EntityParser.ReadXml(xmlReader, parseContext, delegate(string @namespace, string name, string displayName, bool isCached, Version version, uint estimatedInstanceCount, CacheUsage defaultOperationMode)
		{
			Entity entity = new Entity(@namespace, name, version, null, metadataCatalog, estimatedInstanceCount, lobSystem, defaultOperationMode);
			entity.SetDefaultDisplayName((displayName != null) ? displayName : $"{@namespace}.{name}");
			return entity;
		}, delegate(Entity entity)
		{
			entity.ReadResources(xmlReader, parseContext, packageContents);
		}, delegate(Entity entity)
		{
			Identifier identifier = Identifier.ReadXml(xmlReader, parseContext, entity, packageContents, metadataCatalog);
			entity.AddIdentifier(identifier);
			return identifier;
		}, delegate(Entity entity)
		{
			Method method = Method.ReadXml(xmlReader, parseContext, entity, packageContents, metadataCatalog);
			entity.AddMethod(method);
			return method;
		}, delegate(Entity entity)
		{
			AssociationGroup associationGroup = AssociationGroup.ReadXml(xmlReader, parseContext, entity, packageContents, metadataCatalog);
			entity.AddAssociationGroup(associationGroup);
			return associationGroup;
		}, delegate(Entity entity)
		{
			Action action = Action.ReadXml(xmlReader, parseContext, entity, packageContents, metadataCatalog);
			entity.AddAction(action);
			return action;
		}, packageContents);
	}

	internal static Entity MergeXml(XmlReader xmlReader, ParseContext parseContext, LobSystem lobSystem, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (lobSystem == null)
		{
			throw new ArgumentNullException("lobSystem");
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
		return EntityParser.MergeXml(xmlReader, parseContext, delegate(string @namespace, string name, Version version)
		{
			IEntity value = null;
			INamedEntityDictionary value2 = null;
			lobSystem.GetEntities().TryGetValue(@namespace, out value2);
			value2?.TryGetValue(name, out value);
			if (value.Version.Equals(version))
			{
				return (Entity)value;
			}
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityAdmin_CannotMerge"), name, @namespace, version, value.Version), parseContext);
		}, delegate(Entity entity)
		{
			entity.ReadResources(xmlReader, parseContext, packageContents);
		}, (Entity entity) => Identifier.MergeXml(xmlReader, parseContext, entity, packageContents, metadataCatalog), (Entity entity) => Method.MergeXml(xmlReader, parseContext, entity, packageContents, metadataCatalog), (Entity entity) => AssociationGroup.MergeXml(xmlReader, parseContext, entity, packageContents, metadataCatalog), (Entity entity) => Action.MergeXml(xmlReader, parseContext, entity, packageContents, metadataCatalog), packageContents);
	}

	private void AddIdentifier(Identifier identifier)
	{
		IdentifierCollection identifierCollection = GetIdentifiers() as IdentifierCollection;
		if (identifierCollection == null)
		{
			if (identifiers != null)
			{
				identifierCollection = new IdentifierCollection(identifiers.Count);
				foreach (Identifier identifier3 in identifiers)
				{
					identifierCollection.Add(identifier3);
				}
			}
			else
			{
				identifierCollection = new IdentifierCollection(5);
			}
			identifiers = identifierCollection;
		}
		foreach (Identifier item in identifierCollection)
		{
			if (item.Name.Equals(identifier.Name))
			{
				throw new DuplicateMetadataObjectException(item, "Name", ExceptionHelper.Instance);
			}
		}
		identifierCollection.Add(identifier);
	}

	private void AddAssociationGroup(AssociationGroup associationGroup)
	{
		NamedAssociationGroupDictionary namedAssociationGroupDictionary = GetAssociationGroups() as NamedAssociationGroupDictionary;
		if (namedAssociationGroupDictionary == null)
		{
			if (associationGroups != null)
			{
				namedAssociationGroupDictionary = new NamedAssociationGroupDictionary(associationGroups.Count);
				foreach (IAssociationGroup value in associationGroups.Values)
				{
					namedAssociationGroupDictionary.Set(value.Name, value);
				}
			}
			else
			{
				namedAssociationGroupDictionary = new NamedAssociationGroupDictionary();
			}
			associationGroups = namedAssociationGroupDictionary;
		}
		namedAssociationGroupDictionary.Set(associationGroup.Name, associationGroup);
	}
}
