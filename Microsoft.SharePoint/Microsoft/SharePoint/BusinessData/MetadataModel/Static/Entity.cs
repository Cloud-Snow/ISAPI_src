using System;
using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class Entity : DataClass, IEntity, IDataClass, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct, IEntityEvents, IEntityInternal, IEntityReference
{
	internal const string EstimatedInstanceCountFieldName = "estimatedInstanceCount";

	internal const string DefaultOperationModeFieldName = "defaultOperationMode";

	private object syncRoot1 = new object();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint estimatedInstanceCount;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private OperationMode defaultOperationMode;

	private IdentifierCollection identifiers;

	private uint identifierRelationshipCacheInvalidationStamp;

	private uint identifierObjectCacheInvalidationStamp;

	private NamedAssociationDictionary sourceAssociations;

	private NamedAssociationDictionary destinationAssociations;

	private uint associationRelationshipCacheInvalidationStamp;

	private uint associationObjectCacheInvalidationStamp;

	private NamedAssociationGroupDictionary associationGroups;

	private uint associationGroupRelationshipCacheInvalidationStamp;

	private uint associationGroupObjectCacheInvalidationStamp;

	public long EstimatedInstanceCount => estimatedInstanceCount;

	internal Entity(DatabaseBackedMetadataCatalog metadataCatalog)
		: base(metadataCatalog)
	{
		Initialize();
	}

	internal new static Entity GetById(uint metadataObjectId, MaterializerFactory materializerFactory)
	{
		return (Entity)materializerFactory.CreateEntityMaterializer().GetById(metadataObjectId);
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
		return EntityRuntime.Instance.FindFiltered(this, filterCollection, lobSystemInstance, null);
	}

	public IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.FindFiltered(this, filterCollection, finderName, lobSystemInstance);
	}

	public IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindFiltered(this, filterCollection, finderName, lobSystemInstance);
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
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, association, filterCollection, lobSystemInstance);
	}

	public IEntityInstanceEnumerator FindAssociated(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return EntityRuntime.Instance.FindAssociated(this, sourceEntityInstances, association, filterCollection, lobSystemInstance);
	}

	public void Associate(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.AssociateOrDisassociate(this, sourceEntityInstances, destinationEntityInstance, association, lobSystemInstance);
	}

	public void Disassociate(Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance)
	{
		EntityRuntime.Instance.AssociateOrDisassociate(this, sourceEntityInstances, destinationEntityInstance, association, lobSystemInstance);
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

	public long[] CheckAccess(Identity[] entityInstanceIdentityArray, ILobSystemInstance lobSystemInstance)
	{
		return EntityRuntime.Instance.CheckAccess(this, entityInstanceIdentityArray, lobSystemInstance);
	}

	object IEntityInternal.ExecuteInternal(ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, IParameterCollection nonReturnParameters, ref object[] overrideArgs)
	{
		return EntityRuntime.Instance.ExecuteInternal(this, lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, nonReturnParameters, ref overrideArgs, methodInstanceToExecute.GetFilters());
	}

	public INamedAssociationGroupDictionary GetAssociationGroups()
	{
		uint[] array = null;
		IAssociationGroupMaterializer associationGroupMaterializer = base.MaterializerFactory.CreateAssociationGroupMaterializer();
		if (associationGroups == null || associationGroupRelationshipCacheInvalidationStamp != associationGroupMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (associationGroups == null || associationGroupRelationshipCacheInvalidationStamp != associationGroupMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = associationGroupMaterializer.GetAssociationGroupIdsForEntityId((uint)base.Id);
					associationGroupRelationshipCacheInvalidationStamp = associationGroupMaterializer.RelationshipCacheInvalidationStamp;
					associationGroups = null;
				}
			}
		}
		if (associationGroups == null || associationGroupObjectCacheInvalidationStamp != associationGroupMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (associationGroups == null || associationGroupObjectCacheInvalidationStamp != associationGroupMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = associationGroupMaterializer.GetAssociationGroupIdsForEntityId((uint)base.Id);
					}
					associationGroups = associationGroupMaterializer.GetNamedAssociationGroupDictionary(array);
					associationGroupObjectCacheInvalidationStamp = associationGroupMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return associationGroups;
	}

	public INamedAssociationDictionary GetDestinationAssociations()
	{
		uint[] array = null;
		IAssociationMaterializer associationMaterializer = base.MaterializerFactory.CreateAssociationMaterializer();
		if (destinationAssociations == null || associationRelationshipCacheInvalidationStamp != associationMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (destinationAssociations == null || associationRelationshipCacheInvalidationStamp != associationMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = associationMaterializer.GetAssociationIdsForDestinationEntityId((uint)base.Id);
					sourceAssociations = null;
					destinationAssociations = null;
					associationRelationshipCacheInvalidationStamp = associationMaterializer.RelationshipCacheInvalidationStamp;
				}
			}
		}
		if (destinationAssociations == null || associationObjectCacheInvalidationStamp != associationMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (destinationAssociations == null || associationObjectCacheInvalidationStamp != associationMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = associationMaterializer.GetAssociationIdsForDestinationEntityId((uint)base.Id);
					}
					destinationAssociations = associationMaterializer.GetNamedAssociationDictionary(array);
					associationObjectCacheInvalidationStamp = associationMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return destinationAssociations;
	}

	public INamedAssociationDictionary GetSourceAssociations()
	{
		uint[] array = null;
		IAssociationMaterializer associationMaterializer = base.MaterializerFactory.CreateAssociationMaterializer();
		if (sourceAssociations == null || associationRelationshipCacheInvalidationStamp != associationMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (sourceAssociations == null || associationRelationshipCacheInvalidationStamp != associationMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = associationMaterializer.GetAssociationIdsForSourceEntityId((uint)base.Id);
					destinationAssociations = null;
					sourceAssociations = null;
					associationRelationshipCacheInvalidationStamp = associationMaterializer.RelationshipCacheInvalidationStamp;
				}
			}
		}
		if (sourceAssociations == null || associationObjectCacheInvalidationStamp != associationMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (sourceAssociations == null || associationObjectCacheInvalidationStamp != associationMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = associationMaterializer.GetAssociationIdsForSourceEntityId((uint)base.Id);
					}
					sourceAssociations = associationMaterializer.GetNamedAssociationDictionary(array);
					associationObjectCacheInvalidationStamp = associationMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return sourceAssociations;
	}

	public IIdentifierCollection GetIdentifiers()
	{
		uint[] array = null;
		IIdentifierMaterializer identifierMaterializer = base.MaterializerFactory.CreateIdentifierMaterializer();
		if (identifiers == null || identifierRelationshipCacheInvalidationStamp != identifierMaterializer.RelationshipCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (identifiers == null || identifierRelationshipCacheInvalidationStamp != identifierMaterializer.RelationshipCacheInvalidationStamp)
				{
					array = identifierMaterializer.GetIdentifierIdsForEntity((uint)base.Id);
					identifierRelationshipCacheInvalidationStamp = identifierMaterializer.RelationshipCacheInvalidationStamp;
					identifiers = null;
				}
			}
		}
		if (identifiers == null || identifierObjectCacheInvalidationStamp != identifierMaterializer.ObjectCacheInvalidationStamp)
		{
			lock (syncRoot1)
			{
				if (identifiers == null || identifierObjectCacheInvalidationStamp != identifierMaterializer.ObjectCacheInvalidationStamp)
				{
					if (array == null)
					{
						array = identifierMaterializer.GetIdentifierIdsForEntity((uint)base.Id);
					}
					identifiers = identifierMaterializer.GetIdentifierCollection(array);
					identifierObjectCacheInvalidationStamp = identifierMaterializer.ObjectCacheInvalidationStamp;
				}
			}
		}
		return identifiers;
	}

	public int GetIdentifierCount()
	{
		return GetIdentifiers().Count;
	}

	protected new void Initialize()
	{
		estimatedInstanceCount = 10000u;
		defaultOperationMode = null;
		identifiers = null;
		identifierRelationshipCacheInvalidationStamp = uint.MaxValue;
		identifierObjectCacheInvalidationStamp = uint.MaxValue;
		destinationAssociations = null;
		sourceAssociations = null;
		associationRelationshipCacheInvalidationStamp = uint.MaxValue;
		associationObjectCacheInvalidationStamp = uint.MaxValue;
	}
}
