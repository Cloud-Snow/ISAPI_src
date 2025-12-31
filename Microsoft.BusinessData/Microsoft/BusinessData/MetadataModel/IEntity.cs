using System;
using System.Collections.Generic;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents an entity such as Customer or Product, in a line-of-business (LOB) application.</summary>
public interface IEntity : IDataClass, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct
{
	/// <summary>Gets the number of expected instances of this entity.</summary>
	/// <returns>The number of expected instances.</returns>
	long EstimatedInstanceCount { get; }

	/// <summary>Gets the View object of the association.</summary>
	/// <returns>The View object of the association.</returns>
	/// <param name="association">The association to get the View object for.</param>
	IView GetAssociationView(IAssociation association);

	/// <summary>Gets the View object for the given SpecificFinder MethodInstance object.</summary>
	/// <returns>The View object for the SpecificFinder MethodInstance object.</returns>
	/// <param name="methodInstanceName">The name of the SpecificFinder MethodInstance object.</param>
	IView GetSpecificFinderView(string methodInstanceName);

	/// <summary>Gets the View object for the default SpecificFinder MethodInstance object.</summary>
	/// <returns>The View object for the default SpecificFinder MethodInstance object.</returns>
	IView GetDefaultSpecificFinderView();

	/// <summary>Gets the View object for the given BulkSpecificFinder MethodInstance object.</summary>
	/// <returns>The View object for the given BulkSpecificFinder MethodInstance object.</returns>
	/// <param name="methodInstanceName">The name of the MethodInstance object.</param>
	IView GetBulkSpecificFinderView(string methodInstanceName);

	/// <summary>Gets the View object for the default BulkSpecificFinder MethodInstance object.</summary>
	/// <returns>The View object for the BulkSpecificFinder MethodInstance object.</returns>
	IView GetDefaultBulkSpecificFinderView();

	/// <summary>Gets the View object for the given Finder MethodInstance object.</summary>
	/// <returns>The View object of the finder.</returns>
	/// <param name="methodInstanceName">The name of the Finder MethodInstance object.</param>
	IView GetFinderView(string methodInstanceName);

	/// <summary>Gets the View object for the ID enumerator.</summary>
	/// <returns>The View object for the ID enumerator.</returns>
	IView GetIdentityEnumeratorView();

	/// <summary>Gets the View object for the changed IdEnumerator method.</summary>
	/// <returns>The View object for the changed IDs.</returns>
	IView GetChangedIdentityEnumeratorView();

	/// <summary>Gets the View object for the deleted ID enumerator.</summary>
	/// <returns>The View object for the deleted ID enumerator.</returns>
	IView GetDeletedIdentityEnumeratorView();

	/// <summary>Gets the View object for the ID enumerator.</summary>
	/// <returns>The View object for the ID enumerator.</returns>
	IView GetBulkIdentityEnumeratorView();

	/// <summary>Gets the View object for the given creator.</summary>
	/// <returns>The View object for the given creator.</returns>
	/// <param name="methodInstanceName">Name of the specific finder or a creator.</param>
	IView GetCreatorView(string methodInstanceName);

	/// <summary>Gets the View object for the given updater.</summary>
	/// <returns>The View object for the updater.</returns>
	/// <param name="updaterName">The name of the updater.</param>
	IView GetUpdaterView(string updaterName);

	/// <summary>Gets the associations in which this entity is a destination.</summary>
	/// <returns>The associations in which this entity is a destination.</returns>
	INamedAssociationDictionary GetDestinationAssociations();

	/// <summary>Gets the collection of associations in which this entity is a source.</summary>
	/// <returns>The collection of associations in which this entity is a source.</returns>
	INamedAssociationDictionary GetSourceAssociations();

	/// <summary>Gets the number of identifiers of this entity.</summary>
	/// <returns>The number of identifiers.</returns>
	int GetIdentifierCount();

	/// <summary>Gets identifiers of this entity.</summary>
	/// <returns>The collection of identifiers.</returns>
	IIdentifierCollection GetIdentifiers();

	/// <summary>Gets the default OperationMode object for this entity.</summary>
	/// <returns>The default OperationMode object.</returns>
	OperationMode GetDefaultOperationMode();

	/// <summary>Gets the access rights of the given entity instance identities for the given LobSystem instance.</summary>
	/// <returns>A long number representing access rights.</returns>
	/// <param name="instanceIdentities">The instance identities.</param>
	/// <param name="lobSystemInstance">An LobSystem instance.</param>
	long[] CheckAccess(Identity[] instanceIdentities, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the security descriptor of the entity instance with the given identity, and the LobSystem instance.</summary>
	/// <returns>The security descriptor.</returns>
	/// <param name="id">The identity of the entity instance.</param>
	/// <param name="lsi">The LobSystem instance.</param>
	byte[] GetSecurityDescriptor(Identity id, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance.</summary>
	/// <returns>The identity of the created entity instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="lsi">An LobSystem instance.</param>
	Identity Create(IFieldValueDictionary fieldValues, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance.</summary>
	/// <returns>The identity of the created entity instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="assignedIdentity">The identity that is assigned to the instance.</param>
	/// <param name="lsi">The LobSystem instance.</param>
	Identity Create(IFieldValueDictionary fieldValues, Identity assignedIdentity, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance that is associated with other entity instances.</summary>
	/// <returns>The identity of the created entity instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="associatedInstances">The entity instances that are associated with this instance during creation.</param>
	/// <param name="lsi">The LobSystem instance.</param>
	Identity Create(IFieldValueDictionary fieldValues, AssociationEntityInstancesDictionary associatedInstances, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance.</summary>
	/// <returns> The identity of the created entity instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="assignedIdentity">The identity that is assigned to the instance.</param>
	/// <param name="associatedInstances">The entity instances that are associated with this instance during creation.</param>
	/// <param name="lsi">LobSystem instance.</param>
	Identity Create(IFieldValueDictionary fieldValues, Identity assignedIdentity, AssociationEntityInstancesDictionary associatedInstances, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the newly created instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="lsi">The LobSystem instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance with an assigned identity, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the new instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="assignedIdentity">The identity that is assigned to the instance.</param>
	/// <param name="lsi">The LOB system instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity assignedIdentity, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance associated with other entity instances, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the new instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="associatedInstances">The entity instances that are associated with this instance during creation.</param>
	/// <param name="lsi">The LOB system instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, AssociationEntityInstancesDictionary associatedInstances, ILobSystemInstance lsi);

	/// <summary>Creates a new entity instance with a specific identity, associated with other entity instances, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the newly created instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="assignedIdentity">The identity to be assigned to the instance.</param>
	/// <param name="associatedInstances">The entity instances that are associated with this instance during creation.</param>
	/// <param name="lsi">The LOB system instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity assignedIdentity, AssociationEntityInstancesDictionary associatedInstances, ILobSystemInstance lsi);

	/// <summary>Creates an entity instance with a LOB system instance, a specific operation mode, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the new instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="lsi">The LOB system instance.</param>
	/// <param name="mode">The mode in which to create the entity instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, ILobSystemInstance lsi, OperationMode mode);

	/// <summary>Creates an entity instance with an assigned identity and a specific OperationMode object, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the new instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="assignedIdentity">The identity that is assigned to the instance.</param>
	/// <param name="lsi">The LOB system instance.</param>
	/// <param name="mode">The mode in which to create the entity instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity assignedIdentity, ILobSystemInstance lsi, OperationMode mode);

	/// <summary>Creates an entity instance, with a specific OperationMode object, associated with other entity instances, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the new instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="associatedInstances">The entity instances that are associated with this instance during creation.</param>
	/// <param name="lsi">The LOB system instance.</param>
	/// <param name="mode">The mode in which to create the entity instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, AssociationEntityInstancesDictionary associatedInstances, ILobSystemInstance lsi, OperationMode mode);

	/// <summary>Creates an entity instance with a specific identity and OperationMode object, associated with other entity instances, and sets all fields of the entity to the given values with an update.</summary>
	/// <returns>A reference to the newly created instance.</returns>
	/// <param name="fieldValues">The parameters of the Create method.</param>
	/// <param name="assignedIdentity">The identity that is assigned to the instance.</param>
	/// <param name="associatedInstances">The entity instances that are associated with this instance during creation.</param>
	/// <param name="lsi">The LOB system instance.</param>
	/// <param name="mode">The mode in which to create the entity instance.</param>
	EntityInstanceReference CreateWithFields(IFieldValueDictionary fieldValues, Identity assignedIdentity, AssociationEntityInstancesDictionary associatedInstances, ILobSystemInstance lsi, OperationMode mode);

	/// <summary>Gets the entity instance with the given identity for the default SpecificFinder MethodInstance object.</summary>
	/// <returns>An entity instance.</returns>
	/// <param name="identity">The given identity.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstance FindSpecific(Identity identity, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the entity instance with the given identity for a SpecificFinder MethodInstance object.</summary>
	/// <returns>An entity instance.</returns>
	/// <param name="identity">The identity of the entity instance.</param>
	/// <param name="specificFinderName">The name of the SpecificFinder MethodInstance object.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the entity instance with the given identity for a specific SpecificFinder MethodInstance object with the given OperationMode object.</summary>
	/// <returns>An entity instance.</returns>
	/// <param name="identity">The identity of the entity instance.</param>
	/// <param name="specificFinderName">The name of the SpecificFinder MethodInstance object.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="mode">The OperationMode object to read the entity instances.</param>
	IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance, OperationMode mode);

	/// <summary>Gets the entity instance with the given identity for the default SpecificFinder MethodInstance object with an option to read immediately or on the first function call that requires a read.</summary>
	/// <returns>An entity instance.</returns>
	/// <param name="identity">The identity of the entity instance.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="readNow">true to read the data immediately; otherwise, the data is read on the first function call that requires a read.</param>
	IEntityInstance FindSpecific(Identity identity, ILobSystemInstance lobSystemInstance, bool readNow);

	/// <summary>Gets the entity instance with the given identity for a specific SpecificFinder MethodInstance object and a given LobSystem instance, with an option to read the data immediately or read it on the first function call that requires a read.</summary>
	/// <returns>An entity instance.</returns>
	/// <param name="identity">The identity of the entity instance.</param>
	/// <param name="specificFinderName">The name of the SpecificFinder MethodInstance object.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="readNow">true to read the data immediately; otherwise, the data is read on the first function call that requires a read.</param>
	IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance, bool readNow);

	/// <summary>Gets the entity instance with the given identity for a specific SpecificFinder MethodInstance object and a given OperationMode object, with an option to read the data immediately or read it on the first function call that requires a read.</summary>
	/// <returns>An entity instance.</returns>
	/// <param name="identity">The identity of the entity instance.</param>
	/// <param name="specificFinderName">The name of the SpecificFinder MethodInstance object.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="mode">The OperationMode object to read the entity instances.</param>
	/// <param name="readNow">true to read the data immediately; otherwise, the data is read on the first function call that requires a read.</param>
	IEntityInstance FindSpecific(Identity identity, string specificFinderName, ILobSystemInstance lobSystemInstance, OperationMode mode, bool readNow);

	/// <summary>Gets the filters for the default Finder object.</summary>
	/// <returns>The filter collection.</returns>
	IFilterCollection GetDefaultFinderFilters();

	/// <summary>Gets the EntityInstance objects selected with given filter values using the default Finder MethodInstance object.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the EntityInstance objects selected with given filter values using the Finder MethodInstance object with the given name.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="finderName">The name of the finder.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the EntityInstance objects selected with given filter values using the Finder MethodInstance object with the given name and the given OperationMode object.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="finderName">The name of the finder.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="mode">The OperationMode object to read the entity instances.</param>
	IEntityInstanceEnumerator FindFiltered(IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance, OperationMode mode);

	/// <summary>Enumerates identities.</summary>
	/// <returns>The enumerator to entity instances with minimal data.</returns>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator EnumerateIdentities(IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Enumerates the identities of a changed entity instance.</summary>
	/// <returns>The enumerator to entity instances with minimal data.</returns>
	/// <param name="timeStamp">A timestamp.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator EnumerateChangedIdentities(DateTime timeStamp, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Enumerates the identities of a deleted entity instance.</summary>
	/// <returns>The enumerator to entity instances with minimal data.</returns>
	/// <param name="timeStamp">A timestamp.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator EnumerateDeletedIdentities(DateTime timeStamp, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the EntityInstance objects that are associated with a given source EntityInstance object.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator FindAssociated(EntityInstanceCollection sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the EntityInstance objects that are associated with a given source entity instance and selected with given filter values.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	IEntityInstanceEnumerator FindAssociated(EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the entity instances that are associated with a given source entity instance with a given OperationMode object.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="mode">The operation mode to read the entity instances.</param>
	IEntityInstanceEnumerator FindAssociated(EntityInstanceCollection sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance, OperationMode mode);

	/// <summary>Gets the EntityInstance objects that are associated with a given source EntityInstance object selected with given filter values and with a given OperationMode object.</summary>
	/// <returns>An enumerator to the entity instances.</returns>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	/// <param name="mode">operation mode to read the entity instances.</param>
	IEntityInstanceEnumerator FindAssociated(EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode mode);

	/// <summary>Associates the given source entity instances with the given destination entity instance.</summary>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="destinationEntityInstance">The destination instance.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="lobSystemInstance">An LobSystem instance.</param>
	void Associate(EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance);

	/// <summary>Disassociates the given source entity instances from the given destination entity instance.</summary>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="destinationEntityInstance">The destination instance.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="lobSystemInstance">The LOB system instance.</param>
	void Disassociate(EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets all the association groups of this entity.</summary>
	/// <returns>All the association groups of this entity.</returns>
	INamedAssociationGroupDictionary GetAssociationGroups();

	/// <summary>Gets a group of entity instances given their identities by using the default OperationMode object and the BulkSpecificFinder Method Instance.</summary>
	/// <returns>A group of entity instances.</returns>
	/// <param name="identities">The set of identities to retrieve entity instances for.</param>
	/// <param name="lsi">The LobSystem instance to execute the bulk specific finder against.</param>
	IEntityInstanceEnumerator FindSpecificMultiple(IList<Identity> identities, ILobSystemInstance lsi);

	/// <summary>Gets a group of entity instances given their identities by using the default OperationMode object.</summary>
	/// <returns>A group of entity instances.</returns>
	/// <param name="identities">The set of identities to retrieve entity instances for.</param>
	/// <param name="bulkSpecificFinderName">The name of the BulkSpecificFinder MethodInstance to execute.</param>
	/// <param name="lsi">The LobSystem instance to execute the BulkSpecificFinder MethodInstance against.</param>
	IEntityInstanceEnumerator FindSpecificMultiple(IList<Identity> identities, string bulkSpecificFinderName, ILobSystemInstance lsi);

	/// <summary>Gets a group of entity instances given their identities.</summary>
	/// <returns>A group of entity instances.</returns>
	/// <param name="identities">The set of identities to retrieve entity instances for.</param>
	/// <param name="bulkSpecificFinderName">The name of the BulkSpecificFinder MethodInstance object to execute.</param>
	/// <param name="lsi">The LobSystem instance to execute the BulkSpecificFinder MethodInstance object against.</param>
	/// <param name="mode">The OperationMode object to use when executing the BulkSpecificFinder MethodInstance object.</param>
	IEntityInstanceEnumerator FindSpecificMultiple(IList<Identity> identities, string bulkSpecificFinderName, ILobSystemInstance lsi, OperationMode mode);

	/// <summary>Gets pairs of source identities and destination identity for existing associated entity instances with the default OperationMode object and the default filters.</summary>
	/// <returns>The pairs of source identities and destination identity.</returns>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="associatedIdEnumerator">The associated IdEnumerator method to use.</param>
	/// <param name="lsi">The LobSystem instance to use.</param>
	IAssociatedIdSetEnumerator BulkEnumerateAssociatedIds(EntityInstanceCollection sourceEntityInstances, IAssociation associatedIdEnumerator, ILobSystemInstance lsi);

	/// <summary>Gets pairs of source identities and destination identity for existing associated entity instances with the default OperationMode object and the specified filter collection.</summary>
	/// <returns>Pairs of source identities and destination identity.</returns>
	/// <param name="sourceEntityInstances">The source instances.</param>
	/// <param name="associatedIdEnumerator">The associated IdEnumerator method to use.</param>
	/// <param name="filters">The filters to use.</param>
	/// <param name="lsi">The LobSystem instance to use.</param>
	IAssociatedIdSetEnumerator BulkEnumerateAssociatedIds(EntityInstanceCollection sourceEntityInstances, IAssociation associatedIdEnumerator, IFilterCollection filters, ILobSystemInstance lsi);

	/// <summary>Gets the entity instances that are associated to the given source entity instances.</summary>
	/// <returns>The entity instances that are associated to the given source entity instances.</returns>
	/// <param name="sourceEntityInstances">The source entity instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="lobSystemInstance">The LobSystem instance.</param>
	IEntityInstanceEnumerator FindAssociatedMultiple(IList<EntityInstanceCollection> sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the entity instances that are associated to the given source entity instances by applying a specified filter collection.</summary>
	/// <returns>The entity instances that are associated to the given source entity instances.</returns>
	/// <param name="sourceEntityInstances">The source entity instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LobSystem instance.</param>
	IEntityInstanceEnumerator FindAssociatedMultiple(IList<EntityInstanceCollection> sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);

	/// <summary>Gets the entity instances that are associated to the given source entity instances by using a specified OperationMode object.</summary>
	/// <returns>The entity instances that are associated to the given source entity instances.</returns>
	/// <param name="sourceEntityInstances">The source entity instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="lobSystemInstance">The LobSystem instance.</param>
	/// <param name="mode">The OperationMode object to read the entity instances.</param>
	IEntityInstanceEnumerator FindAssociatedMultiple(IList<EntityInstanceCollection> sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance, OperationMode mode);

	/// <summary>Gets the entity instances that are associated to the given source entity instances by applying a specified filter collection and using a specified OperationMode object.</summary>
	/// <returns>The entity instances that are associated to the given source entity instances.</returns>
	/// <param name="sourceEntityInstances">The source entity instances.</param>
	/// <param name="association">The association to use.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The LobSystem instance.</param>
	/// <param name="mode">The OperationMode object to read the entity instances.</param>
	IEntityInstanceEnumerator FindAssociatedMultiple(IList<EntityInstanceCollection> sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode mode);

	/// <summary>Enumerates the given identities.</summary>
	/// <returns>An enumerator.</returns>
	/// <param name="identities">The given identities.</param>
	/// <param name="lobSystemInstance">The LobSystem instance.</param>
	IEntityInstanceEnumerator BulkEnumerateIdentities(IList<Identity> identities, ILobSystemInstance lobSystemInstance);

	/// <summary>Executes a scalar MethodInstance object with the given name, filters values, and the given LobSystemInstance object, and returns the result.</summary>
	/// <returns>The result object.</returns>
	/// <param name="methodInstanceName">Name of the method instance.</param>
	/// <param name="filterCollection">The filters to apply.</param>
	/// <param name="lobSystemInstance">The given LobSystemInstance object.</param>
	object ExecuteScalar(string methodInstanceName, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance);
}
