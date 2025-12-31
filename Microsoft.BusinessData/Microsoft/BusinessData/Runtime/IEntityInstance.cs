using System.Data;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines methods and properties to handle an instance of an external content type.</summary>
public interface IEntityInstance : IInstance, IFieldValueDictionary
{
	/// <summary>Gets the external content type  of this external content type instance.</summary>
	/// <returns>The external content type of this external content type instance.</returns>
	IEntity Entity { get; }

	/// <summary>Gets the operation mode that this external content type instance is working in.</summary>
	/// <returns>The operation mode.</returns>
	OperationMode InstanceOperationMode { get; }

	/// <summary>Gets the Lob system instance that this external content type instance is coming from.</summary>
	/// <returns>The Lob system instance.</returns>
	ILobSystemInstance LobSystemInstance { get; }

	/// <summary>Gets the external content type instance as a DataTable object with a single row of data containing the fields in the external content type  instance.</summary>
	/// <returns>A <see cref="T:System.Data.DataTable" /> object with one data row.</returns>
	DataTable EntityAsDataTable { get; }

	/// <summary>Exposes the external content type  instance as a DataTable object with formatting of the complex fields in the external content type  instance.</summary>
	/// <returns>A DataTable object.</returns>
	DataTable EntityAsFormattedDataTable { get; }

	/// <summary>Gets the specific finder that has a view that is the closest superset of this external content type instance's view.</summary>
	/// <returns>The specific finder.</returns>
	string RelatedSpecificFinderName { get; }

	/// <summary>Invokes the delete method for this external content type instance.</summary>
	void Delete();

	/// <summary>Invokes closest update method of this external content type instance.</summary>
	void Update();

	/// <summary>Gets the identity of this external content type instance.</summary>
	/// <returns>The identity of this external content type instance.</returns>
	Identity GetIdentity();

	/// <summary>Gets the value of the specified field after applying complex formatting.</summary>
	/// <returns>An object that represents the flattened complex structure.</returns>
	/// <param name="field">A Field object in the external content type instance that represents a complex structure.</param>
	object GetFormatted(IField field);

	/// <summary>Gets the value of the field with the specified name after applying complex formatting. </summary>
	/// <returns>An object that represents the flattened complex structure.</returns>
	/// <param name="fieldName">The name of a Field object in the external content type instance that represents a complex structure.</param>
	object GetFormatted(string fieldName);

	/// <summary>Associates this external content type instance with the given external content type instance using the given association.</summary>
	/// <param name="instance">The other external content type instance.</param>
	/// <param name="association">The association.</param>
	void Associate(IEntityInstance instance, IAssociation association);

	/// <summary>Disassociates this external content type instance from the given external content type instance using the given association.</summary>
	/// <param name="instance">The given external content type instance.</param>
	/// <param name="association">The given association.</param>
	void Disassociate(IEntityInstance instance, IAssociation association);

	/// <summary>Associates this external content type instance with the given external content type instances using the given association.</summary>
	/// <param name="instances">The other external content type instance.</param>
	/// <param name="association">The association.</param>
	void Associate(EntityInstanceCollection instances, IAssociation association);

	/// <summary>Disassociates this external content type instance from the given external content type instances using the given association.</summary>
	/// <param name="instances">The given collection of external content type instances.</param>
	/// <param name="association">The given association.</param>
	void Disassociate(EntityInstanceCollection instances, IAssociation association);

	/// <summary>Gets the identity of the external content type instance that is associated with this external content type instance.</summary>
	/// <returns>The identity of the external content type instance.</returns>
	/// <param name="association">The association.</param>
	/// <param name="entity">The type of the other external content type instance.</param>
	Identity GetAssociatedInstanceIdentity(IAssociation association, IEntity entity);

	/// <summary>Gets the associated external content type instance with the given association.</summary>
	/// <returns>The associated external content type instance.</returns>
	/// <param name="association">The given association.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association);

	/// <summary>Gets the associated external content type instance with the given association, using given operation mode.</summary>
	/// <returns>The associated external content type instance.</returns>
	/// <param name="association">The given association.</param>
	/// <param name="mode">The given operation mode.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association, OperationMode mode);

	/// <summary>Gets the associated external content type instance with the given association, using given filters.</summary>
	/// <returns>The associated external content type instance.</returns>
	/// <param name="association">The given association.</param>
	/// <param name="filters">The given filters.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association, IFilterCollection filters);

	/// <summary>Gets the associated external content type instance with the given association, using given operation mode and filters.</summary>
	/// <returns>The associated external content type instance.</returns>
	/// <param name="association">The given association.</param>
	/// <param name="filters">The given filters.</param>
	/// <param name="mode">The given operation mode.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(IAssociation association, IFilterCollection filters, OperationMode mode);

	/// <summary>Gets the security descriptor for this external content type instance.</summary>
	/// <returns>The security descriptor.</returns>
	byte[] GetSecurityDescriptor();

	/// <summary>Gets an external content type instance of the specified view (invokes the named specific finder with the identity of the current instance).</summary>
	/// <returns>An external content type instance of the specified view.</returns>
	/// <param name="specificFinderName">The name of the view or the specific finder to execute.</param>
	IEntityInstance SwitchView(string specificFinderName);

	/// <summary>Gets an external content type instance of the specified view (invokes the named specific finder with the identity of the current instance).</summary>
	/// <returns>An external content type instance of the specified view.</returns>
	/// <param name="specificFinderName">The name of the view or specific finder to execute.</param>
	/// <param name="readNow">If true the new instance will be read immediately; otherwise, it will be read when data is required.</param>
	IEntityInstance SwitchView(string specificFinderName, bool readNow);
}
