using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents the operations that are performed on an entity.</summary>
public interface IEntityOperation : IOperation
{
	/// <summary>Retrieves the view of the operation.</summary>
	/// <returns>The view of the operation.</returns>
	IView View { get; }

	/// <summary>Retrieves the identity of the entity instance to which the operation applies.</summary>
	/// <returns>The identity of the entity instance.</returns>
	Identity Identity { get; }

	/// <summary>Returns the field values that contain the previous state of the operation.</summary>
	/// <returns>The field values containing the previous state of the operation.</returns>
	IEntityInstance GetPreviousState();

	/// <summary>Returns the field values containing the result of the operation.</summary>
	/// <returns>The field values containing the result of the operation.</returns>
	IEntityInstance GetResultingState();
}
