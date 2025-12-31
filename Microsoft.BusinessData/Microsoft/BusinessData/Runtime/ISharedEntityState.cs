using System.Collections.Generic;
using System.Data;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the shared external content type state information for an external content type's instances.</summary>
public interface ISharedEntityState
{
	/// <summary>Gets the target external content type for the external content type instance.</summary>
	/// <returns>An external content type object that represents the target entity for the external content type instance.</returns>
	IEntity TargetEntity { get; }

	/// <summary>Gets the root type descriptor of the external content type instance.</summary>
	/// <returns>A TypeDescriptor object representing the type of the instance.</returns>
	ITypeDescriptor RootTypeDescriptor { get; }

	/// <summary>Gets the parameter of the root type descriptor of the external content type instance.</summary>
	/// <returns>A Parameter object representing the parameter of the instance.</returns>
	IParameter RootTypeDescriptorParameter { get; }

	/// <summary>Gets a list of type descriptors of the members contained in the external content type.</summary>
	/// <returns>A dictionary of type descriptors of the members in the external content type.</returns>
	IDictionary<string, ITypeDescriptorCollection> MemberTypeDescriptorDictionary { get; }

	/// <summary>Gets a list of members that are contained in the external content type.</summary>
	/// <returns>A dictionary of members in the external content type.</returns>
	IDictionary<string, object> MemberRendererDictionary { get; }

	/// <summary>Gets the type descriptors contained in the instances.</summary>
	/// <returns>The collection of the child type descriptors.</returns>
	ITypeDescriptorCollection ChildTypeDescriptors { get; }

	/// <summary>Gets the external system object of the external content type instances.</summary>
	/// <returns>An external system object representing the external system of the external content type instances.</returns>
	ILobSystem LobSystem { get; }

	/// <summary>Gets the external system instance of the external content type instances.</summary>
	/// <returns>An external system object representing the external system instance of the external content type instances.</returns>
	ILobSystemInstance LobSystemInstance { get; }

	/// <summary>Gets the shared entity state information as a DataTable object.</summary>
	/// <returns>A DataTable object containing the shared external content type state information.</returns>
	DataTable DataTableForm { get; }

	/// <summary>Gets the type descriptors for the identifiers in the target external content type for the external content type instance.</summary>
	/// <returns>A list of identifier type descriptors.</returns>
	IEnumerator<ITypeDescriptor> TargetEntityIdentifierTypeDescriptors { get; }
}
