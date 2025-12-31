using System;
using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines properties and methods that support a data class, which represents the base class of all entities.</summary>
public interface IDataClass : IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct
{
	/// <summary>Gets the version of this entity.</summary>
	/// <returns>The version of this entity.</returns>
	Version Version { get; }

	/// <summary>Gets the namespace of this data class.</summary>
	/// <returns>The namespace of this data class.</returns>
	string Namespace { get; }

	/// <summary>Gets the catalog this data class is coming from.</summary>
	/// <returns>The catalog this data class is coming from.</returns>
	IMetadataCatalog Catalog { get; }

	/// <summary>Executes the given method instance against a given LobSystem instance.</summary>
	/// <returns>The value of the method.</returns>
	/// <param name="methodInstanceToExecute">The method instance to execute.</param>
	/// <param name="lobSystemInstance">The given LobSystem instance.</param>
	object Execute(IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance);

	/// <summary>Executes the given method instance against a given LobSystem instance with the given parameters.</summary>
	/// <returns>The value of the method.</returns>
	/// <param name="methodInstanceToExecute">The method instance to execute.</param>
	/// <param name="lobSystemInstance">The given LobSystem instance.</param>
	/// <param name="overrideArgs">The override arguments array.</param>
	object Execute(IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance, ref object[] overrideArgs);

	/// <summary>Gets the LobSystem of this data class.</summary>
	/// <returns>The LobSystem of this data class.</returns>
	ILobSystem GetLobSystem();

	/// <summary>Gets the methods of this data class.</summary>
	INamedMethodDictionary GetMethods();

	/// <summary>Gets the method instances of this data class.</summary>
	/// <returns>The method instances of this data class.</returns>
	INamedMethodInstanceDictionary GetMethodInstances();

	/// <summary>Gets the method instances of this data class with the given stereotype.</summary>
	/// <returns>The method instances of this data class with the given stereotype.</returns>
	/// <param name="stereotype">The stereotype of method instances to return.</param>
	INamedMethodInstanceDictionary GetMethodInstances(MethodInstanceType stereotype);

	/// <summary>Gets the method instance with this name with the given stereotype.</summary>
	/// <returns>The method instance.</returns>
	/// <param name="name">The name of the method instance.</param>
	/// <param name="stereotype">The stereotype of method instance to return.</param>
	IMethodInstance GetMethodInstance(string name, MethodInstanceType stereotype);

	INamedActionDictionary GetActions();

	bool ContainsDefaultAction();

	IAction GetDefaultAction();
}
