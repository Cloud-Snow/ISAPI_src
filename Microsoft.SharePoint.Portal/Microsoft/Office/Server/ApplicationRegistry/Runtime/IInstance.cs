using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents an instance in the Business Data Catalog. This class is reserved for future use.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IInstance
{
	/// <summary>Gets the data class (entity) that this object is an instance of.</summary>
	/// <returns>A DataClass object representing the entity this is an instance of.</returns>
	DataClass DataClass { get; }

	/// <summary>Gets the root type descriptor of the instance.</summary>
	/// <returns>A TypeDescriptor object representing the type of the entity instance.</returns>
	TypeDescriptor TypeDescriptor { get; }

	/// <summary>Gets the native data adapter object returned by the back-end business application.</summary>
	/// <returns>An object representing the native adapter object returned by the back-end business application.</returns>
	object AdapterObject { get; }

	/// <summary>Gets the value of a field in the instance.</summary>
	/// <returns>A Field object that represents the value of the specified field.</returns>
	/// <param name="fieldName">The name of a field.</param>
	object this[string fieldName] { get; }

	/// <summary>Gets the value of a field in the instance.</summary>
	/// <returns>A Field object that represents the value of the specified field.</returns>
	/// <param name="field">A Field object.</param>
	object this[Field field] { get; }

	/// <summary>Gets the schema of the current view of the instance.</summary>
	/// <returns>A View object representing the schema of the current view of the instance.</returns>
	View ViewDefinition { get; }

	/// <summary>Executes a specified method instance on the entity instance.</summary>
	/// <returns>An object containing the result set from the back-end business application.</returns>
	/// <param name="methodToExecute">The MethodInstance object to execute.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object of this method.</param>
	object Execute(MethodInstance methodToExecute, LobSystemInstance lobSystemInstance);

	/// <summary>Overrides some or all of the arguments in the back-end method and executes it in the back-end application.</summary>
	/// <returns>An object that represents the entity instances returned by the back-end method.</returns>
	/// <param name="methodToExecute">The MethodInstance object to execute on the entity instance.</param>
	/// <param name="lobSystemInstance">The LobSystemInstance object that this entity belongs to.</param>
	/// <param name="overrideArgs">An array of objects containing the arguments to override before executing the method.</param>
	object Execute(MethodInstance methodToExecute, LobSystemInstance lobSystemInstance, ref object[] overrideArgs);
}
