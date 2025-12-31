using System;
using Microsoft.BusinessData.Infrastructure.Collections;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an execution context that is used to pass a property bag of information from the client application to the connector, bypassing the dispatcher.</summary>
public interface IExecutionContext : IDisposable
{
	/// <summary>Retrieves a collection of methods executed in this context.</summary>
	/// <returns>The collection of methods executed in this context.</returns>
	IReadOnlyCollection<IExecutionInfo> ExecutedMethods { get; }

	/// <summary>Gets or sets properties in this property bag, which will be accessible to the connector. This allows for the passing information that is not part of a method, like ExecutionPriority.</summary>
	/// <returns>An item in the property bag.</returns>
	/// <param name="propertyName">The property name.</param>
	object this[string propertyName] { get; set; }

	/// <summary>Represents an event that is triggered just before a method is executed.</summary>
	event ExecutionEventHandler MethodExecuting;

	/// <summary>Represents an event that is triggered just after a method is executed.</summary>
	event ExecutionEventHandler MethodExecuted;

	/// <summary>Determines whether the given property exists in the property bag.</summary>
	/// <returns>true if the property exists in the property bag; otherwise, false.</returns>
	/// <param name="propertyName">The property name.</param>
	bool IsPropertyDefined(string propertyName);

	/// <summary>Removes the property from the property bag.</summary>
	/// <returns>true if the property is removed from the bag; otherwise, false.</returns>
	/// <param name="propertyName">The property name.</param>
	bool UndefineProperty(string propertyName);

	/// <summary>Marks a property as managed, in which case, it will be disposed when the context is disposed.</summary>
	/// <param name="propertyName">The property name.</param>
	void ManageProperty(string propertyName);

	/// <summary>Marks a property as unmanaged.</summary>
	/// <param name="propertyName">The property name.</param>
	void UnManageProperty(string propertyName);

	/// <summary>Determines whether a property is managed.</summary>
	/// <returns>true if the property is managed; otherwise, false.</returns>
	/// <param name="propertyName">The property name.</param>
	bool IsManagedProperty(string propertyName);
}
