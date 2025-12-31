using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an exception that is thrown when a dependent operation fails.</summary>
[Serializable]
public sealed class OperationDependencyFailedException : RuntimeException
{
	private int operationId;

	/// <summary>Gets an integer that represents the identifier (ID) of the operation.</summary>
	/// <returns>An integer that represents the ID of the operation.</returns>
	public int OperationId => operationId;

	/// <summary>Constructs a new instance of the class.</summary>
	public OperationDependencyFailedException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public OperationDependencyFailedException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public OperationDependencyFailedException(string message, Exception inner)
		: base(message, inner)
	{
	}

	private OperationDependencyFailedException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		operationId = info.GetInt32("operationId");
	}

	/// <summary>Gets the object data.</summary>
	/// <param name="info">The serialization information about the requested data.</param>
	/// <param name="context">The streaming context of the requested data.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.AddValue("operationId", operationId);
	}

	/// <summary>Constructs a new instance of the class by using a message, the inner exception, and the current operation object.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="operation">The current operation object.</param>
	public OperationDependencyFailedException(string message, Exception inner, IOperation operation)
		: base(message, inner)
	{
		if (operation != null)
		{
			operationId = operation.Id;
		}
	}
}
