using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an instance of a data class.</summary>
public interface IInstance : IFieldValueDictionary
{
	/// <summary>Gets the data class that this instance is coming from.</summary>
	/// <returns>The data class this instance is coming from.</returns>
	IDataClass DataClass { get; }

	/// <summary>Gets the root type descriptor of the adapter object that this instance has.</summary>
	/// <returns>The root type descriptor.</returns>
	ITypeDescriptor TypeDescriptor { get; }

	/// <summary>Gets the data of this instance.</summary>
	/// <returns>The data of this instance.</returns>
	object AdapterObject { get; }

	/// <summary>Invokes a method instance.</summary>
	/// <returns>The result of the execution.</returns>
	/// <param name="methodToExecute">The name of the method instance to execute.</param>
	object Execute(IMethodInstance methodToExecute);

	/// <summary>Invokes a method instance.</summary>
	/// <returns>The execution object.</returns>
	/// <param name="methodToExecute">The method instance to execute.</param>
	/// <param name="overrideArgs">The array of override arguments.</param>
	object Execute(IMethodInstance methodToExecute, ref object[] overrideArgs);

	/// <summary>Gets the streamable field of this instance with the given name.</summary>
	/// <returns>The streamable field.</returns>
	/// <param name="fieldName">The name of the field that contains streamable data.</param>
	IStreamableField GetStreamableField(string fieldName);

	/// <summary>Gets the descriptors for streamable fields of this instance.</summary>
	/// <returns>The streamable field descriptors.</returns>
	IStreamableFieldDescriptorCollection GetStreamableFields();

	string GetActionUrl(IAction action);
}
