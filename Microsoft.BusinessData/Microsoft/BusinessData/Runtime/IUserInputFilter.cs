using System;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a filter with one or more values that can be set.</summary>
public interface IUserInputFilter : IFilter
{
	/// <summary>Gets the number of values for this filter.</summary>
	/// <returns>The number of values for this filter.</returns>
	int ValueCount { get; }

	/// <summary>Gets or sets value of the filter at the given index.</summary>
	/// <returns>The value of the filter at the given index.</returns>
	/// <param name="valueIndex">The given index.</param>
	object this[int valueIndex] { get; set; }

	/// <summary>Returns the type of the value at the given index.</summary>
	/// <returns>The type of the value at the given index.</returns>
	Type GetValueType();
}
