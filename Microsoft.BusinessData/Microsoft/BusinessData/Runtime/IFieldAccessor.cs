namespace Microsoft.BusinessData.Runtime;

/// <summary>Provides functionality that allows the Business Data Connectivity (BDC) service runtime to get and set the object's field value.</summary>
public interface IFieldAccessor
{
	/// <summary>Retrieves the value of the field.</summary>
	/// <returns>The value of the field.</returns>
	/// <param name="fieldName">The name of the field.</param>
	object GetFieldValue(string fieldName);

	/// <summary>Sets the value of the field.</summary>
	/// <param name="fieldName">The name of the field.</param>
	/// <param name="fieldValue">The value of the field.</param>
	void SetFieldValue(string fieldName, object fieldValue);
}
