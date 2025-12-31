namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines a method to close down the server stream for IEntityInstanceEnumerator.</summary>
public interface ICloseable
{
	/// <summary>Closes the server stream.</summary>
	void Close();
}
