namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines the parameters that the action URL accepts.</summary>
public interface IActionParameter : IMetadataObject, IMetadataStruct
{
	/// <summary>Gets the index of the parameter.</summary>
	/// <returns>A number that represents the index.</returns>
	byte Index { get; }

	/// <summary>Gets the action object that is associated with the <see cref="T:Microsoft.BusinessData.MetadataModel.IActionParameter" /> object.</summary>
	/// <returns>An action object.</returns>
	IAction GetAction();
}
