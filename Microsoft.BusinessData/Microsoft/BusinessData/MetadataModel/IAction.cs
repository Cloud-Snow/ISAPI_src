using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines methods and properties on an action.</summary>
public interface IAction : IMetadataObject, IMetadataStruct
{
	/// <summary>Gets the position of the action.</summary>
	/// <returns>The number that represents the position of the action.</returns>
	byte Position { get; }

	/// <summary>Gets a Boolean value that indicates if a new window is opened for the action.</summary>
	/// <returns>true if opened; otherwise, false.</returns>
	bool IsOpenedInNewWindow { get; }

	/// <summary>Gets the URL to go to when the action is clicked.</summary>
	/// <returns>The URL string.</returns>
	string Url { get; }

	/// <summary>Gets a URL to the image that represents the action.</summary>
	/// <returns>A string representing the image associated with the action.</returns>
	string ImageUrl { get; }

	IDataClass GetDataClass();

	/// <summary>Returns the parameters of this action.</summary>
	/// <returns>The collection of action parameters.</returns>
	INamedActionParameterDictionary GetActionParameters();

	string GetParameterizedUrl(IInstance instance);

	bool DoesWorkWith(IView view);
}
