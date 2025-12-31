using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides descriptive information about a parameter in a parameter list to the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutProviderInit" /> event of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public sealed class ParameterOutProperty
{
	private string parameterName;

	private string parameterDisplayName;

	private string description;

	/// <summary>Gets or sets the name of a parameter provided by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutProviderInit" /> event occurs.</summary>
	/// <returns>The name of the parameter. The ParameterName property is a unique identifier for a parameter. It is displayed in the user interface if the <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.ParameterOutProperty.ParameterDisplayName" /> is not given.</returns>
	public string ParameterName
	{
		get
		{
			return parameterName;
		}
		set
		{
			parameterName = value;
		}
	}

	/// <summary>Gets or sets the display name of a parameter provided by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutProviderInit" /> event occurs.</summary>
	/// <returns>The display name of the parameter. The ParameterDisplayName property is an optional value for a parameter.</returns>
	public string ParameterDisplayName
	{
		get
		{
			return parameterDisplayName;
		}
		set
		{
			parameterDisplayName = value;
		}
	}

	/// <summary>Gets or sets the description of a parameter provided by a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" />class that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutProviderInit" /> event occurs.</summary>
	/// <returns>The description of a provided parameter.</returns>
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ParameterOutProperty" /> class.</summary>
	public ParameterOutProperty()
	{
	}
}
