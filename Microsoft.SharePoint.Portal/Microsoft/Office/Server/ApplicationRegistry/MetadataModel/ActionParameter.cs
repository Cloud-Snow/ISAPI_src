using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Defines the parameters the action URL accepts.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ActionParameter : MetadataObject
{
	internal const string IndexFieldName = "index";

	internal const string ActionIdFieldName = "actionId";

	private static IActionParameterMaterializer actionParameterMaterializer = MaterializerFactory.CreateActionParameterMaterializer();

	private static IActionMaterializer actionMaterializer = MaterializerFactory.CreateActionMaterializer();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private byte index;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint actionId;

	/// <summary>Gets or sets a value indicating the index of the placeholder (or "format item") in the URL to which this parameter corresponds.</summary>
	/// <returns>A byte indicating the index.</returns>
	public byte Index => index;

	internal ActionParameter()
	{
		Initialize();
	}

	/// <summary>Gets the Action object associated with the ActionParameter object.</summary>
	/// <returns>An Action object.</returns>
	public Action GetAction()
	{
		return (Action)actionMaterializer.GetById(actionId);
	}

	/// <summary>Gets an ActionParameter object given its ID.</summary>
	/// <returns>An ActionParameter object.</returns>
	/// <param name="metadataObjectId">The ID of the ActionParameter object.</param>
	public static ActionParameter GetById(uint metadataObjectId)
	{
		return (ActionParameter)actionParameterMaterializer.GetById(metadataObjectId);
	}

	/// <summary>Initializes an ActionParameter object.</summary>
	protected new void Initialize()
	{
		index = 0;
		actionId = 0u;
	}
}
