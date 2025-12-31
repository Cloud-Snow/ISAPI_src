using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>Represents the persistent and unique identity of entity instances.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Identifier : MetadataObject
{
	internal const string EntityIdFieldName = "entityId";

	internal const string IdentifierTypeFieldName = "identifierType";

	internal const string OrdinalNumberFieldName = "ordinalNumber";

	private static IIdentifierMaterializer identifierMaterializer = MaterializerFactory.CreateIdentifierMaterializer();

	private static IEntityMaterializer entityMaterializer = MaterializerFactory.CreateEntityMaterializer();

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private Type identifierType;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private byte ordinalNumber;

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	private uint entityId;

	/// <summary>Gets the data type of the identifier.</summary>
	/// <returns>A data type.</returns>
	public Type IdentifierType => identifierType;

	/// <summary>Gets the ordinal number of the identifier in case of composite keys.</summary>
	/// <returns>A byte.</returns>
	public byte OrdinalNumber => ordinalNumber;

	internal Identifier()
	{
		Initialize();
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Identifier" /> object given its ID.</summary>
	/// <returns>An Identifier object.</returns>
	/// <param name="metadataObjectId"> The ID of the Identifier object.</param>
	public static Identifier GetById(uint metadataObjectId)
	{
		PortalLog.EnterFunctionTag(925986918u, ULSCat.msoulscat_SPS_BusinessData, "Identifier.GetById");
		Identifier result = (Identifier)identifierMaterializer.GetById(metadataObjectId);
		PortalLog.LeaveFunctionTag(925986919u, ULSCat.msoulscat_SPS_BusinessData, "Identifier.GetById");
		return result;
	}

	/// <summary>Gets the Entity object associated with the identifier.</summary>
	public Entity GetEntity()
	{
		PortalLog.EnterFunctionTag(925986920u, ULSCat.msoulscat_SPS_BusinessData, "Identifier.GetEntity");
		Entity result = (Entity)entityMaterializer.GetById(entityId);
		PortalLog.LeaveFunctionTag(925986921u, ULSCat.msoulscat_SPS_BusinessData, "Identifier.GetEntity");
		return result;
	}

	/// <summary>Initializes the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Identifier" /> object.</summary>
	protected new void Initialize()
	{
		entityId = 0u;
		identifierType = null;
		ordinalNumber = 0;
	}
}
