namespace Microsoft.SharePoint;

internal class SPStandardRoleInformation
{
	internal const string STANDARD_EDITOR_ROLE_DEFINITION_NAME = "StandardEditorRoleDefinitionId";

	internal const string STANDARD_READER_ROLE_DEFINITION_NAME = "StandardReaderRoleDefinitionId";

	private SPWeb web;

	private bool initialized;

	private SPRoleDefinition owner;

	private SPRoleDefinition reader;

	private SPRoleDefinition editor;

	private bool webIsAccessible;

	internal bool HasStandardRoles
	{
		get
		{
			InitializeStandardRoleDefinitions();
			if (Reader == null)
			{
				return Editor != null;
			}
			return true;
		}
	}

	internal SPRoleDefinition Reader
	{
		get
		{
			InitializeStandardRoleDefinitions();
			return reader;
		}
	}

	internal SPRoleDefinition Editor
	{
		get
		{
			InitializeStandardRoleDefinitions();
			return editor;
		}
	}

	internal SPRoleDefinition Owner
	{
		get
		{
			InitializeStandardRoleDefinitions();
			return owner;
		}
	}

	private SPStandardRoleInformation(SPWeb web)
	{
		this.web = web;
		webIsAccessible = this.web.DoesUserHavePermissions(SPBasePermissions.Open | SPBasePermissions.EnumeratePermissions);
	}

	internal static SPStandardRoleInformation GetStandardRoleDefinitions(SPWeb web)
	{
		return new SPStandardRoleInformation(web);
	}

	private static SPRoleDefinition GetByTypeNoThrow(SPRoleDefinitionCollection roles, SPRoleType roleType)
	{
		SPRoleDefinition result = null;
		foreach (SPRoleDefinition role in roles)
		{
			if (role != null && role.Type == roleType)
			{
				result = role;
				break;
			}
		}
		return result;
	}

	private void InitializeStandardRoleDefinition(string overridingProperty, SPRoleType fallbackRoleType, out SPRoleDefinition role)
	{
		role = null;
		if (webIsAccessible)
		{
			SPRoleDefinitionCollection roleDefinitions = web.RoleDefinitions;
			if (!string.IsNullOrEmpty(overridingProperty) && web.AllProperties.ContainsKey(overridingProperty))
			{
				int id = (int)web.AllProperties[overridingProperty];
				role = roleDefinitions.GetByIdNoThrow(id);
				_ = role;
			}
			if (role == null)
			{
				role = GetByTypeNoThrow(roleDefinitions, fallbackRoleType);
			}
		}
	}

	private void InitializeStandardRoleDefinitions()
	{
		if (!initialized)
		{
			InitializeStandardRoleDefinition("StandardReaderRoleDefinitionId", SPRoleType.Reader, out reader);
			InitializeStandardRoleDefinition("StandardEditorRoleDefinitionId", SPRoleType.Contributor, out editor);
			InitializeStandardRoleDefinition(null, SPRoleType.Administrator, out owner);
			initialized = true;
		}
	}
}
