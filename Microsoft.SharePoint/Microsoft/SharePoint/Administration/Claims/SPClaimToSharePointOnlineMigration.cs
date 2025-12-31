using System;
using System.Security.Principal;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration.Claims;

public sealed class SPClaimToSharePointOnlineMigration : SPFormsClaimMigration
{
	private const string AllUsersRolePrefix = "SPO-GRID-ALL-USERS";

	private new SPClaimToSharePointOnlineMigrationConfiguration Configuration => base.Configuration as SPClaimToSharePointOnlineMigrationConfiguration;

	protected override bool UseUserKey => true;

	public SPClaimToSharePointOnlineMigration(SPClaimToSharePointOnlineMigrationConfiguration configuration)
		: base(configuration)
	{
	}

	public override bool IntializaForWebApplication(SPWebApplication webApplication)
	{
		if (null == webApplication)
		{
			ULS.SendTraceTag(6943873u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The webApplication is null.");
			throw new ArgumentNullException("webApplication");
		}
		bool flag = true;
		if (!webApplication.UseClaimsAuthentication)
		{
			ULS.SendTraceTag(5325982u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "WebApplication is not in claims mode. SPWebApplicaiton: '{0}'.", webApplication.Id);
			flag = false;
		}
		else
		{
			ULS.SendTraceTag(5325983u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "Successfully intialized for migration of web applicaiton. WebApplication: '{0}'.", webApplication.Id);
			flag = true;
			base.WebApplication = webApplication;
		}
		return flag;
	}

	protected override bool IsAlreadyMigrated(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943874u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943875u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		bool result = false;
		if (IsFormsClaimsUser(context, entity) || IsFormsClaimsRole(context, entity))
		{
			result = true;
		}
		return result;
	}

	protected override bool IsEntitySupportedForMigration(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943876u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943877u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		return false;
	}

	protected override bool IsMappedEntity(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943878u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943879u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		bool flag = false;
		if (!IsWindowsClaimsEntity(entity))
		{
			return false;
		}
		return base.IsMappedEntity(context, entity);
	}

	protected override SPMigrateEntityCallbackResult ConvertSupportedEntity(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		SPMigrateEntityCallbackResult result = SPMigrateEntityCallbackResult.Failure;
		ULS.SendTraceTag(5895395u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Called ConvertSupportedEntity which isn't supported for online migration. {0}.", entity.LogString());
		return result;
	}

	private SPMigrateEntityCallbackResult ConvertWindowsUserToMappedValue(SPClaimMigrationContext context, SPMigrationMappingData mappedValues, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943880u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943881u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		if (mappedValues == null)
		{
			throw new ArgumentNullException("mappedValues");
		}
		if (!IsWindowsClaimsUser(entity))
		{
			throw new ArgumentException(null, "entity");
		}
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		if (entity.NameClaim == null)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5895424u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Cannot decode entity name claim so failing. {0}.", entity.LogString());
		}
		else if (entity.IncludesKey && entity.KeyClaim == null)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5895425u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Cannot decode entity key claim so failing. {0}.", entity.LogString());
		}
		else
		{
			SPClaim sPClaim = new SPClaim(SPFormsClaimProvider.FormsUserClaimType, mappedValues.MigratedName, SPFormsClaimProvider.FormsUserClaimValueType, FormsUserOriginalIssuer);
			entity.MigratedName = sPClaim.ToEncodedString();
			if (entity.IncludesKey)
			{
				SPClaim sPClaim2 = new SPClaim(SPClaimTypes.ProviderUserKey, mappedValues.MigratedKey, "http://www.w3.org/2001/XMLSchema#string", FormsUserOriginalIssuer);
				string user = SPClaimEncodingManager.EncodeClaimIntoFormsSuffix(sPClaim2.ClaimType, sPClaim2.Value, sPClaim2.ValueType, sPClaim2.OriginalIssuer);
				entity.MigratedKey = SPUtility.FormatAccountName("i", user);
			}
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Success;
			ULS.SendTraceTag(5325984u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "Successfully migrated windows claim user to sharepoint online user. {0}, {1}.", entity.LogString(), mappedValues.LogString());
		}
		return sPMigrateEntityCallbackResult;
	}

	private SPMigrateEntityCallbackResult ConvertWindowsSecurityGroupToMappedValue(SPClaimMigrationContext context, SPMigrationMappingData mappedValues, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943882u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943883u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		if (mappedValues == null)
		{
			throw new ArgumentNullException("mappedValues");
		}
		if (!IsWindowsClaimsSecurityGroup(entity))
		{
			throw new ArgumentException(null, "entity");
		}
		SPMigrateEntityCallbackResult result = SPMigrateEntityCallbackResult.Failure;
		if (entity.NameClaim == null)
		{
			result = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5895426u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Cannot decode entity name claim so failing. {0}.", entity.LogString());
		}
		else if (entity.IncludesKey && entity.KeyClaim == null)
		{
			result = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5895427u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Cannot decode entity key claim so failing. {0}.", entity.LogString());
		}
		else
		{
			bool flag = true;
			try
			{
				new SecurityIdentifier(mappedValues.MigratedName);
				if (mappedValues.IncludesKey)
				{
					new SecurityIdentifier(mappedValues.MigratedKey);
				}
			}
			catch (Exception)
			{
				ULS.SendTraceTag(5325985u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Migration data for security group does not appear to be valid. {0}, {1}.", entity.LogString(), mappedValues.LogString());
				flag = false;
				result = SPMigrateEntityCallbackResult.Failure;
			}
			if (flag)
			{
				SPClaim sPClaim = new SPClaim(SPFormsClaimProvider.FormsRoleClaimType, mappedValues.MigratedName, SPFormsClaimProvider.FormsRoleClaimValueType, FormsRoleOriginalIssuer);
				entity.MigratedName = sPClaim.ToEncodedString();
				if (entity.IncludesKey)
				{
					SPClaim sPClaim2 = new SPClaim(SPFormsClaimProvider.FormsRoleClaimType, mappedValues.MigratedKey, SPFormsClaimProvider.FormsRoleClaimValueType, FormsRoleOriginalIssuer);
					entity.MigratedKey = sPClaim2.ToEncodedString();
				}
				result = SPMigrateEntityCallbackResult.Success;
				ULS.SendTraceTag(5325986u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.VerboseEx, "Successfully migrated windows claim security group to sharepoint online role claim. {0}, {1}.", entity.LogString(), mappedValues.LogString());
			}
		}
		return result;
	}

	protected override SPMigrateEntityCallbackResult ConvertMappedEntity(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943884u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943885u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		SPMigrationMappingData mappingDataForEntity = Configuration.GetMappingDataForEntity(entity);
		if (mappingDataForEntity == null)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
			ULS.SendTraceTag(5325987u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Couldn't find mapping. {0}.", entity.LogString());
		}
		else if (entity.IncludesKey && entity.IncludesKey != mappingDataForEntity.IncludesKey)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5632028u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Entity has key data but migration data does not so can't migrate entity. {0}, {1}.", entity.LogString(), mappingDataForEntity.LogString());
		}
		else if (IsWindowsClaimsSecurityGroup(entity))
		{
			sPMigrateEntityCallbackResult = ConvertWindowsSecurityGroupToMappedValue(context, mappingDataForEntity, entity);
		}
		else if (IsWindowsClaimsUser(entity))
		{
			sPMigrateEntityCallbackResult = ConvertWindowsUserToMappedValue(context, mappingDataForEntity, entity);
		}
		else
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
			ULS.SendTraceTag(5326016u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Mapped entity is of unknown type so we did not migrate it. {0}.", entity.LogString());
		}
		return sPMigrateEntityCallbackResult;
	}

	protected override SPMigrateEntityCallbackResult ConvertAllUserClaim(SPClaimMigrationContext context, SPMigrationEntity entity)
	{
		if (context == null)
		{
			ULS.SendTraceTag(6943886u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The context is null.");
			throw new ArgumentNullException("context");
		}
		if (entity == null)
		{
			ULS.SendTraceTag(6943887u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "The entity is null.");
			throw new ArgumentNullException("entity");
		}
		SPMigrateEntityCallbackResult sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
		SPClaim sPClaim = SPAllUserClaimProvider.CreateIdentityProviderClaim(SPIdentityProviderTypes.Windows, null);
		if (entity.IncludesKey && entity.KeyClaim == null)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5326017u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Cannot decode entity key claim so failing. {0}.", entity.LogString());
		}
		else if (entity.Name == null)
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5326018u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Cannot decode entity name claim so failing. {0}.", entity.LogString());
		}
		else if (entity.IncludesKey && !entity.Name.Equals(entity.Key))
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.FailureCorruptEntityData;
			ULS.SendTraceTag(5326019u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Configuration is incorect as key and name don't match. {0}.", entity.LogString());
		}
		else if (SPAllUserClaimProvider.IsAuthenticatedUserClaim(entity.NameClaim))
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.AlreadyMigrated;
			ULS.SendTraceTag(5326020u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "All authenticated users stays as is. {0}.", entity.LogString());
		}
		else if (sPClaim.Equals(entity.NameClaim))
		{
			string role = SPUtility.FormatAccountName(Configuration.RoleProviderName, "SPO-GRID-ALL-USERS/" + Configuration.TenantId.ToString());
			SPClaim sPClaim2 = SPFormsClaimProvider.CreateRoleClaim(role);
			entity.MigratedName = sPClaim2.ToEncodedString();
			if (entity.IncludesKey)
			{
				entity.MigratedKey = entity.MigratedName;
			}
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Success;
			ULS.SendTraceTag(5895428u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Medium, "All authenticated windows users is being migrated to all authenticated tenant users. {0}.", entity.LogString());
		}
		else
		{
			sPMigrateEntityCallbackResult = SPMigrateEntityCallbackResult.Failure;
			ULS.SendTraceTag(5895429u, ULSCat.msoulscat_WSS_Migrate, ULSTraceLevel.Unexpected, "Unhandled all user claim. Not migrating. {0}.", entity.LogString());
		}
		return sPMigrateEntityCallbackResult;
	}
}
