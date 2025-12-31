using System;
using System.Globalization;
using System.Security.Principal;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles.Migration;

internal class UserProfileApplicationMigrationEntity
{
	private string utf8EncodedSid;

	private string sddlEncodedSid;

	private string logValue;

	private SPMigrationEntity migrationEntity;

	private Exception migrationException;

	internal long RecordId { get; private set; }

	internal string Name { get; private set; }

	internal byte[] Sid { get; private set; }

	internal string SddlEncodedSid
	{
		get
		{
			if (sddlEncodedSid == null)
			{
				if (IsWindowsAccount && Sid != null && Sid.Length > 0)
				{
					try
					{
						SecurityIdentifier securityIdentifier = new SecurityIdentifier(Sid, 0);
						sddlEncodedSid = securityIdentifier.ToString().ToLowerInvariant();
					}
					catch (ArgumentException)
					{
					}
				}
				else
				{
					sddlEncodedSid = string.Empty;
				}
			}
			return sddlEncodedSid;
		}
	}

	internal string Utf8EncodedSid
	{
		get
		{
			if (utf8EncodedSid == null)
			{
				if (Sid != null && Sid.Length > 0)
				{
					UTF8Encoding uTF8Encoding = new UTF8Encoding();
					utf8EncodedSid = uTF8Encoding.GetString(Sid);
				}
				else
				{
					utf8EncodedSid = string.Empty;
				}
			}
			return utf8EncodedSid;
		}
	}

	internal Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType EntityType { get; private set; }

	internal SPMigrationEntity MigrationEntity
	{
		get
		{
			if (migrationEntity == null)
			{
				string text = null;
				if (EntityType == Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.User)
				{
					if (SPClaimProviderManager.IsEncodedClaim(Name))
					{
						text = Name;
					}
					else
					{
						SPClaim sPClaim = SPActiveDirectoryClaimProvider.CreateUserClaim(Name);
						text = sPClaim.ToEncodedString();
					}
					if (Sid == null || Sid.Length == 0)
					{
						migrationEntity = new SPMigrationEntity(text);
					}
					else if (string.IsNullOrEmpty(SddlEncodedSid))
					{
						migrationEntity = new SPMigrationEntity(text, Utf8EncodedSid);
					}
					else
					{
						string fullUserKeyFromUserSid = SPActiveDirectoryClaimProvider.GetFullUserKeyFromUserSid(SddlEncodedSid);
						migrationEntity = new SPMigrationEntity(text, fullUserKeyFromUserSid);
					}
				}
				else
				{
					if (EntityType != Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.SecurityGroup)
					{
						throw new NotSupportedException();
					}
					if (string.IsNullOrEmpty(SddlEncodedSid))
					{
						text = Utf8EncodedSid;
					}
					else
					{
						SPClaim sPClaim2 = SPActiveDirectoryClaimProvider.CreateSecurityGroupClaim(SddlEncodedSid);
						text = sPClaim2.ToEncodedString();
					}
					migrationEntity = new SPMigrationEntity(text, text);
				}
			}
			return migrationEntity;
		}
	}

	internal string MigratedName
	{
		get
		{
			if (migrationEntity == null)
			{
				return null;
			}
			return migrationEntity.MigratedName;
		}
	}

	internal string MigratedSid
	{
		get
		{
			if (migrationEntity == null)
			{
				return null;
			}
			return migrationEntity.MigratedKey;
		}
	}

	internal byte[] MigratedSidBytes
	{
		get
		{
			if (migrationEntity == null)
			{
				return null;
			}
			return migrationEntity.MigratedKeyBytes;
		}
	}

	internal SPMigrateEntityCallbackResult? MigrationResult { get; set; }

	internal Exception MigrationException
	{
		get
		{
			return migrationException;
		}
		set
		{
			MigrationResult = SPMigrateEntityCallbackResult.Failure;
			migrationException = value;
		}
	}

	private bool IsWindowsAccount { get; set; }

	private UserProfileApplicationMigrationEntity()
	{
	}

	internal UserProfileApplicationMigrationEntity(Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType type, long recordId, string name, byte[] sid)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (type == Microsoft.Office.Server.UserProfiles.Migration.UserProfileApplicationMigrationEntityType.SecurityGroup && (sid == null || sid.Length == 0))
		{
			throw new ArgumentNullException("sid");
		}
		MigrationResult = null;
		EntityType = type;
		RecordId = recordId;
		Name = name;
		Sid = sid;
		IsWindowsAccount = UserProfile.IsWindowsAccountName(Name);
	}

	internal string ToLogValue()
	{
		if (logValue == null)
		{
			logValue = string.Format(CultureInfo.InvariantCulture, "{0} [RecordId={1},Name={2},SID={3}]", EntityType, RecordId, Name, string.IsNullOrEmpty(SddlEncodedSid) ? Utf8EncodedSid : SddlEncodedSid);
		}
		return logValue;
	}

	internal SPMigrationEntity CreateRoleManagerEntityForMigrationTest()
	{
		SPClaim sPClaim = SPFormsClaimProvider.CreateRoleClaim(SPUtility.FormatAccountName("rolemanager", SddlEncodedSid));
		string text = sPClaim.ToEncodedString();
		return new SPMigrationEntity(text, text);
	}
}
