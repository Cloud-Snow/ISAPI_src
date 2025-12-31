using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class AccountMigrationManager
{
	internal static bool MigrateAccount(Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, string strOldAccountName, string strNewAccountName, IEnumerable<byte[]> allowedOldBinaryIds, byte[] newBinaryId)
	{
		string scenarioName = "UPA_MigrateAccount";
		uint startTag = TaggingUtilities.ReserveTag(6046039u);
		uint successTag = TaggingUtilities.ReserveTag(6046040u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6046041u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionID);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		try
		{
			AuthorizeUser();
			if (string.IsNullOrEmpty(strOldAccountName))
			{
				string text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs1);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046042u), "MigrateAccount: " + text + ".  Exception thrown: Argument Exception", dictionary);
				throw new ArgumentException(text);
			}
			if (string.IsNullOrEmpty(strNewAccountName))
			{
				string text2 = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs2);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046043u), "MigrateAccount: " + text2 + ".  Exception thrown: Argument Exception", dictionary);
				throw new ArgumentException(text2);
			}
			string accountName = strNewAccountName;
			strOldAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(strOldAccountName);
			strNewAccountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(strNewAccountName);
			bool flag = UserProfile.IsWindowsAccountName(strNewAccountName);
			if (flag && !UserProfile.IsWindowsAccountName(accountName))
			{
				if (newBinaryId != null)
				{
					newBinaryId = SystemIdToSid(newBinaryId);
				}
				if (allowedOldBinaryIds != null)
				{
					List<byte[]> list = new List<byte[]>();
					foreach (byte[] allowedOldBinaryId in allowedOldBinaryIds)
					{
						list.Add(SystemIdToSid(allowedOldBinaryId));
					}
					allowedOldBinaryIds = list;
				}
			}
			if (newBinaryId == null)
			{
				try
				{
					using (SPClaimsOperationContextScope.Create(SPClaimsOperationContext.CreateFromSiteSubscriptionId(partitionID), ExpFeatureId.UserProfileSPClaimsOperationContextScope))
					{
						newBinaryId = (flag ? Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(strNewAccountName) : Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromNonWindowsAccount(strNewAccountName));
					}
				}
				catch (UserNotFoundException ex)
				{
					string text3 = "AccountMigrationManager.MigrateAccount: Could not resolve new account name ('" + strNewAccountName + "').";
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046044u), text3 + ".  Exception caught: " + ex.ToString() + ".  Exception thrown: UserNotFoundException(" + string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs3)) + ")", dictionary);
					ULS.SendTraceTag(1702115190u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "AccountMigrationManager.MigrateAccount: Could not resolve new account name ('{0}').", strNewAccountName);
					throw new UserNotFoundException(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs3), new object[1] { strNewAccountName }), ex);
				}
			}
			bool result = false;
			if (partitionID == Guid.Empty)
			{
				foreach (Guid partitionID2 in upaProxy.PartitionIDs)
				{
					if (MigrateUserForOnePartition(partitionID2, upaProxy, strOldAccountName, strNewAccountName, allowedOldBinaryIds, newBinaryId))
					{
						result = true;
					}
				}
			}
			else
			{
				result = MigrateUserForOnePartition(partitionID, upaProxy, strOldAccountName, strNewAccountName, allowedOldBinaryIds, newBinaryId);
			}
			sPReliabilityMonitor.Success(dictionary);
			return result;
		}
		catch (Exception ex2)
		{
			string text4 = "MigrateAccount: an exception occurred while migrating '" + strOldAccountName + "' to '" + strNewAccountName + "'";
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046045u), text4 + ".  Exception: " + ex2.ToString(), dictionary);
			ULS.SendTraceTag(1702115384u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, text4 + ": {0}.", ex2);
			throw;
		}
	}

	private static bool MigrateUserForOnePartition(Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, string strOldAccountName, string strNewAccountName, IEnumerable<byte[]> allowedOldBinaryIds, byte[] newBinaryId)
	{
		string scenarioName = "UPA_MigrateUserForOnePartition";
		uint startTag = TaggingUtilities.ReserveTag(6046046u);
		uint successTag = TaggingUtilities.ReserveTag(6046047u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6046048u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionID);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		bool flag = false;
		bool flag2 = string.Compare(strOldAccountName, strNewAccountName, StringComparison.OrdinalIgnoreCase) == 0;
		byte[] array = null;
		UserProfileManager userProfileManager = new UserProfileManager(upaProxy, partitionID);
		UserProfile userProfile = null;
		int tickCount = Environment.TickCount;
		bool flag3 = DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.UserProfileUPNRenaming, partitionID);
		tickCount = checked(Environment.TickCount - tickCount);
		if (tickCount > 20)
		{
			ULS.SendTraceTag(6046049u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Checking {0} flight enabled status for partitionID {1} took {2}ms (which is more than the expected 20ms).", ExpFeatureId.UserProfileUPNRenaming, partitionID, tickCount);
		}
		if (flag3 && allowedOldBinaryIds != null)
		{
			foreach (byte[] allowedOldBinaryId in allowedOldBinaryIds)
			{
				try
				{
					ULS.SendTraceTag(6046050u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Looking for profile with SID '{0}' from sid history.", BitConverter.ToString(allowedOldBinaryId));
					UserProfile userProfile2 = userProfileManager.GetUserProfile(allowedOldBinaryId, loadFullProfile: true);
					string strA;
					if (userProfile2.IsAccountNameMangled())
					{
						ULS.SendTraceTag(6046051u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: found profile with delete-mangled AccountName '{0}', ID '{1}'.", userProfile2.AccountName, userProfile2.ID);
						strA = userProfile2.GetUnmangledAccountName();
					}
					else
					{
						ULS.SendTraceTag(6046080u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: found profile with AccountName '{0}', ID '{1}'.", userProfile2.AccountName, userProfile2.ID);
						strA = userProfile2.AccountName;
					}
					if (string.Compare(strA, strOldAccountName, StringComparison.OrdinalIgnoreCase) == 0)
					{
						ULS.SendTraceTag(6046081u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Profile has the same AccountName as the one we are migrating ('{0}').", strOldAccountName);
						if (userProfile != null)
						{
							ULS.SendTraceTag(6046082u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Another profile was already found with the same SID ('{0}') and matching AccountName ('{1}') as the one we are migrating ('{2}'). Will use the one we just found, not the one we found before.", BitConverter.ToString(userProfile.SID()), userProfile.AccountName, strOldAccountName);
						}
						userProfile = userProfile2;
						array = userProfile.SID();
					}
					else
					{
						ULS.SendTraceTag(6046083u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Profile does not have the same AccountName as the one we are migrating ('{0}').", strOldAccountName);
					}
				}
				catch (UserNotFoundException ex)
				{
					ULS.SendTraceTag(6046084u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Did not find profile: {0}", ex);
					array = null;
					userProfile = null;
				}
			}
		}
		if (userProfile == null)
		{
			try
			{
				userProfile = userProfileManager.GetUserProfile(strOldAccountName);
				if (userProfile != null)
				{
					array = userProfile.SID();
					ULS.SendTraceTag(1702115191u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Using SID from old user profile ('{0}').", strOldAccountName);
				}
			}
			catch (UserNotFoundException ex2)
			{
				ULS.SendTraceTag(1702115192u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Failed to lookup old user's profile ('{0}'), may not exist: {1}.", strOldAccountName, ex2);
				array = null;
			}
		}
		if (array == null)
		{
			try
			{
				using (SPClaimsOperationContextScope.Create(SPClaimsOperationContext.CreateFromSiteSubscriptionId(partitionID), ExpFeatureId.UserProfileSPClaimsOperationContextScope))
				{
					array = (UserProfile.IsWindowsAccountName(strOldAccountName) ? Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(strOldAccountName) : Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromNonWindowsAccount(strOldAccountName));
				}
				ULS.SendTraceTag(1702115193u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Using SID from old accountname ('{0}').", strOldAccountName);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1702115194u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "AccountMigrationManager.MigrateAccount: Failed to lookup old user's SID ('{0}'): {1}.", strOldAccountName, ex3);
				array = null;
			}
		}
		if (allowedOldBinaryIds != null && !allowedOldBinaryIds.Contains(array, ByteArrayComparer.Comparer))
		{
			string text = "SID for '" + strOldAccountName + "' was not found in SID history of '" + strNewAccountName + "'";
			dictionary.Add("oldUserSid", BitConverter.ToString(array));
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046085u), "MigrateUserForOnePartition: " + text, dictionary);
			ULS.SendTraceTag(1702115376u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "AccountMigrationManager.MigrateAccount: " + text);
			return false;
		}
		if (array == null && allowedOldBinaryIds == null)
		{
			string text2 = "Not Migrating. No User Profile or SID found for '" + strOldAccountName + "' ' and no SID history found for '" + strNewAccountName + "'";
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046086u), "MigrateUserForOnePartition: " + text2, dictionary);
			ULS.SendTraceTag(1702115379u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: " + text2);
			return false;
		}
		string migratedPersonalSiteReaders = GetMigratedPersonalSiteReaders(userProfileManager.PersonalSiteReaders, strOldAccountName, strNewAccountName);
		if (userProfile != null && !flag2)
		{
			try
			{
				UserProfile userProfile3 = userProfileManager.GetUserProfile(strNewAccountName, doNotResolveToMasterAccount: false, loadFullProfile: true, loadColleagueRecordIds: true);
				strNewAccountName = userProfile3.AccountName;
				if (MergeProfileData(userProfile, userProfile3))
				{
					flag = true;
				}
				userProfileManager.RemoveProfile(userProfile3);
			}
			catch (UserNotFoundException)
			{
			}
		}
		string strOldAccountName2 = ((!flag3) ? strOldAccountName : ((userProfile != null) ? userProfile.AccountName : strOldAccountName));
		if (array == null)
		{
			ULS.SendTraceTag(1702115380u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: Migrating user '{0}' to '{1}' (using SID history).", strOldAccountName, strNewAccountName);
			foreach (byte[] allowedOldBinaryId2 in allowedOldBinaryIds)
			{
				MigrateOneAccount(upaProxy, partitionID, strOldAccountName2, allowedOldBinaryId2, strNewAccountName, newBinaryId, migratedPersonalSiteReaders);
				flag = true;
			}
			ULS.SendTraceTag(1702115381u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: successfully migrated '{0}' to '{1}'.", strOldAccountName, strNewAccountName);
		}
		else
		{
			ULS.SendTraceTag(1702115382u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: Migrating user '{0}' to '{1}' (SID lookup successful).", strOldAccountName, strNewAccountName);
			MigrateOneAccount(upaProxy, partitionID, strOldAccountName2, array, strNewAccountName, newBinaryId, migratedPersonalSiteReaders);
			ULS.SendTraceTag(1702115383u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: successfully migrated '{0}' to '{1}'.", strOldAccountName, strNewAccountName);
			flag = true;
		}
		if (userProfile != null && !flag2)
		{
			UserProfile userProfile4 = userProfileManager.GetUserProfile(strNewAccountName, doNotResolveToMasterAccount: false, loadFullProfile: false);
			if (userProfile4 == null)
			{
				string text3 = "MigrateUserForOnePartition: There is no user profile for ('" + strNewAccountName + "').";
				dictionary.Add("oldUserSid", BitConverter.ToString(array));
				dictionary.Add("newBinaryId", BitConverter.ToString(newBinaryId));
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046087u), text3 + ".  Exception thrown: UserNotFoundException(" + Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfile_cs9") + ")", dictionary);
				throw new UserNotFoundException(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetString("Exception_UserProfile_cs9"));
			}
			ULS.SendTraceTag(284429u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: Migrating social data of user '{0}' to '{1}'.", strOldAccountName, strNewAccountName);
			if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation))
			{
				Uri publicUrl = userProfile.PublicUrl;
				Uri publicUrl2 = userProfile4.PublicUrl;
				if (publicUrl != null && publicUrl2 != null && SocialDataManager.MigrateSocialDataUrl(upaProxy, partitionID, publicUrl.AbsoluteUri, publicUrl2.AbsoluteUri))
				{
					ULS.SendTraceTag(284430u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: Successfully migrated social data associated with URL '{0}' to '{1}'.", publicUrl.AbsoluteUri, publicUrl2.AbsoluteUri);
				}
				else
				{
					string text4 = "Failed to migrate social data from URL '" + ((publicUrl != null) ? publicUrl.AbsoluteUri : "null") + "' to '" + ((publicUrl2 != null) ? publicUrl2.AbsoluteUri : "null") + "' Please remove any unwanted data associated with the URL '" + ((publicUrl2 != null) ? publicUrl2.AbsoluteUri : "null") + "' using Admin UI and migrate manually using Move-SPSocialComment cmdlet";
					dictionary.Add("oldUserSid", BitConverter.ToString(array));
					dictionary.Add("newBinaryId", BitConverter.ToString(newBinaryId));
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046088u), "MigrateUserForOnePartition:" + text4 + ".", dictionary);
					ULS.SendTraceTag(284431u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Unexpected, "MigrateAccount: " + text4);
				}
			}
			MigrateProfilePictures(upaProxy, userProfile4);
		}
		if (flag)
		{
			sPReliabilityMonitor.Success(dictionary);
		}
		return flag;
	}

	private static void MigrateProfilePictures(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, UserProfile newUserProfile)
	{
		if (!upaProxy.DisableProfilePictureMigration)
		{
			ULS.SendTraceTag(4231697u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateProfilePictures: Migrating profile pictures of user '{0}'.", newUserProfile.AccountName);
			try
			{
				newUserProfile.RenameProfilePictureFiles();
				return;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4231698u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "MigrateProfilePicture: Failed to rename profile pictures of user {0}, exception: {1}.", newUserProfile.AccountName, ex);
				return;
			}
		}
		ULS.SendTraceTag(4231699u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateProfilePicture: Skipping profile picture migration of user {0} because it is disabled.", newUserProfile.AccountName);
	}

	private static bool MergeProfileData(UserProfile oldUserProfile, UserProfile newUserProfile)
	{
		bool flag = false;
		foreach (ProfileSubtypeProperty property in oldUserProfile.Properties)
		{
			if (property.IsImported || !property.IsAdminEditable)
			{
				continue;
			}
			ProfileValueCollectionBase profileValueCollection;
			try
			{
				profileValueCollection = newUserProfile.GetProfileValueCollection(property.Name);
				if (profileValueCollection.Count == 0)
				{
					continue;
				}
			}
			catch (PropertyNotDefinedException)
			{
				continue;
			}
			ProfileValueCollectionBase profileValueCollection2 = oldUserProfile.GetProfileValueCollection(property.Name);
			if (string.CompareOrdinal(property.Name, "PersonalSpace") == 0)
			{
				string text = (string)profileValueCollection.Value;
				if (string.CompareOrdinal(text, "SPSSITEERROR") != 0 && (profileValueCollection2.Count == 0 || string.CompareOrdinal((string)profileValueCollection2.Value, "SPSSITEERROR") == 0))
				{
					profileValueCollection2.Value = text;
					flag = true;
					profileValueCollection.Clear();
				}
			}
			else
			{
				if (profileValueCollection2.Count > 0 && !property.CoreProperty.IsMultivalued)
				{
					continue;
				}
				foreach (object item in profileValueCollection)
				{
					profileValueCollection2.AddUnvalidatedValue(item);
				}
				if (profileValueCollection2.IsDirty)
				{
					flag = true;
				}
				if (!property.IsRequired)
				{
					profileValueCollection.Clear();
				}
			}
		}
		if (flag)
		{
			oldUserProfile.Commit();
		}
		newUserProfile["AccountName"].SetUnvalidatedValue(string.Format(CultureInfo.InvariantCulture, "__deleted__{0}", new object[1] { newUserProfile.m_RecordId }));
		newUserProfile.Commit();
		return flag;
	}

	private static void AuthorizeUser()
	{
		if (!SPFarm.Local.CurrentUserIsAdministrator(allowContentApplicationAccess: true))
		{
			throw new UnauthorizedAccessException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs0));
		}
	}

	private static byte[] SystemIdToSid(byte[] systemId)
	{
		SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(Encoding.UTF8.GetString(systemId));
		return Microsoft.Office.Server.UserProfiles.Helpers.ConvertStringToSid(sPClaim.Value);
	}

	internal static void MigrateOneAccount(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionID, string strOldAccountName, byte[] oldUserSid, string strNewAccountName, byte[] newUserSid, string personalSiteReaders)
	{
		string scenarioName = "UPA_MigrateOneAccount";
		uint startTag = TaggingUtilities.ReserveTag(6046089u);
		uint successTag = TaggingUtilities.ReserveTag(6046090u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6046091u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionID);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_MigrateUserProfile");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@OldNTName", SqlDbType.NVarChar, 400).Value = strOldAccountName;
		sqlCommand.Parameters.Add("@OldSID", SqlDbType.VarBinary, 128).Value = oldUserSid;
		sqlCommand.Parameters.Add("@NewNTName", SqlDbType.NVarChar, 400).Value = strNewAccountName;
		sqlCommand.Parameters.Add("@NewSID", SqlDbType.VarBinary, 128).Value = newUserSid;
		sqlCommand.Parameters.Add("@PersonalSiteReaders", SqlDbType.NVarChar).Value = personalSiteReaders;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			sPReliabilityMonitor.Success(dictionary);
		}
		catch (Exception ex)
		{
			string text = "Error migrating user profile('" + strOldAccountName + "' to '" + strNewAccountName + "')";
			dictionary.Add("oldUserSid", BitConverter.ToString(oldUserSid));
			dictionary.Add("newUserSid", BitConverter.ToString(newUserSid));
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046092u), string.Concat("MigrateOneAccount: ", text, ".  Exception caught: ", ex, ".  Exception thrown: UserProfileException(", Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs5), ")"), dictionary);
			ULS.SendTraceTag(1702115385u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, text + ": {0}.", ex);
			throw new UserProfileException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs5), ex);
		}
		if ((int)sqlParameter.Value != 0)
		{
			string text2 = "Error migrating account information ('" + strOldAccountName + "' to '" + strNewAccountName + "'), error code " + sqlParameter.Value;
			dictionary.Add("oldUserSid", BitConverter.ToString(oldUserSid));
			dictionary.Add("newUserSid", BitConverter.ToString(newUserSid));
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6046093u), "MigrateOneAccount: " + text2 + ".  Exception thrown: UserProfileException(" + Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs6) + ")", dictionary);
			ULS.SendTraceTag(1702115425u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, text2);
			throw new UserProfileException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs6));
		}
	}

	internal static string GetMigratedPersonalSiteReaders(string existingReaders, string strOldAccountName, string strNewAccountName)
	{
		string[] array = existingReaders.Split(Microsoft.Office.Server.UserProfiles.DS.GetAccountDelimiters(), StringSplitOptions.RemoveEmptyEntries);
		StringBuilder stringBuilder = new StringBuilder(256);
		string[] array2 = array;
		foreach (string value in array2)
		{
			if (strOldAccountName.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				stringBuilder.Append(strNewAccountName);
			}
			else
			{
				stringBuilder.Append(value);
			}
			stringBuilder.Append(',');
		}
		return stringBuilder.ToString().TrimEnd(',');
	}

	internal static bool MigrateGroupAccount(Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, string strOldAccountName, string strNewAccountName, IEnumerable<byte[]> allowedOldBinaryIds, byte[] newBinaryId)
	{
		try
		{
			AuthorizeUser();
			if (string.IsNullOrEmpty(strOldAccountName))
			{
				throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs1));
			}
			if (string.IsNullOrEmpty(strNewAccountName))
			{
				throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs2));
			}
			Guid membershipsFromDistributionLists = PrivacyPolicyIdConstants.MembershipsFromDistributionLists;
			if (partitionID == Guid.Empty)
			{
				bool result = false;
				foreach (Guid partitionID2 in upaProxy.PartitionIDs)
				{
					if (!MigrateOneGroupAccount(upaProxy, partitionID2, membershipsFromDistributionLists, strOldAccountName, strNewAccountName))
					{
						result = true;
					}
				}
				return result;
			}
			return MigrateOneGroupAccount(upaProxy, partitionID, membershipsFromDistributionLists, strOldAccountName, strNewAccountName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1718251571u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "MigrateAccount: an exception occurred while migrating '{0}' to '{1}': {2}.", strOldAccountName, strNewAccountName, ex);
			throw;
		}
	}

	private static bool MigrateOneGroupAccount(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionID, Guid source, string strOldAccountName, string strNewAccountName)
	{
		UserProfileManager userProfileManager = new UserProfileManager(upaProxy, partitionID);
		string migratedPersonalSiteReaders = GetMigratedPersonalSiteReaders(userProfileManager.PersonalSiteReaders, strOldAccountName, strNewAccountName);
		if (string.Compare(migratedPersonalSiteReaders, userProfileManager.PersonalSiteReaders, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return false;
		}
		ULS.SendTraceTag(1718251572u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: Migrating group '{0}' to '{1}'.", strOldAccountName, strNewAccountName);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_MigrateGroupAccount");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Source", SqlDbType.UniqueIdentifier).Value = source;
			sqlCommand.Parameters.Add("@OldAccountName", SqlDbType.NVarChar, 400).Value = strOldAccountName;
			sqlCommand.Parameters.Add("@NewAccountName", SqlDbType.NVarChar, 400).Value = strNewAccountName;
			sqlCommand.Parameters.Add("@PersonalSiteReaders", SqlDbType.NVarChar).Value = migratedPersonalSiteReaders;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1718251573u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "Error migrating group account ('{0}' to '{1}'): {2}.", strOldAccountName, strNewAccountName, ex);
				throw new UserProfileException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs5), ex);
			}
			if ((int)sqlParameter.Value != 0)
			{
				ULS.SendTraceTag(1718251574u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "Error migrating account information ('{0}' to '{1}'), error code {2}", strOldAccountName, strNewAccountName, sqlParameter.Value);
				throw new UserProfileException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(Microsoft.SharePoint.Portal.WebControls.LocStringId.Exception_PortalAccountMigrationManager_cs6));
			}
		}
		ULS.SendTraceTag(1718251575u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "MigrateAccount: successfully migrated '{0}' to '{1}'.", strOldAccountName, strNewAccountName);
		return true;
	}
}
