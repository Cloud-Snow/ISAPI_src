using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Net.Mail;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Email;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Implements the <see cref="T:Microsoft.Office.Server.UserProfiles.IProfileEventInterface" /> interface.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MySiteProfileHandler : IProfileEventInterface
{
	public virtual bool PreProfileDeleted(UserProfile profile)
	{
		if (profile == null)
		{
			return false;
		}
		UserProfileValueCollection userProfileValueCollection = profile["AccountName"];
		string text = ((userProfileValueCollection != null) ? ((string)userProfileValueCollection.Value) : null);
		try
		{
			SetMySiteOwner(profile, FetchNewMySiteOwner(profile));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869047671u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to change owner of MySite for user profile ({0}), PartitionID '{1}'.  Exception: '{2}'", text, profile.PartitionID.ToString(), ex.ToString());
		}
		return true;
	}

	/// <summary>Returns a Boolean value indicating whether the specified user profile in the specified Shared Service Provider context is successfully deleted.</summary>
	/// <returns>true if the user profile is successfully deleted; otherwise, false.</returns>
	/// <param name="context">A <see cref="T:Microsoft.Office.Server.ServerContext" /> object that represents a Shared Service Provider context.</param>
	/// <param name="profile">A <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object that represents a user profile.</param>
	[Obsolete("use PreProfileDeleted(UserProfile profile) instead.")]
	public virtual bool PreProfileDeleted(ServerContext context, UserProfile profile)
	{
		if (profile == null)
		{
			return false;
		}
		UserProfileValueCollection userProfileValueCollection = profile["AccountName"];
		string text = ((userProfileValueCollection != null) ? ((string)userProfileValueCollection.Value) : null);
		try
		{
			SetMySiteOwner(context, profile, FetchNewMySiteOwner(profile));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1714975082u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to change owner of MySite for user profile ({0}), PartitionID '{1}'.  Exception: '{2}'", text, profile.PartitionID.ToString(), ex.ToString());
		}
		return true;
	}

	private static string FetchNewMySiteOwner(UserProfile profile)
	{
		string text = null;
		UserProfileValueCollection userProfileValueCollection = profile["Manager"];
		if (userProfileValueCollection != null && !string.IsNullOrEmpty((string)userProfileValueCollection.Value))
		{
			text = (string)userProfileValueCollection.Value;
		}
		else
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = profile.ProfileManager.UserProfileApplicationProxy;
			Guid partitionID = profile.ProfileManager.PartitionID;
			text = userProfileApplicationProxy.GetSecondaryMySiteOwner(partitionID);
			if (!string.IsNullOrEmpty(text))
			{
				using SPSite sPSite = profile.PersonalSite;
				if (!sPSite.WebApplication.UseClaimsAuthentication && SPClaimProviderManager.IsEncodedClaim(text))
				{
					try
					{
						text = SPClaimProviderManager.Local.ConvertClaimToIdentifier(text);
					}
					catch (ArgumentException)
					{
						ULS.SendTraceTag(299162u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup: Ignored one non-Windows identity claim user '{0}' for the Secondary MySite owner.", text);
					}
				}
			}
		}
		return text;
	}

	/// <summary>Sets the owner of the specified user profile in the specified Shared Service Provider context.</summary>
	/// <param name="context">A <see cref="T:Microsoft.Office.Server.ServerContext" /> object that represents a Shared Service Provider context.</param>
	/// <param name="profile">A <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object that represents a user profile.</param>
	/// <param name="newOwner">A string that contains the name of the owner of the user profile.</param>
	[Obsolete("use SetMySiteOwner(UserProfile profile, string newOwner) instead.")]
	public virtual void SetMySiteOwner(ServerContext context, UserProfile profile, string newOwner)
	{
		if (context == null || profile == null)
		{
			return;
		}
		using SPSite sPSite = profile.PersonalSite;
		if (sPSite != null && !string.IsNullOrEmpty(newOwner))
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = profile.ProfileManager.UserProfileApplicationProxy;
			Guid partitionID = profile.ProfileManager.PartitionID;
			if (userProfileApplicationProxy.GetAccessDelegationOnMySiteCleanupEnabled(partitionID))
			{
				UserProfileValueCollection userProfileValueCollection = profile["AccountName"];
				string text = ((userProfileValueCollection != null) ? ((string)userProfileValueCollection.Value) : null);
				UserProfileValueCollection userProfileValueCollection2 = profile["SPS-MasterAccountName"];
				string text2 = ((userProfileValueCollection2 != null) ? ((string)userProfileValueCollection2.Value) : null);
				if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2) && !text.Equals(text2, StringComparison.OrdinalIgnoreCase))
				{
					ULS.SendTraceTag(1869047673u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to change owner of MySite for user '{0}' because the user has a master account '{1}'.", text, text2);
					return;
				}
				SPUser sPUser = (sPSite.SecondaryContact = sPSite.RootWeb.EnsureUser(newOwner));
				sPSite.RootWeb.Update();
				if (!string.IsNullOrEmpty(sPUser.Email))
				{
					string format = StringResourceManager.GetString("ProfileDelete_MessageSubject");
					string format2 = StringResourceManager.GetString("ProfileDelete_MessageBody");
					string text3 = SPUrlUtility.CombineUrl(sPSite.Url, "/_layouts/viewlsts.aspx");
					format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { sPSite.Owner.Name });
					format2 = string.Format(CultureInfo.CurrentCulture, format2, new object[2]
					{
						sPSite.Owner.Name,
						text3
					});
					SendMail(sPSite.RootWeb, sPUser.Email, format, format2);
				}
			}
			else
			{
				ULS.SendTraceTag(1954144u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Manager or Secondary MySite Owner '{0}' will neither be assigned permissions nor sent email for scheduled deletion of site: '{1}' since AccessDelegationOnMySiteCleanup is NOT enabled by the farm or tenant administrator.", newOwner, sPSite.Url);
			}
		}
		else
		{
			ULS.SendTraceTag(1869047674u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to change owner of MySite for user profile because either the MySite does not exist or the new owner was not specified.");
		}
	}

	public virtual void SetMySiteOwner(UserProfile profile, string newOwner)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteCleanup - SetMySiteOwner", TaggingUtilities.ReserveTag(8201421u), TaggingUtilities.ReserveTag(8201422u), TaggingUtilities.ReserveTag(8201423u), SPLogType.Diagnostic, dictionary);
		if (profile == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(0u, "MySiteCleanup - SetMySiteOwner profile is null", dictionary);
			return;
		}
		dictionary.Add("RecordID", profile.RecordId);
		dictionary.Add("PartitionID", profile.PartitionID);
		using (SPSite sPSite = profile.PersonalSite)
		{
			if (sPSite != null)
			{
				dictionary.Add("SiteID", sPSite.ID);
				string text = null;
				Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = profile.ProfileManager.UserProfileApplicationProxy;
				Guid partitionID = profile.ProfileManager.PartitionID;
				if (userProfileApplicationProxy.GetAccessDelegationOnMySiteCleanupEnabled(partitionID))
				{
					if (!string.IsNullOrEmpty(newOwner))
					{
						UserProfileValueCollection userProfileValueCollection = profile["AccountName"];
						string text2 = ((userProfileValueCollection != null) ? ((string)userProfileValueCollection.Value) : null);
						UserProfileValueCollection userProfileValueCollection2 = profile["SPS-MasterAccountName"];
						string text3 = ((userProfileValueCollection2 != null) ? ((string)userProfileValueCollection2.Value) : null);
						if (!string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(text3) && !text2.Equals(text3, StringComparison.OrdinalIgnoreCase))
						{
							ULS.SendTraceTag(1714975083u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to change owner of MySite for user '{0}' because the user has a master account '{1}'.", text2, text3);
							sPReliabilityMonitor.ExpectedFailure(0u, "SetMySiteOwner - Expected Failure: the user has a master account.", dictionary);
						}
						else
						{
							try
							{
								SPUser sPUser = sPSite.RootWeb.EnsureUser(newOwner);
								dictionary.Add("NewOwnerUserID", sPUser.ID);
								sPSite.SecondaryContact = sPUser;
								sPSite.RootWeb.Update();
								if (!string.IsNullOrEmpty(sPUser.Email))
								{
									text = sPUser.Email;
									string format = StringResourceManager.GetString("ProfileDelete_MessageSubject");
									string format2 = StringResourceManager.GetString("ProfileDelete_MessageBody");
									string text4 = SPUrlUtility.CombineUrl(sPSite.Url, "/_layouts/viewlsts.aspx");
									format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { sPSite.Owner.Name });
									bool flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, partitionID);
									format2 = string.Format(CultureInfo.CurrentCulture, format2, new object[3]
									{
										sPSite.Owner.Name,
										(!flag) ? 14 : 30,
										text4
									});
									ULS.SendTraceTag(8201424u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SetMySiteOwner: Attempting to send MySiteCleanUp notification email to user with user information list ID '{0}' for site ID: '{1}'", sPUser.ID, sPSite.ID);
									SendMail(sPSite.RootWeb, text, format, format2);
								}
								else
								{
									ULS.SendTraceTag(8201425u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SetMySiteOnwer: MySite new owner user information list ID : '{0}' email is null in site ID: '{1}'", sPUser.ID, sPSite.ID);
								}
							}
							catch (Exception arg)
							{
								sPReliabilityMonitor.UnexpectedFailure(0u, $"MySiteCleanup - SetMySiteOwner - Unexpected Failure. Exception: {arg}", dictionary);
								throw;
							}
						}
					}
					else
					{
						ULS.SendTraceTag(1714975084u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to add secondary owner for MySite ID: '{0}' because the new owner was not specified via Manager or Secondary MySite Owner.", sPSite.ID);
						sPReliabilityMonitor.ExpectedFailure(0u, "MySiteCleanup - SetMySiteOwner - Expected Failure: the new owner was not specified via Manager or Secondary MySite Owner.", dictionary);
					}
				}
				else
				{
					ULS.SendTraceTag(1954145u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "MySiteCleanup: Manager or Secondary MySite Owner (if any): '{0}' will neither be assigned permissions nor sent email for scheduled deletion of site: '{1}' since AccessDelegationOnMySiteCleanup is NOT enabled by the farm or tenant administrator.", newOwner, sPSite.Url);
					sPReliabilityMonitor.ExpectedFailure(0u, "MySiteCleanup - SetMySiteOwner - Expected Failure: AccessDelegationOnMySiteCleanup is NOT enabled by the farm or tenant administrator.", dictionary);
				}
				ScheduleMySiteForDeletion(profile.ProfileManagerBase, sPSite, sPSite.Owner.Name, text);
				ULS.SendTraceTag(1954146u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: Scheduled '{0}' for deletion.", sPSite.Url);
			}
			else
			{
				ULS.SendTraceTag(1954147u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: MySite for '{0}' was not found and thus will not be scheduled for deletion.", profile["AccountName"]);
				sPReliabilityMonitor.UnexpectedFailure(0u, "MySiteCleanup - SetMySiteOwner - Expected Failure: MySite was not found.", dictionary);
			}
		}
		sPReliabilityMonitor.Success(dictionary);
	}

	private static void ScheduleMySiteForDeletion(ProfileManagerBase pm, SPSite mySite, string name, string managerEmail)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = pm.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(pm.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ScheduleMySiteForDeletion");
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = pm.PartitionID;
		sqlCommand.Parameters.Add("@SiteID", SqlDbType.UniqueIdentifier).Value = mySite.ID;
		sqlCommand.Parameters.Add("@DisplayName", SqlDbType.VarChar, 400).Value = name;
		sqlCommand.Parameters.Add("@Email", SqlDbType.VarChar, 256).Value = managerEmail ?? string.Empty;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1701339956u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteProfileHandler::ScheduleMySiteForDeletion(): PartitionID '{0}', SiteID '{1}', Exception '{2}'.", pm.PartitionID.ToString(), mySite.ID.ToString(), ex);
		}
	}

	internal static void SendMail(SPWeb web, string recipients, string subject, string emailBody)
	{
		bool flag = false;
		try
		{
			using MailMessage mailMessage = new MailMessage();
			mailMessage.To.Add(recipients);
			mailMessage.Subject = subject;
			mailMessage.Body = emailBody;
			flag = SPMailMessageHelper.TrySendMailMessage(web.Site, mailMessage);
		}
		finally
		{
			if (!flag)
			{
				ULS.SendTraceTag(1869047906u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteProfileHandler.SendMail() Failed. EmailSubject:'{0}', EmailBody:'{1}'", subject, emailBody);
			}
			else
			{
				ULS.SendTraceTag(1954176u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: Email sent successfully to manager: '{0}' for scheduled deletion of site: '{1}'. EmailSubject:'{2}', EmailBody:'{3}'", recipients, web.Site.Url, subject, emailBody);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.MySiteProfileHandler" /> class.</summary>
	public MySiteProfileHandler()
	{
	}
}
