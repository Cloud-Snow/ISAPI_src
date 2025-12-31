using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Audit.Schema.SLAPI;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.Office.Server.Directory;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Administration.UserLicensing;
using Microsoft.SharePoint.ApplicationServices;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityServices;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a user in Microsoft Windows SharePoint Services.</summary>
[ClientCallableType(Name = "User", ServerTypeId = "{ae70d2a4-ec46-4ed9-9b1e-9d0245754463}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", ObjectIdentityPropertyName = "CanonicalId", EntityKeyPropertyNames = "LoginName", PatchUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", PutUpdateMethodClientName = "Update", SampleUrl = "{apiroot}/web/sitegroups({groupid})/users({loginname})")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPUser : SPPrincipal
{
	private string m_sipAddress;

	private string m_strInternalIdentifier;

	private uint m_IdToQuery;

	private string m_strSID;

	private string m_strEmail;

	private SPUserCollectionType m_userCollectionType;

	private SPAlertCollection m_Alerts;

	private SPRegionalSettings m_spRegionalSettings;

	private SPLanguageSettings m_spLanguageSettings;

	private bool m_isWindowsAccount;

	private bool m_spRegionalSettingsInitialized;

	private bool m_isSiteAuditor;

	private SPUserIdInfo m_userIdInfo;

	private SPUserCollection m_parentCollection;

	private SPUserCollectionFlags m_ucf;

	private bool m_isSiteAdminChanged;

	/// <summary>Gets or sets the display name of the user.</summary>
	/// <returns>A string that contains the display name.</returns>
	[ClientCallable(Name = "Title")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	public override string Name
	{
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPException), Condition = "User object was not successfully initialized or cannot find user.")]
		get
		{
			return (string)GetField(2u);
		}
		[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(SPException), Condition = "User object was not successfully initialized or cannot find user.")]
		set
		{
			SPGlobal.FilterBlankSize(value, 255, "Name");
			SetField(2u, value);
		}
	}

	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.Custom, Value = "If the user is a domain group this MUST be SPPrincipalType.SecurityGroup. Otherwise it MUST be SPPrincipalType.User.")]
	[ClientCallable]
	internal override SPPrincipalType PrincipalType
	{
		get
		{
			if (IsDomainGroup)
			{
				return SPPrincipalType.SecurityGroup;
			}
			return SPPrincipalType.User;
		}
	}

	/// <summary>Gets or sets the e-mail address of the user.</summary>
	/// <returns>A string that contains the e-mail address.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull, Value = 255)]
	[ClientCallable]
	public string Email
	{
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPException), Condition = "User object was not successfully initialized or cannot find user.")]
		get
		{
			return (string)GetField(4u);
		}
		[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(SPException), Condition = "User object was not successfully initialized or cannot find user.")]
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			SPGlobal.FilterNullSize(value, 255, "Email");
			SetField(4u, value);
		}
	}

	internal string EmailWithFallback
	{
		get
		{
			string email = Email;
			if (string.IsNullOrEmpty(email) && !string.IsNullOrEmpty(LoginName) && m_web != null)
			{
				try
				{
					ULS.SendTraceTag(5792388u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "User {0} with Id = {1} does not have an email address on SiteId = {2}.", LoginName, ID, m_web.Site.ID);
					SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipalInternal(m_web, null, null, LoginName, SPPrincipalType.User | SPPrincipalType.SecurityGroup, SPPrincipalSource.Windows | SPPrincipalSource.MembershipProvider | SPPrincipalSource.RoleProvider, null, inputIsEmailOnly: false, alwaysAddWindowsResolver: true);
					if (sPPrincipalInfo != null)
					{
						ULS.SendTraceTag(5792389u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Resolving user {0} found address {1}", LoginName, (!string.IsNullOrEmpty(sPPrincipalInfo.Email)) ? sPPrincipalInfo.Email : "EMPTY");
						if (!string.IsNullOrWhiteSpace(sPPrincipalInfo.Email))
						{
							email = sPPrincipalInfo.Email;
						}
						else
						{
							ULS.SendTraceTag(5792390u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "User's email could not be resolved");
						}
					}
					else
					{
						ULS.SendTraceTag(5792391u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "User {0} could not be resolved", LoginName);
					}
					if (string.IsNullOrEmpty(email) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SharingEmailFallbackToUpn))
					{
						if (TryGetEmailFromLoginName(out email))
						{
							ULS.SendTraceTag(7161810u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPUser.EmailWithFallback: Successfully got email from login name. Login name: '{0}' Email: '{1}'", LoginName, email);
						}
						else
						{
							ULS.SendTraceTag(7161811u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPUser.EmailWithFallback: Failed to get email from login name. Login name: '{0}'", LoginName);
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5792392u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Error in retrieving user information for user {0}, with id = {1}, on siteId = {2}.  Error: {3}", LoginName, ID, m_web.Site.ID, ex.Message);
				}
			}
			else
			{
				ULS.SendTraceTag(5792393u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Email: {0}, LoginName: {1}, SiteID: {2}", (!string.IsNullOrWhiteSpace(email)) ? email : "null", (!string.IsNullOrWhiteSpace(LoginName)) ? LoginName : "[[No Value]]", (m_web != null) ? m_web.Site.ID : Guid.Empty);
			}
			return email;
		}
	}

	internal string SipAddress
	{
		get
		{
			if (m_sipAddress == null)
			{
				SPListItem itemByIdSelectedFields = base.ParentWeb.SiteUserInfoList.GetItemByIdSelectedFields(ID, "SipAddress");
				if (itemByIdSelectedFields != null)
				{
					m_sipAddress = (string)itemByIdSelectedFields["SipAddress"];
				}
			}
			return m_sipAddress;
		}
	}

	/// <summary>Gets or sets notes for the user.</summary>
	/// <returns>A string that contains the notes.</returns>
	public string Notes
	{
		get
		{
			return (string)GetField(5u);
		}
		set
		{
			SPGlobal.FilterNullSize(value, 1023, "Notes");
			SetField(5u, value);
		}
	}

	/// <summary>Gets the user name of the user.</summary>
	/// <returns>A string that contains the user name.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 251)]
	[ClientCallable]
	public override string LoginName
	{
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPException), Condition = "User object was not successfully initialized or cannot find user.")]
		get
		{
			return (string)GetField(3u);
		}
	}

	/// <summary>Gets the collection of groups of which the user is a member.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroupCollection" /> object that represents the groups.</returns>
	[ClientCallable]
	public SPGroupCollection Groups
	{
		get
		{
			if (!m_bDataInitialized)
			{
				InitMember();
			}
			if (m_arrMembersData == null)
			{
				throw new ArgumentException();
			}
			return new SPGroupCollection(m_web, this, null, null, ownedGroups: false, SPGroupCollectionType.GRCT_User);
		}
	}

	/// <summary>Gets the collection of groups that the user owns.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPGroupCollection" /> object that represents the groups.</returns>
	public SPGroupCollection OwnedGroups
	{
		get
		{
			if (!m_bDataInitialized)
			{
				InitMember();
			}
			if (m_arrMembersData == null)
			{
				throw new ArgumentException();
			}
			return new SPGroupCollection(m_web, this, null, null, ownedGroups: true, SPGroupCollectionType.GRCT_User);
		}
	}

	/// <summary>Gets the member ID for the user.</summary>
	/// <returns>A 32-bit integer that specifies the member ID.</returns>
	[ClientCallable(Name = "Id")]
	public override int ID
	{
		[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPException), Condition = "User object was not successfully initialized or cannot find user.")]
		get
		{
			return (int)GetField(0u);
		}
	}

	internal string CanonicalId => SPObjectFactory.GetUserCanonicalId(this);

	internal SPUserCollection ParentCollection
	{
		get
		{
			return m_parentCollection;
		}
		set
		{
			m_parentCollection = value;
		}
	}

	/// <summary>Gets the XML representation of the user.</summary>
	/// <returns>A string that contains the XML.</returns>
	public string Xml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetXml(sPXmlTextWriter);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	/// <summary>Gets the system ID of the user in binary format.</summary>
	/// <returns>A byte array that contains the system ID of the user.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public byte[] RawSid
	{
		get
		{
			if (m_isWindowsAccount)
			{
				return GetBinaryId();
			}
			return null;
		}
	}

	internal Guid SiteId => m_web.Site.ID;

	/// <summary>Gets the unique security ID for the network account of the user.</summary>
	/// <returns>A string that contains the unique security ID.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string Sid
	{
		get
		{
			string result = string.Empty;
			if (m_isWindowsAccount)
			{
				byte[] rawSid = RawSid;
				if (rawSid != null && rawSid.Length > 0)
				{
					result = SPGlobal.ConvertSidToStringSid(rawSid);
				}
			}
			return result;
		}
	}

	public string SystemUserKey
	{
		get
		{
			if (m_isWindowsAccount)
			{
				return GetStringSidFromRawSid(LoginName, RawSid);
			}
			byte[] rgb = (byte[])GetField(1u);
			return SPUtility.StringFromByteArray(rgb);
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPUserIdInfo UserId
	{
		get
		{
			if (m_userIdInfo == null)
			{
				string text = string.Empty;
				string text2 = string.Empty;
				byte[] array = (byte[])GetField(1u);
				if (m_isWindowsAccount)
				{
					if (!IsShareByEmailGuestUser && !IsShareByLinkGuestUser)
					{
						text = GetStringSidFromRawSid(LoginName, array);
						Claim claim = new Claim(SPClaimTypes.IdentityProvider, SPIdentityProviderTypes.Windows, "http://www.w3.org/2001/XMLSchema#string", SPIdentityProviderTypes.Windows, SPIdentityProviderTypes.Windows);
						Claim claim2 = SPAuthenticationPipelineClaimMappingManager.ApplyClaimsTransformationToExternal(claim);
						if (claim2 == null)
						{
							ULS.SendTraceTag(2130380u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Identity provider of claim type:'{0}' and claim value:'{1}' doesn't have any matching authentication claim mapping rules. Settting NameIdIssuer to un-mapped identityprovider claim", claim.ClaimType, claim.Value);
							claim2 = SPAuthenticationPipelineClaimMappingCollection.CreateExternalIdentityProviderClaim(claim);
						}
						text2 = claim2.Value;
					}
				}
				else if (!IsApplicationPrincipal && !IsDomainGroup && !IsShareByEmailGuestUser && !IsShareByLinkGuestUser)
				{
					string value = SPUtility.StringFromByteArray(array);
					SPClaim sPClaim = SPClaimEncodingManager.DecodeClaim(value);
					text = sPClaim.Value;
					Claim claim3 = new Claim(SPClaimTypes.IdentityProvider, sPClaim.OriginalIssuer, "http://www.w3.org/2001/XMLSchema#string", sPClaim.OriginalIssuer, sPClaim.OriginalIssuer);
					Claim claim4 = SPAuthenticationPipelineClaimMappingManager.ApplyClaimsTransformationToExternal(claim3);
					if (claim4 == null)
					{
						ULS.SendTraceTag(2130381u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Identity provider of claim type:'{0}' and claim value:'{1}' doesn't have any matching authentication claim mapping rules. Settting NameIdIssuer to un-mapped identityprovider claim", claim3.ClaimType, claim3.Value);
						claim4 = SPAuthenticationPipelineClaimMappingCollection.CreateExternalIdentityProviderClaim(claim3);
					}
					text2 = claim4.Value;
				}
				if (!string.IsNullOrWhiteSpace(text) && !string.IsNullOrWhiteSpace(text2))
				{
					text = SPSecurityTokenServiceManager.RemoveLiveDotComSuffixFromNameIdentifier(text);
					m_userIdInfo = new SPUserIdInfo(text, text2);
				}
			}
			return m_userIdInfo;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the user is a site collection administrator.</summary>
	/// <returns>true if the user is a site collection administrator; otherwise, false.</returns>
	[ClientCallable]
	public bool IsSiteAdmin
	{
		get
		{
			if (CurrentUserIsSiteAuditorOnWeb)
			{
				return bIsSiteAdmin();
			}
			return false;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (m_web.UserIsSiteAdmin)
			{
				if (value != IsSiteAdmin)
				{
					m_isSiteAdminChanged = true;
				}
				SetField(6u, value);
				return;
			}
			throw new SPException(SPResource.GetString("NeedToBeSiteAdmin"));
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the user is a site collection auditor.</summary>
	/// <returns>true if the user is a site collection auditor; otherwise, false.</returns>
	public bool IsSiteAuditor
	{
		get
		{
			if (CurrentUserIsSiteAuditorOnWeb)
			{
				return bIsSiteAuditor();
			}
			return false;
		}
	}

	private bool CurrentUserIsSiteAuditorOnWeb
	{
		get
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					return m_web.UserIsSiteAuditor;
				}
				catch (UnauthorizedAccessException)
				{
				}
				return false;
			}
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the user is a domain group.</summary>
	/// <returns>true if the user is a domain group; otherwise, false.</returns>
	public bool IsDomainGroup => (bool)GetField(7u);

	public bool IsApplicationPrincipal => (Flags & 1) != 0;

	internal bool IsConfidential => (Flags & 0x40) != 0;

	internal bool IsHidden
	{
		get
		{
			return (Flags & 0x80) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 128;
			}
			else
			{
				Flags &= -129;
			}
		}
	}

	internal bool IsShareByLinkGuestUser
	{
		get
		{
			return (Flags & 0x10) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 16;
			}
			else
			{
				Flags &= -17;
			}
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public override bool IsHiddenInUI => IsHidden;

	[ClientCallableProperty(SetProperty = false)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsShareByEmailGuestUser
	{
		get
		{
			return (Flags & 0x20) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 32;
			}
			else
			{
				Flags &= -33;
			}
		}
	}

	public bool RequireRequestToken
	{
		get
		{
			return (Flags & 2) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 2;
			}
			else
			{
				Flags &= -3;
			}
		}
	}

	public bool AllowBrowseUserInfo
	{
		get
		{
			return (Flags & 4) == 0;
		}
		set
		{
			if (value)
			{
				Flags &= -5;
			}
			else
			{
				Flags |= 4;
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsUserSettingsSyncedWithProvider
	{
		get
		{
			return (Flags & 8) != 0;
		}
		set
		{
			if (value)
			{
				Flags |= 8;
			}
			else
			{
				Flags &= -9;
			}
		}
	}

	internal int Flags
	{
		get
		{
			return (int)GetField(8u);
		}
		set
		{
			SetField(8u, value);
		}
	}

	/// <summary>Gets the collection of alerts the user has created.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAlertCollection" /> object that represents the alerts.</returns>
	public SPAlertCollection Alerts
	{
		get
		{
			if (m_Alerts == null)
			{
				m_Alerts = new SPAlertCollection(m_web.Site, m_web, this);
			}
			return m_Alerts;
		}
	}

	/// <summary>Gets the user token that identifies the authentication process applied to the user.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserToken" /> object that represents the user token.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPUserToken UserToken
	{
		get
		{
			string text = null;
			string loginName = LoginName;
			if (string.IsNullOrEmpty(loginName))
			{
				text = "The SPUser's loginName is empty or null.";
			}
			else if (m_web == null)
			{
				text = string.Format(CultureInfo.InvariantCulture, "SPWeb is missing from request for user '{0}'.", new object[1] { loginName });
			}
			else if (m_web.CurrentUser == null)
			{
				text = string.Format(CultureInfo.InvariantCulture, "SPWeb is missing it's CurrentUser for user '{0}'.", new object[1] { loginName });
			}
			else if (m_web.Request == null)
			{
				text = string.Format(CultureInfo.InvariantCulture, "SPWeb is missing it's Request for user '{0}'.", new object[1] { loginName });
			}
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(898124u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
			}
			return new SPUserToken(m_web.Request.GetUserToken(m_web.Url, (m_web.CurrentUser != null && ID == m_web.CurrentUser.ID) ? null : LoginName));
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal byte[] ExtToken
	{
		get
		{
			if ((m_ucf & SPUserCollectionFlags.UCF_FetchExtToken) != SPUserCollectionFlags.UCF_Nil && GetField(10u) != null)
			{
				return (byte[])GetField(10u);
			}
			return null;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal DateTime ExtTokenLastUpdated
	{
		get
		{
			if ((m_ucf & SPUserCollectionFlags.UCF_FetchExtToken) != SPUserCollectionFlags.UCF_Nil && GetField(9u) != null)
			{
				string text = (string)GetField(9u);
				if (text.Length == 17)
				{
					try
					{
						int year = int.Parse(text.Substring(0, 4), CultureInfo.InvariantCulture);
						int month = int.Parse(text.Substring(4, 2), CultureInfo.InvariantCulture);
						int day = int.Parse(text.Substring(6, 2), CultureInfo.InvariantCulture);
						int hour = int.Parse(text.Substring(9, 2), CultureInfo.InvariantCulture);
						int minute = int.Parse(text.Substring(12, 2), CultureInfo.InvariantCulture);
						int second = int.Parse(text.Substring(15, 2), CultureInfo.InvariantCulture);
						return new DateTime(year, month, day, hour, minute, second, DateTimeKind.Utc);
					}
					catch (FormatException)
					{
					}
				}
				return (DateTime)GetField(9u);
			}
			return DateTime.MinValue;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal byte[] STSToken
	{
		get
		{
			if ((m_ucf & SPUserCollectionFlags.UCF_FetchSTSToken) != SPUserCollectionFlags.UCF_Nil && GetField(11u) != null)
			{
				return (byte[])GetField(11u);
			}
			return null;
		}
	}

	internal byte[] DynamicClaims
	{
		get
		{
			if (GetField(12u) == null)
			{
				return null;
			}
			return (byte[])GetField(12u);
		}
	}

	internal DateTime DynamicClaimsLastUpdate
	{
		get
		{
			if (GetField(13u) == null)
			{
				return DateTime.MinValue;
			}
			string text = (string)GetField(13u);
			if (text.Length == 17)
			{
				try
				{
					int year = int.Parse(text.Substring(0, 4), CultureInfo.InvariantCulture);
					int month = int.Parse(text.Substring(4, 2), CultureInfo.InvariantCulture);
					int day = int.Parse(text.Substring(6, 2), CultureInfo.InvariantCulture);
					int hour = int.Parse(text.Substring(9, 2), CultureInfo.InvariantCulture);
					int minute = int.Parse(text.Substring(12, 2), CultureInfo.InvariantCulture);
					int second = int.Parse(text.Substring(15, 2), CultureInfo.InvariantCulture);
					return new DateTime(year, month, day, hour, minute, second, DateTimeKind.Utc);
				}
				catch (FormatException)
				{
				}
			}
			return (DateTime)GetField(13u);
		}
	}

	internal long ClaimMapVersionAtLastUpdate
	{
		get
		{
			if (GetField(14u) == null)
			{
				return -1L;
			}
			return (long)GetField(14u);
		}
	}

	/// <summary>Gets or sets the regional settings associated with the user.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> object that represents the regional settings.</returns>
	public SPRegionalSettings RegionalSettings
	{
		get
		{
			GetRegionalSettings();
			return m_spRegionalSettings;
		}
		set
		{
			m_spRegionalSettings = value;
			if (m_spRegionalSettings != null)
			{
				m_spRegionalSettings.IsUserRegionalSetting = true;
				m_spRegionalSettings.IsDirty = true;
			}
			Update();
		}
	}

	public SPLanguageSettings LanguageSettings
	{
		get
		{
			if (m_spLanguageSettings == null)
			{
				if (!TryDetermineLanguageAndRegionSettingsForUser())
				{
					object pvarUserLanguageSettings = null;
					m_web.Request.GetUserLanguageSettings(m_web.Url, out pvarUserLanguageSettings);
					m_spLanguageSettings = new SPLanguageSettings((string[])pvarUserLanguageSettings);
				}
				HttpContext current = HttpContext.Current;
				m_spLanguageSettings.ClientLanguagesOverride = SPUtility.GetClientLanguagesOverride(current);
				m_spLanguageSettings.ClientLanguages = SPUtility.GetClientLanguages(current);
			}
			return m_spLanguageSettings;
		}
	}

	internal SPUser(SPWeb web, SPSecurableObject scope, string strIdentifier, object[,] arrUsersData, uint index, int iByParamId, string strByParamSID, string strByParamEmail, SPUserCollectionType userCollectionType)
		: this(web, scope, strIdentifier, arrUsersData, index, iByParamId, strByParamSID, strByParamEmail, userCollectionType, SPUserCollectionFlags.UCF_Nil, isSiteAuditor: false)
	{
	}

	internal SPUser(SPWeb web, SPSecurableObject scope, string strIdentifier, object[,] arrUsersData, uint index, int iByParamId, string strByParamSID, string strByParamEmail, SPUserCollectionType userCollectionType, SPUserCollectionFlags ucf, bool isSiteAuditor)
		: base(web, scope, arrUsersData, index)
	{
		SPGlobal.FilterSize(strIdentifier, 251, "strIdentifier");
		m_strInternalIdentifier = strIdentifier;
		m_IdToQuery = (uint)iByParamId;
		if (!string.IsNullOrEmpty(strByParamSID))
		{
			m_strSID = strByParamSID;
		}
		else
		{
			m_strSID = null;
		}
		if (!string.IsNullOrEmpty(strByParamEmail))
		{
			m_strEmail = strByParamEmail;
		}
		else
		{
			m_strEmail = null;
		}
		m_userCollectionType = userCollectionType;
		m_ucf = ucf;
		if (!m_bDataInitialized)
		{
			InitMember();
		}
		m_isWindowsAccount = IsWindowsAccount(LoginName);
		m_isSiteAuditor = isSiteAuditor;
		m_isSiteAdminChanged = false;
	}

	internal static bool IsWindowsAccount(string loginName)
	{
		return loginName.IndexOf(':') == -1;
	}

	private bool TryGetEmailFromLoginName(out string email)
	{
		bool result = false;
		email = null;
		try
		{
			SPClaim sPClaim = SPClaimEncodingManager.DecodeClaim(LoginName);
			if (sPClaim == null)
			{
				ULS.SendTraceTag(7161812u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetEmailFromLoginName: Decoded claim from login name was null. Login name: '{0}'", LoginName);
			}
			else if (!SPClaimTypes.Equals(sPClaim.ClaimType, SPClaimTypes.UserLogonName))
			{
				ULS.SendTraceTag(7161813u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "TryGetEmailFromLoginName: Decoded claim from login name was not a user logon name claim. Login name: '{0}' Decoded claim: '{1}'", LoginName, sPClaim.ToString(full: true));
			}
			else if (!SPDocumentSharingManager.IsValidEmail(sPClaim.Value))
			{
				ULS.SendTraceTag(7161814u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "TryGetEmailFromLoginName: Decoded claim value from login name was not a valid email. Login name: '{0}' Decoded claim: '{1}'", LoginName, sPClaim.ToString(full: true));
			}
			else
			{
				email = sPClaim.Value;
				result = true;
				ULS.SendTraceTag(7161815u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "TryGetEmailFromLoginName: Got a valid email from the login name. Login name: '{0}' Email: '{1}'", LoginName, email);
			}
		}
		catch (Exception ex)
		{
			result = false;
			email = null;
			ULS.SendTraceTag(7161816u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetEmailFromLoginName: Failed to get email from login name due to exception. Login name: '{0}' Exception: '{1}'", LoginName, ex.ToString());
		}
		return result;
	}

	internal void GetXml(XmlTextWriter w)
	{
		GetXml(w, writeUserKey: false);
	}

	internal void GetXml(XmlTextWriter w, bool writeUserKey)
	{
		if (!m_bDataInitialized)
		{
			InitMember();
		}
		if (m_arrMembersData == null)
		{
			throw new ArgumentException("m_arrMembersData");
		}
		w.WriteStartElement("User");
		for (uint num = 0u; num <= 8; num++)
		{
			string localName = Convert.ToString((SPUserCollection.UserFields)num);
			string text = "";
			w.WriteAttributeString(localName, num switch
			{
				1u => Sid, 
				6u => Convert.ToString(IsSiteAdmin), 
				_ => Convert.ToString(m_arrMembersData[num, m_index]), 
			});
		}
		WriteGuestAttributes(w, IsShareByEmailGuestUser, IsShareByLinkGuestUser);
		if (writeUserKey)
		{
			byte[] binaryId = (byte[])GetField(1u);
			WriteUserKey(w, m_isWindowsAccount, binaryId);
		}
		w.WriteEndElement();
	}

	internal static void WriteUserXml(XmlTextWriter w, int id, string strSid, byte[] binaryId, string name, string loginName, string email, string notes, bool isSiteAdmin, bool isDomainGroup, int flags)
	{
		w.WriteStartElement("User");
		w.WriteAttributeString("ID", id.ToString(CultureInfo.InvariantCulture));
		w.WriteAttributeString("Sid", strSid);
		w.WriteAttributeString("Name", name);
		w.WriteAttributeString("LoginName", loginName);
		w.WriteAttributeString("Email", email);
		w.WriteAttributeString("Notes", notes);
		w.WriteAttributeString("IsSiteAdmin", isSiteAdmin.ToString());
		w.WriteAttributeString("IsDomainGroup", isDomainGroup.ToString());
		bool isShareByEmailGuest = (flags & 0x20) != 0;
		bool isShareByLinkGuest = (flags & 0x10) != 0;
		WriteGuestAttributes(w, isShareByEmailGuest, isShareByLinkGuest);
		WriteUserKey(w, IsWindowsAccount(loginName), binaryId);
		w.WriteEndElement();
	}

	private static void WriteUserKey(XmlTextWriter w, bool isWindowsAccount, byte[] binaryId)
	{
		if (!isWindowsAccount)
		{
			string value = SPUtility.StringFromByteArray(binaryId);
			w.WriteAttributeString("UserKey", value);
		}
	}

	private static void WriteGuestAttributes(XmlTextWriter w, bool isShareByEmailGuest, bool isShareByLinkGuest)
	{
		w.WriteAttributeString("IsShareByEmailGuestUser", isShareByEmailGuest.ToString());
		w.WriteAttributeString("IsShareByLinkGuestUser", isShareByLinkGuest.ToString());
	}

	/// <summary>Returns the system ID of the user in binary format.</summary>
	/// <returns>A byte array that contains the system ID of the user.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public byte[] GetBinaryId()
	{
		byte[] array = (byte[])GetField(1u);
		byte[] array2 = new byte[array.Length];
		array.CopyTo(array2, 0);
		return array2;
	}

	internal static string GetStringSidFromRawSid(string loginName, byte[] rawSid)
	{
		string result = string.Empty;
		if (IsWindowsAccount(loginName) && rawSid != null && rawSid.Length > 0)
		{
			result = SPGlobal.ConvertSidToStringSid(rawSid);
		}
		return result;
	}

	private bool bIsSiteAdmin()
	{
		return (bool)GetField(6u);
	}

	private bool bIsSiteAuditor()
	{
		if (!m_isSiteAuditor)
		{
			return bIsSiteAdmin();
		}
		return true;
	}

	/// <summary>Returns the user name of the user.</summary>
	/// <returns>A string that contains the user name.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return LoginName;
	}

	/// <summary>Updates the database with changes made to the properties of the user object.</summary>
	[ClientCallable]
	public void Update()
	{
		if ((Flags & 1) != 0 && (IsSiteAdmin || IsSiteAuditor))
		{
			throw new SPException(SPResource.GetString("ApplicationPrincipalCannotBeSiteAdminOrAuditor"));
		}
		if (((Flags & 2) != 0 || (Flags & 4) != 0) && (Flags & 1) == 0)
		{
			throw new SPException(SPResource.GetString("PropertiesCanOnlyBeSetForAppUser"));
		}
		try
		{
			if (m_isSiteAdminChanged)
			{
				if (m_web.CurrentUser != null)
				{
					SPUser currentUser = m_web.CurrentUser;
					string empty = string.Empty;
					SPSiteSubscription siteSubscription = m_web.Site.SiteSubscription;
					StringBuilder stringBuilder = new StringBuilder();
					empty = currentUser.Name;
					empty = empty.Replace(";", "%3B");
					stringBuilder.Append("Requestor Login: ");
					stringBuilder.Append(empty);
					empty = currentUser.LoginName;
					empty = empty.Replace(";", "%3B");
					stringBuilder.Append("; Requestor ID: ");
					stringBuilder.Append(empty);
					empty = Name;
					empty = empty.Replace(";", "%3B");
					stringBuilder.Append("; Admin Login: ");
					stringBuilder.Append(empty);
					empty = LoginName;
					empty = empty.Replace(";", "%3B");
					stringBuilder.Append("; Admin ID: ");
					stringBuilder.Append(empty);
					empty = m_web.Site.Url;
					empty = empty.Replace(";", "%3B");
					stringBuilder.Append("; Site URL: ");
					stringBuilder.Append(empty);
					if (siteSubscription != null)
					{
						stringBuilder.Append("; Tenant ID: ");
						stringBuilder.Append(siteSubscription.Id.Id);
					}
					if (IsSiteAdmin)
					{
						if (SPAuditLog.Enabled)
						{
							SharePointAuditRecord sharePointAuditRecord = new SharePointAuditRecord();
							sharePointAuditRecord.Operation = SharePointAuditOperation.SiteCollectionAdminAdded.ToString();
							sharePointAuditRecord.SetUserProperties(currentUser.LoginName);
							SPSite site = m_web.Site;
							if (site != null)
							{
								sharePointAuditRecord.ObjectId = site.Url.ToString();
								sharePointAuditRecord.Site = site.SiteId;
							}
							List<ModifiedProperty> list = new List<ModifiedProperty>();
							ModifiedProperty modifiedProperty = new ModifiedProperty();
							modifiedProperty.Name = "SiteAdmin";
							modifiedProperty.OldValue = string.Empty;
							modifiedProperty.NewValue = sharePointAuditRecord.ConvertSpLoginToUserId(LoginName);
							list.Add(modifiedProperty);
							sharePointAuditRecord.ModifiedProperties = list;
							sharePointAuditRecord.ItemType = ItemType.Site.ToString();
							SPAuditLog.WriteAudit(sharePointAuditRecord);
						}
						ULSEvent.eventWSS_AuditSiteCollectionAdminAdded.Send(stringBuilder.ToString());
					}
					else
					{
						ULSEvent.eventWSS_AuditSiteCollectionAdminRemoved.Send(stringBuilder.ToString());
					}
				}
				m_isSiteAdminChanged = false;
			}
			m_web.Request.UpdateUser(m_web.Url, ID, LoginName, Email, Name, Notes, IsSiteAdmin, Flags);
		}
		catch (Exception)
		{
			m_bDataInitialized = false;
			throw;
		}
		finally
		{
			Dirty();
		}
		SPList siteUserInfoList = m_web.SiteUserInfoList;
		SPListItem itemById = siteUserInfoList.GetItemById(ID);
		bool flag = false;
		if (m_spRegionalSettings != null && m_spRegionalSettings.IsDirty)
		{
			uint num = (uint)(m_spRegionalSettings.FirstWeekOfYear << 3) | m_spRegionalSettings.FirstDayOfWeek;
			if (m_spRegionalSettings.ShowWeeks)
			{
				num |= 0x20;
			}
			itemById["Locale"] = m_spRegionalSettings.LocaleId;
			itemById["CalendarType"] = m_spRegionalSettings.CalendarType;
			itemById["AdjustHijriDays"] = m_spRegionalSettings.AdjustHijriDays;
			itemById["TimeZone"] = m_spRegionalSettings.TimeZone.ID;
			itemById["Time24"] = m_spRegionalSettings.Time24;
			itemById["AltCalendarType"] = m_spRegionalSettings.AlternateCalendarType;
			itemById["CalendarViewOptions"] = num;
			itemById["WorkDays"] = m_spRegionalSettings.WorkDays;
			itemById["WorkDayStartHour"] = m_spRegionalSettings.WorkDayStartHour;
			itemById["WorkDayEndHour"] = m_spRegionalSettings.WorkDayEndHour;
			m_spRegionalSettings.IsDirty = false;
			flag = true;
		}
		else if (m_spRegionalSettings == null)
		{
			itemById["Locale"] = null;
			itemById["CalendarType"] = null;
			itemById["AdjustHijriDays"] = null;
			itemById["TimeZone"] = null;
			itemById["Time24"] = null;
			itemById["AltCalendarType"] = null;
			itemById["CalendarViewOptions"] = null;
			itemById["WorkDays"] = null;
			itemById["WorkDayStartHour"] = null;
			itemById["WorkDayEndHour"] = null;
			flag = true;
		}
		if (m_spLanguageSettings != null && m_spLanguageSettings.IsDirty)
		{
			itemById["MUILanguages"] = SPUtility.Bcp47StringFromLanguageCollection(m_spLanguageSettings.MUILanguages);
			itemById["ContentLanguages"] = SPUtility.Bcp47StringFromLanguageCollection(m_spLanguageSettings.ContentLanguages);
			m_spLanguageSettings.IsDirty = false;
			flag = true;
		}
		if (flag)
		{
			itemById.Update();
		}
		m_web.InvalidatePermsCollections();
	}

	private void Dirty()
	{
		m_sipAddress = null;
	}

	public void UpdateUserSettings(SPRegionalSettings regionalSettings, SPLanguageSettings languageSettings)
	{
		bool flag = false;
		if (regionalSettings != null)
		{
			if (!regionalSettings.IsUserRegionalSetting)
			{
				if (RegionalSettings != null)
				{
					RegionalSettings = null;
				}
			}
			else if (RegionalSettings == null)
			{
				RegionalSettings = regionalSettings;
			}
			else
			{
				if (RegionalSettings.TimeZone.ID != regionalSettings.TimeZone.ID)
				{
					RegionalSettings.TimeZone = regionalSettings.TimeZone;
					RegionalSettings.TimeZone.ID = regionalSettings.TimeZone.ID;
					flag = true;
				}
				if (RegionalSettings.Time24 != regionalSettings.Time24)
				{
					RegionalSettings.Time24 = regionalSettings.Time24;
					flag = true;
				}
				if (RegionalSettings.LocaleId != regionalSettings.LocaleId)
				{
					RegionalSettings.LocaleId = regionalSettings.LocaleId;
					flag = true;
				}
				if (RegionalSettings.AdjustHijriDays != regionalSettings.AdjustHijriDays)
				{
					RegionalSettings.AdjustHijriDays = regionalSettings.AdjustHijriDays;
					flag = true;
				}
				if (RegionalSettings.CalendarType != regionalSettings.CalendarType)
				{
					RegionalSettings.CalendarType = regionalSettings.CalendarType;
					flag = true;
				}
				if (RegionalSettings.AlternateCalendarType != regionalSettings.AlternateCalendarType)
				{
					RegionalSettings.AlternateCalendarType = regionalSettings.AlternateCalendarType;
					flag = true;
				}
				if (RegionalSettings.ShowWeeks != regionalSettings.ShowWeeks)
				{
					RegionalSettings.ShowWeeks = regionalSettings.ShowWeeks;
					flag = true;
				}
				if (RegionalSettings.WorkDays != regionalSettings.WorkDays)
				{
					RegionalSettings.WorkDays = regionalSettings.WorkDays;
					flag = true;
				}
				if (RegionalSettings.WorkDayStartHour != regionalSettings.WorkDayStartHour)
				{
					RegionalSettings.WorkDayStartHour = regionalSettings.WorkDayStartHour;
					flag = true;
				}
				if (RegionalSettings.WorkDayEndHour != regionalSettings.WorkDayEndHour)
				{
					RegionalSettings.WorkDayEndHour = regionalSettings.WorkDayEndHour;
					flag = true;
				}
				if (RegionalSettings.Collation != regionalSettings.Collation)
				{
					RegionalSettings.Collation = regionalSettings.Collation;
					flag = true;
				}
				if (RegionalSettings.FirstDayOfWeek != regionalSettings.FirstDayOfWeek)
				{
					RegionalSettings.FirstDayOfWeek = regionalSettings.FirstDayOfWeek;
					flag = true;
				}
				if (RegionalSettings.FirstWeekOfYear != regionalSettings.FirstWeekOfYear)
				{
					RegionalSettings.FirstWeekOfYear = regionalSettings.FirstWeekOfYear;
					flag = true;
				}
			}
		}
		else
		{
			RegionalSettings = null;
			flag = true;
		}
		if (languageSettings != null)
		{
			if (LanguageSettings.MUILanguages != languageSettings.MUILanguages)
			{
				LanguageSettings.MUILanguages = languageSettings.MUILanguages;
				flag = true;
			}
			if (LanguageSettings.ContentLanguages != languageSettings.ContentLanguages)
			{
				LanguageSettings.ContentLanguages = languageSettings.ContentLanguages;
				flag = true;
			}
		}
		if (flag)
		{
			Update();
		}
	}

	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true, ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal void Delete_Client()
	{
		if (ParentCollection == null)
		{
			throw new SPException(SPResource.GetString("CannotFindUserCollection"));
		}
		ParentCollection.Remove(LoginName);
	}

	private bool TryDetermineLanguageAndRegionSettingsForUser()
	{
		bool result = false;
		if (m_web.CurrentUser != null && UserId != null && m_web.CurrentUser.UserId != null && !UserId.NameId.Equals(m_web.CurrentUser.UserId.NameId))
		{
			try
			{
				using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.GetUserRegionalSettings, m_web))
				{
					SqlSession sqlSession = m_web.Site.SqlSession;
					using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetUserLanguageAndRegionSettings(m_web.Site.ID, ID);
					using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand);
					if (!sqlDataReader.Read())
					{
						throw new SPException(string.Format(CultureInfo.CurrentUICulture, "CannotFindUserException", new object[2]
						{
							ID,
							m_web.Site.ID
						}));
					}
					ParseLanguageAndRegionResults(sqlDataReader, out m_spRegionalSettings, out m_spLanguageSettings);
				}
				m_spRegionalSettingsInitialized = true;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2472138u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, ex.Message);
				m_spRegionalSettings = null;
				m_spLanguageSettings = new SPLanguageSettings();
			}
			finally
			{
				result = true;
			}
		}
		return result;
	}

	private void ParseLanguageAndRegionResults(SqlDataReader dataReader, out SPRegionalSettings regionalSettings, out SPLanguageSettings languageSettings)
	{
		string[] array = new string[2];
		regionalSettings = null;
		array[0] = (dataReader.IsDBNull(0) ? string.Empty : dataReader.GetString(0));
		array[1] = (dataReader.IsDBNull(1) ? string.Empty : dataReader.GetString(1));
		languageSettings = new SPLanguageSettings(array);
		if (!dataReader.IsDBNull(2))
		{
			int @int = dataReader.GetInt32(2);
			short nAdjHijriDays = (short)((!dataReader.IsDBNull(3)) ? dataReader.GetInt16(3) : 0);
			short nAltCalType = (short)((!dataReader.IsDBNull(4)) ? dataReader.GetByte(4) : 0);
			short nCalType = (dataReader.IsDBNull(5) ? ((short)m_web.RegionalSettings.GetDefaultCalendarType(@int)) : dataReader.GetInt16(5));
			short num = (short)(dataReader.IsDBNull(6) ? (-1) : dataReader.GetByte(6));
			bool bTime = (dataReader.IsDBNull(7) ? m_web.RegionalSettings.GetDefaultTime24((uint)@int) : dataReader.GetBoolean(7));
			short num2 = (dataReader.IsDBNull(8) ? ((short)m_web.RegionalSettings.TimeZone.ID) : dataReader.GetInt16(8));
			short nWorkDayEndHour = (short)(dataReader.IsDBNull(9) ? 1020 : dataReader.GetInt16(9));
			short nWorkDayStartHour = (short)(dataReader.IsDBNull(10) ? 480 : dataReader.GetInt16(10));
			short nWorkDays = (short)(dataReader.IsDBNull(11) ? 62 : dataReader.GetInt16(11));
			bool nShowWeeks;
			uint nFirstDayOfWeek;
			short nFirstWeekOfYear;
			if (num >= 0)
			{
				nShowWeeks = Convert.ToBoolean(num & 0x20, CultureInfo.InvariantCulture);
				nFirstDayOfWeek = (uint)(num & 7);
				nFirstWeekOfYear = (short)((num >> 3) & 3);
			}
			else
			{
				CultureInfo cultureInfo = new CultureInfo(@int, useUserOverride: false);
				nShowWeeks = false;
				nFirstDayOfWeek = (uint)cultureInfo.DateTimeFormat.FirstDayOfWeek;
				nFirstWeekOfYear = (short)cultureInfo.DateTimeFormat.CalendarWeekRule;
			}
			regionalSettings = new SPRegionalSettings(m_web, @int, Convert.ToUInt16(num2, CultureInfo.InvariantCulture), bTime, nCalType, nAdjHijriDays, m_web.RegionalSettings.Collation, m_web.RegionalSettings.CollationLCID, nAltCalType, nShowWeeks, nFirstWeekOfYear, nFirstDayOfWeek, nWorkDays, nWorkDayStartHour, nWorkDayEndHour, bIsUserRegionalSetting: true);
		}
	}

	private void GetRegionalSettings()
	{
		if (m_spRegionalSettings == null && !m_spRegionalSettingsInitialized && !TryDetermineLanguageAndRegionSettingsForUser())
		{
			bool pbHasUserRegionalSettings = false;
			int pnUserLocale = 0;
			short pnUserCalendarType = 0;
			short pnUserAdjustHijriDays = 0;
			ushort pnUserTimeZone = 0;
			short pnUserCollation = 0;
			bool pbUserTime = false;
			short pnUserAltCalendarType = 0;
			bool pbUserShowWeeks = false;
			short pnUserFirstWeekOfYear = 0;
			uint pnUserFirstDayOfWeek = 0u;
			short pnUserWorkDays = 0;
			short pnUserWorkDayStartHour = 0;
			short pnUserWorkDayEndHour = 0;
			uint pnUserCollationLCID = 0u;
			m_web.Request.GetUserRegionalSettings(m_web.Url, out pbHasUserRegionalSettings, out pnUserLocale, out pnUserCalendarType, out pnUserAdjustHijriDays, out pnUserTimeZone, out pnUserCollation, out pbUserTime, out pnUserAltCalendarType, out pbUserShowWeeks, out pnUserFirstWeekOfYear, out pnUserFirstDayOfWeek, out pnUserWorkDays, out pnUserWorkDayStartHour, out pnUserWorkDayEndHour, out pnUserCollationLCID);
			if (pbHasUserRegionalSettings)
			{
				m_spRegionalSettings = new SPRegionalSettings(m_web, pnUserLocale, pnUserTimeZone, pbUserTime, pnUserCalendarType, pnUserAdjustHijriDays, pnUserCollation, pnUserCollationLCID, pnUserAltCalendarType, pbUserShowWeeks, pnUserFirstWeekOfYear, pnUserFirstDayOfWeek, pnUserWorkDays, pnUserWorkDayStartHour, pnUserWorkDayEndHour, bIsUserRegionalSetting: true);
			}
			m_spRegionalSettingsInitialized = true;
		}
	}

	internal bool SyncInfoFromActiveDirectoryToListItem()
	{
		if (!m_isWindowsAccount)
		{
			return false;
		}
		string loginName = LoginName;
		string email = null;
		string title = null;
		string jobTitle = null;
		string department = null;
		string sip = null;
		string mobilePhone = null;
		try
		{
			if (SPUtility.GetUserInfoFromAD(m_web.Site.WebApplication, loginName, m_web.GetSiteUserAccountDirectoryPath(), out email, out title, out jobTitle, out department, out sip, out mobilePhone))
			{
				if (string.IsNullOrEmpty(sip))
				{
					sip = email;
				}
				SPListItem itemByIdSelectedFields = m_web.SiteUserInfoList.GetItemByIdSelectedFields(ID);
				itemByIdSelectedFields["JobTitle"] = jobTitle;
				itemByIdSelectedFields["SipAddress"] = sip;
				itemByIdSelectedFields["MobilePhone"] = mobilePhone;
				itemByIdSelectedFields["Department"] = department;
				itemByIdSelectedFields.Update();
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946155875u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Unable to sync information for \"{0}\" from active directory to user profile in site {1}. Error message: {2}", loginName, m_web.Url, ex.Message);
		}
		return false;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected override void InitMember()
	{
		uint pdwColCount = 0u;
		uint pdwRowCount = 0u;
		object pvarDataSet = null;
		SPRequest sPRequest = null;
		string url = m_web.Url;
		sPRequest = m_web.Request;
		if (m_IdToQuery != 0)
		{
			sPRequest.GetUsersDataAsSafeArray(url, 5u, 0u, string.Empty, m_IdToQuery, out pdwColCount, out pdwRowCount, out pvarDataSet);
		}
		else if (m_strSID != null)
		{
			sPRequest.GetUsersDataAsSafeArray(url, 7u, 0u, "", 0u, out pdwColCount, out pdwRowCount, out pvarDataSet);
		}
		else if (m_strEmail != null)
		{
			sPRequest.GetUsersDataAsSafeArray(url, 8u, 0u, m_strEmail, 0u, out pdwColCount, out pdwRowCount, out pvarDataSet);
		}
		else
		{
			sPRequest.GetUsersDataAsSafeArray(url, 6u, (uint)m_ucf, m_strInternalIdentifier, 0u, out pdwColCount, out pdwRowCount, out pvarDataSet);
		}
		m_arrMembersData = (object[,])pvarDataSet;
		m_index = 0u;
		m_bDataInitialized = true;
		if (m_arrMembersData == null)
		{
			m_bDataInitialized = false;
			throw new SPException(SPResource.GetString("CannotFindUser"));
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsLicensedForEntity(string licenseEntity, bool disableReadFromCache)
	{
		return IsLicensedForEntity(LoginName, licenseEntity, disableReadFromCache);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool IsLicensedForEntity(string accountName, string licenseEntity, bool disableReadFromCache)
	{
		if (string.IsNullOrWhiteSpace(licenseEntity))
		{
			throw new ArgumentException(null, "licenseEntity");
		}
		if (string.IsNullOrWhiteSpace(accountName))
		{
			throw new ArgumentException(null, "accountName");
		}
		bool result = false;
		try
		{
			DirectorySessionOptions directorySessionOptions = DirectorySessionOptions.None;
			if (disableReadFromCache)
			{
				directorySessionOptions |= DirectorySessionOptions.DisableReadFromCache;
			}
			DirectorySession directorySession = new DirectorySession(directorySessionOptions);
			UserRequestSchema userRequestSchema = new UserRequestSchema();
			userRequestSchema.Properties.Add(Microsoft.Office.Server.Directory.User.BuiltInSchema.Properties.AssignedPlans);
			if (SPClaimEncodingManager.IsEncodedClaim(accountName))
			{
				accountName = SPClaimEncodingManager.DecodeClaim(accountName).Value;
			}
			IEnumerable<Microsoft.Office.Server.Directory.User> users;
			using (new SPMonitoredScope("SPUser.IsLicensedForEntity: Getting user", TraceSeverity.Medium))
			{
				List<string> list = new List<string>();
				list.Add(accountName);
				List<string> propertyValues = list;
				users = directorySession.GetUsers(DirectoryObject.BuiltInSchema.Properties.PrincipalName, propertyValues, userRequestSchema);
			}
			if (users == null)
			{
				ULS.SendTraceTag(6636936u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPUser.IsLicensedForEntity: Unable to get user from directory. AccountName: [{0}].", accountName);
			}
			else if (users.Count() != 1)
			{
				ULS.SendTraceTag(6636937u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPUser.IsLicensedForEntity: Number of users returned [{0}]. AccountName: [{1}].", users.Count(), accountName);
			}
			else
			{
				Microsoft.Office.Server.Directory.User user = users.FirstOrDefault();
				if (user != null && user.AssignedPlans != null)
				{
					List<string> sharePointPlans = (from x in user.AssignedPlans
						where x.IsEnabled && x.IsSharePointPlan && x.ServicePlanId.HasValue
						select x.ServicePlanId.ToString()).ToList();
					result = Licenses.HasLicenseForEntity(sharePointPlans, licenseEntity);
				}
				else
				{
					ULS.SendTraceTag(6636938u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPUser.IsLicensedForEntity: User or AssignedPlans property is null. Federated User Id: [{0}]. AccountName: [{1}].", user?.Id ?? Guid.Empty, accountName);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(6636939u, ULSCat.msoulscat_WSS_General, ex, "SPUser.IsLicensedForEntity: Exception while checking for license. AccountName: [{0}]. License Entity: [{1}]. Disable read from cache: [{2}]", accountName, licenseEntity, disableReadFromCache);
		}
		return result;
	}
}
