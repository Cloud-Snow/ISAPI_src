using System;
using System.Collections.Specialized;
using System.Runtime.Serialization;
using System.Web;
using Microsoft.Office.Audit.Schema.SharePoint;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Audit.Schema.SLAPI.SharePoint;

[DataContract]
public abstract class SharePointBaseAuditRecord : AuditRecord
{
	private const string MsoTenantId = "MsoTenantId";

	private const string AuthenticationRealmKey = "MS.SP.AuthRealm";

	private const char ClaimSeparator = '|';

	private const string EmptyUserId = "(empty)";

	private bool userKeyExplicitlyPassedIn;

	[DataMember(EmitDefaultValue = false)]
	public Guid? Site { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string ItemType { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string EventSource { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string SourceName { get; set; }

	[DataMember(EmitDefaultValue = false)]
	public string UserAgent { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<MachineDomainInfo>")]
	public string MachineDomainInfo { get; set; }

	[DataMember(EmitDefaultValue = false, Name = "<MachineId>")]
	public string MachineId { get; set; }

	private void Ctor()
	{
		try
		{
			ItemType = Microsoft.Office.Audit.Schema.SLAPI.SharePoint.ItemType.Invalid.ToString();
			EventSource = Microsoft.Office.Audit.Schema.SLAPI.SharePoint.EventSource.SharePoint.ToString();
			SetOrganizaitonId();
			SetHttpHeaderData();
			SPSecurity.IdentityLoggingInfo currentIdentityLoggingInfo = SPSecurity.GetCurrentIdentityLoggingInfo();
			if (!string.IsNullOrEmpty(currentIdentityLoggingInfo.Name))
			{
				SetUserProperties(currentIdentityLoggingInfo.Name, currentIdentityLoggingInfo.Sid);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6882457u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Exception in SharePointAuditRecord ctor: {0};Operation={1}", ex.Message, base.Operation);
		}
	}

	public void SetUserProperties(string spLoginName, string spUserKey = null)
	{
		if (!string.IsNullOrEmpty(spUserKey))
		{
			base.UserKey = spUserKey;
			userKeyExplicitlyPassedIn = true;
		}
		if (!string.IsNullOrEmpty(spLoginName))
		{
			base.UserId = ConvertSpLoginToUserId(spLoginName);
			if (!userKeyExplicitlyPassedIn)
			{
				base.UserKey = ConvertSpUserLoginToUserKey(spLoginName);
			}
		}
	}

	private void SetHttpHeaderData()
	{
		HttpContext current = HttpContext.Current;
		if (current == null || current.Request == null)
		{
			return;
		}
		HttpRequest request = current.Request;
		NameValueCollection serverVariables = request.ServerVariables;
		if (serverVariables != null)
		{
			string text = current.Request.Headers["X-FD-ClientIP"];
			if (string.IsNullOrEmpty(text))
			{
				text = current.Request.Headers["X-Forwarded-For"];
				if (string.IsNullOrEmpty(text))
				{
					text = serverVariables["REMOTE_ADDR"];
				}
			}
			base.ClientIP = text;
		}
		UserAgent = request.UserAgent;
	}

	private void SetOrganizaitonId()
	{
		base.OrganizationId = Guid.Empty;
		string authenticationRealm = null;
		if (SPServiceContext.Current != null && !SPAuthenticationRealmCache.Current.TryGetAuthenticationRealm(SPServiceContext.Current, out authenticationRealm))
		{
			authenticationRealm = SPAuthenticationRealmCache.Current.RefreshAuthenticationRealm(SPServiceContext.Current);
		}
		if (Guid.TryParse(authenticationRealm, out var result))
		{
			base.OrganizationId = result;
		}
	}

	internal string ConvertSpLoginToUserId(string spUserLogin)
	{
		if (string.IsNullOrEmpty(spUserLogin))
		{
			ULS.SendTraceTag(6902599u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "NullOrEmpty UserLoginName in SharePointAuditRecord: {0}; Operation={1}", spUserLogin, base.Operation);
			return null;
		}
		if (SPUtility.IsWindowsAuthenticationModeLoginName(spUserLogin))
		{
			return spUserLogin;
		}
		try
		{
			return SPClaimEncodingManager.DecodeClaim(spUserLogin).Value;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6882459u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Monitorable, "Exception in DecodeClaim: {0}; Operation={1}", ex.Message, base.Operation);
			return spUserLogin;
		}
	}

	private string ConvertSpUserLoginToUserKey(string spUserLogin)
	{
		try
		{
			return SPUtility.GetFullUserKeyFromFullName(spUserLogin);
		}
		catch (Exception)
		{
			ULS.SendTraceTag(6882462u, ULSCat.msoulscat_WSS_UnifiedAudit, ULSTraceLevel.Unexpected, "Failed to retrive UserKey from {0};Operation={1}.", spUserLogin, base.Operation);
			return "(empty)";
		}
	}

	protected SharePointBaseAuditRecord()
	{
		base.Workload = WorkloadType.SharePoint.ToString();
		Ctor();
	}

	public override void Initialize()
	{
		base.Initialize();
	}

	public override void Validate()
	{
		base.Validate();
		if (!Enum.TryParse<SharePointAuditOperation>(base.Operation, ignoreCase: false, out var _))
		{
			throw new InvalidAuditOperationException(base.RecordType, base.Operation);
		}
		if (!string.IsNullOrEmpty(ItemType) && !Enum.TryParse<Microsoft.Office.Audit.Schema.SharePoint.ItemType>(ItemType, ignoreCase: false, out var _))
		{
			throw new EnumStringValidationException(base.RecordType, "ItemType", ItemType);
		}
		if (!string.IsNullOrEmpty(EventSource) && !Enum.TryParse<Microsoft.Office.Audit.Schema.SharePoint.EventSource>(EventSource, ignoreCase: false, out var _))
		{
			throw new EnumStringValidationException(base.RecordType, "EventSource", EventSource);
		}
	}
}
