using System.Security.Principal;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class AccountParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	private Microsoft.Search.Administration.CommandLine.ActionParameter dependentParameter;

	internal override bool IsMissing
	{
		get
		{
			SearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>();
			if ((value != null && value.Service != null && (value.Service as SPWindowsService).ProcessIdentity != null && (SPServer.LocalServerRole == SPServerRole.SingleServer || (value.Service as SPWindowsService).ProcessIdentity.CurrentIdentityType == IdentityType.SpecificUser)) || (dependentParameter != null && (dependentParameter.Action != Microsoft.Search.Administration.CommandLine.Action.Start || !dependentParameter.IsSpecified)))
			{
				m_Fields[0].Required = false;
			}
			return base.IsMissing;
		}
	}

	internal IdentityType IdentityType
	{
		get
		{
			string value = m_Fields[0].Value;
			return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(value);
		}
	}

	internal bool NeedPassword
	{
		get
		{
			try
			{
				return base.IsSpecified && !string.IsNullOrEmpty(GetValue()) && IdentityType == IdentityType.SpecificUser;
			}
			catch (IdentityNotMappedException)
			{
				return false;
			}
		}
	}

	internal AccountParameter(Microsoft.Search.Administration.CommandLine.ActionParameter dependentParameter, string name, bool requiredByDefault)
		: base(name, new Microsoft.Search.Administration.CommandLine.Field(null, requiredByDefault), new Microsoft.Search.Administration.CommandLine.AccountValidator())
	{
		this.dependentParameter = dependentParameter;
	}
}
