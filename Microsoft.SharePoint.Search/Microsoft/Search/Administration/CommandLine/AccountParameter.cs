using System.Security.Principal;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class AccountParameter : Parameter
{
	private ActionParameter dependentParameter;

	internal override bool IsMissing
	{
		get
		{
			SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
			if ((value != null && value.Service != null && (value.Service as SPWindowsService).ProcessIdentity != null && (SPServer.LocalServerRole == SPServerRole.SingleServer || (value.Service as SPWindowsService).ProcessIdentity.CurrentIdentityType == IdentityType.SpecificUser)) || (dependentParameter != null && (dependentParameter.Action != Action.Start || !dependentParameter.IsSpecified)))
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
			return SearchAdminUtils.GetIdentityType(value);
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

	internal AccountParameter(ActionParameter dependentParameter, string name, bool requiredByDefault)
		: base(name, new Field(null, requiredByDefault), new AccountValidator())
	{
		this.dependentParameter = dependentParameter;
	}
}
