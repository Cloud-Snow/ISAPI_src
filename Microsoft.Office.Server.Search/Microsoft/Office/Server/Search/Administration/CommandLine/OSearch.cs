using System;
using Microsoft.Office.Server.Utilities;
using Microsoft.Search.Administration.CommandLine;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.CommandLine;

internal class OSearch : Microsoft.Search.Administration.CommandLine.CommandBase
{
	internal override string HelpMessage => "\r\n    [-action <list|start|stop>] required parameters for 'start' (if not\r\n              already set): farmcontactemail, service credentials\r\n    [-f (suppress prompts)]\r\n    [-farmcontactemail <email>]\r\n    [-farmperformancelevel <Reduced|PartlyReduced|Maximum>]\r\n    [-farmserviceaccount <DOMAIN\\name> (service credentials)]\r\n    [-farmservicepassword <password>]\r\n    [-defaultindexlocation <directory>]\r\n    [-propagationlocation <directory>]";

	internal override void MakeDefaultParameters()
	{
		Microsoft.Search.Administration.CommandLine.ActionParameter actionParameter = new Microsoft.Search.Administration.CommandLine.ActionParameter();
		base.Parameters.Add("f", new Microsoft.Search.Administration.CommandLine.Parameter("f", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), null));
		base.Parameters.Add("action", actionParameter);
		base.Parameters.Add("role", new Microsoft.Search.Administration.CommandLine.RoleParameter(actionParameter));
		base.Parameters.Add("farmcontactemail", new Microsoft.Search.Administration.CommandLine.ContactEMailParameter(actionParameter));
		base.Parameters.Add("defaultindexlocation", new Microsoft.Search.Administration.CommandLine.Parameter("defaultindexlocation", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), new Microsoft.Search.Administration.CommandLine.LocationValidator()));
		Microsoft.Search.Administration.CommandLine.AccountParameter accountParameter = new Microsoft.Search.Administration.CommandLine.AccountParameter(actionParameter, "farmserviceaccount", requiredByDefault: true);
		base.Parameters.Add("farmserviceaccount", accountParameter);
		base.Parameters.Add("farmservicepassword", new Microsoft.Search.Administration.CommandLine.PasswordParameter(accountParameter, "farmservicepassword"));
		base.Parameters.Add("farmperformancelevel", new Microsoft.Search.Administration.CommandLine.PerformanceLevelParameter());
	}

	internal override void Execute()
	{
		m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Success;
		try
		{
			if (SPServer.Local == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoFarm));
			}
			Microsoft.Search.Administration.CommandLine.ActionParameter actionParameter = base.Parameters["action"] as Microsoft.Search.Administration.CommandLine.ActionParameter;
			if (actionParameter.IsSpecified && actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.List)
			{
				if (!actionParameter.Run(ref m_OutputBuilder))
				{
					m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Error;
				}
				return;
			}
			SearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>();
			if (value == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchService));
			}
			value = value.Clone() as SearchServiceInstance;
			SearchService searchService = value.Service as SearchService;
			Microsoft.Search.Administration.CommandLine.Parameter parameter = null;
			if (actionParameter.IsSpecified && actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.Stop)
			{
				parameter = base.Parameters["f"];
				if (!parameter.IsSpecified && !Continue(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_Search_StopPrompt), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_OperationCanceled)))
				{
					return;
				}
			}
			bool flag = false;
			Microsoft.Search.Administration.CommandLine.AccountParameter accountParameter = base.Parameters["farmserviceaccount"] as Microsoft.Search.Administration.CommandLine.AccountParameter;
			if (!actionParameter.IsSpecified || actionParameter.Action != Microsoft.Search.Administration.CommandLine.Action.Stop)
			{
				parameter = base.Parameters["farmperformancelevel"];
				if (parameter.IsSpecified)
				{
					searchService.PerformanceLevel = (parameter as Microsoft.Search.Administration.CommandLine.PerformanceLevelParameter).PerformanceLevel;
					searchService.Update();
				}
				parameter = base.Parameters["farmcontactemail"];
				if (parameter.IsSpecified)
				{
					string value2 = parameter.GetValue();
					searchService.ContactEmail = value2;
					searchService.Update();
				}
				parameter = base.Parameters["defaultindexlocation"];
				if (parameter.IsSpecified)
				{
					string value3 = parameter.GetValue();
					if (!string.IsNullOrEmpty(value3))
					{
						Console.WriteLine(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_Search_DefaultIndexLocation)));
						value.DefaultIndexLocation = value3;
						value.Update();
					}
				}
				parameter = base.Parameters["role"];
				if (parameter.IsSpecified)
				{
					Console.WriteLine("The -Role option is obsolete.");
				}
				if (accountParameter.IsSpecified)
				{
					string value4 = accountParameter.GetValue();
					string text = null;
					IdentityType identityType = accountParameter.IdentityType;
					if (identityType == IdentityType.SpecificUser)
					{
						parameter = base.Parameters["farmservicepassword"];
						if (parameter.IsSpecified)
						{
							text = parameter.GetValue();
							string value5 = SspUtility.ValidateSspCredentials(value4, text);
							if (!string.IsNullOrEmpty(value5))
							{
								m_OutputBuilder.Append(value5);
								m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Error;
								return;
							}
						}
					}
					bool flag2 = false;
					SPProcessIdentity processIdentity = searchService.ProcessIdentity;
					if (processIdentity.CurrentIdentityType != identityType || (processIdentity.CurrentIdentityType == IdentityType.SpecificUser && !string.Equals(processIdentity.Username, value4, StringComparison.OrdinalIgnoreCase)))
					{
						flag2 = true;
					}
					processIdentity.CurrentIdentityType = identityType;
					processIdentity.Username = ((identityType == IdentityType.SpecificUser) ? value4 : null);
					if (text != null && identityType == IdentityType.SpecificUser)
					{
						flag2 |= processIdentity.SetPassword(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SecureStringFromString(text));
					}
					processIdentity.Update();
					searchService.Update();
					if (flag2)
					{
						Microsoft.Office.Server.Search.Administration.SearchAdminUtils.DeployServiceInstances(searchService, reProvisionLocal: false);
					}
				}
			}
			if (!actionParameter.IsSpecified && (value.Status != SPObjectStatus.Online || !accountParameter.IsSpecified))
			{
				return;
			}
			if (!actionParameter.Run(ref m_OutputBuilder))
			{
				m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Error;
				return;
			}
			Microsoft.Search.Administration.CommandLine.Action action = actionParameter.Action;
			if (action == Microsoft.Search.Administration.CommandLine.Action.Stop)
			{
				m_OutputBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.StoppedOSearch));
			}
			else
			{
				m_OutputBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.StartedOSearch));
			}
		}
		catch (Exception ex)
		{
			m_OutputBuilder.Append(ex.Message);
			m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Error;
		}
	}
}
