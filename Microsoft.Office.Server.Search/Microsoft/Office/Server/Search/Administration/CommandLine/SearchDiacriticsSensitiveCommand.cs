using System;
using Microsoft.Search.Administration.CommandLine;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.CommandLine;

internal class SearchDiacriticsSensitiveCommand : Microsoft.Search.Administration.CommandLine.CommandBase
{
	internal override string HelpMessage => "    -searchapp <search application name>\r\n            [-setstatus <True|False>] \r\n            [-noreset]\r\n            [-force]";

	internal override void MakeDefaultParameters()
	{
		base.Parameters.Add("ssp", new Microsoft.Search.Administration.CommandLine.Parameter("ssp", new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.ExistingSearchAppValidator()));
		base.Parameters.Add("setstatus", new Microsoft.Search.Administration.CommandLine.Parameter("setstatus", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), new Microsoft.Search.Administration.CommandLine.BooleanValidator()));
		base.Parameters.Add("noreset", new Microsoft.Search.Administration.CommandLine.Parameter("noreset", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), null));
		base.Parameters.Add("force", new Microsoft.Search.Administration.CommandLine.Parameter("force", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), null));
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
			Microsoft.Search.Administration.CommandLine.Parameter parameter = base.Parameters["ssp"];
			string value = parameter.GetValue();
			SearchServiceApplication applicationByName = SearchServiceApplication.GetApplicationByName(value);
			if (applicationByName == null || applicationByName.Status != SPObjectStatus.Online)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
			}
			if (applicationByName.DiacriticSensitive)
			{
				Console.WriteLine(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_DiacriticSensitiveOn));
			}
			else
			{
				Console.WriteLine(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_DiacriticSensitiveOff));
			}
			parameter = base.Parameters["setstatus"];
			if (!parameter.IsSpecified)
			{
				return;
			}
			string value2 = parameter.GetValue();
			bool flag = bool.Parse(value2);
			if (applicationByName.DiacriticSensitive == flag)
			{
				Console.WriteLine(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_NochangeRequired));
				return;
			}
			parameter = base.Parameters["noreset"];
			bool flag2 = !parameter.IsSpecified;
			parameter = base.Parameters["force"];
			if (!flag2 || parameter.IsSpecified || Continue(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_ResetPrompt), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_OperationCanceled)))
			{
				applicationByName.DiacriticSensitive = flag;
				applicationByName.Update();
				if (flag)
				{
					Console.WriteLine(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_DiacriticSensitiveOn));
				}
				else
				{
					Console.WriteLine(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_DiacriticSensitiveOff));
				}
				if (flag2)
				{
					Console.WriteLine(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_ResettingIndex));
					applicationByName.Reset(disableAlerts: true);
				}
			}
		}
		catch (Exception ex)
		{
			m_OutputBuilder.Append(ex.Message);
			m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Error;
		}
	}
}
