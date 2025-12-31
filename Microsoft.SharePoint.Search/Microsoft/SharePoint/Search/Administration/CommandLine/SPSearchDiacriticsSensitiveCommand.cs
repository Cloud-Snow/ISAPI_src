using System;
using System.Globalization;
using Microsoft.Search.Administration.CommandLine;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Search.Administration.CommandLine;

internal class SPSearchDiacriticsSensitiveCommand : CommandBase
{
	internal override string HelpMessage => "    [-setstatus <True|False>] \r\n            [-noreset]\r\n            [-force]";

	internal override void MakeDefaultParameters()
	{
		base.Parameters.Add("setstatus", new Parameter("setstatus", new Field(null, required: false), new BooleanValidator()));
		base.Parameters.Add("noreset", new Parameter("noreset", new Field(null, required: false), null));
		base.Parameters.Add("force", new Parameter("force", new Field(null, required: false), null));
	}

	internal override void Execute()
	{
		m_Outcome = Result.Success;
		try
		{
			if (SPServer.Local == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
			}
			SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
			if (value == null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoSearchServiceInstanceOnServer), new object[1] { SPServer.Local.Name }));
			}
			if (value.Status != SPObjectStatus.Online)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.SearchServiceInstanceNoOnline));
			}
			if (value.DiacriticSensitive)
			{
				Console.WriteLine(StringResourceManager.GetString(LocStringId.stsadm_DiacriticSensitiveOn));
			}
			else
			{
				Console.WriteLine(StringResourceManager.GetString(LocStringId.stsadm_DiacriticSensitiveOff));
			}
			if (value.Status != SPObjectStatus.Online)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.SearchServiceInstanceNoOnline));
			}
			Parameter parameter = base.Parameters["setstatus"];
			if (!parameter.IsSpecified)
			{
				return;
			}
			string value2 = parameter.GetValue();
			bool flag = bool.Parse(value2);
			if (value.DiacriticSensitive == flag)
			{
				Console.WriteLine(StringResourceManager.GetString(LocStringId.stsadm_NochangeRequired));
				return;
			}
			parameter = base.Parameters["noreset"];
			bool flag2 = !parameter.IsSpecified;
			parameter = base.Parameters["force"];
			if (!flag2 || parameter.IsSpecified || Continue(StringResourceManager.GetString(LocStringId.stsadm_ResetPrompt), StringResourceManager.GetString(LocStringId.stsadm_OperationCanceled)))
			{
				value.UpdateDiacriticSensitive(flag);
				if (flag)
				{
					Console.WriteLine(StringResourceManager.GetString(LocStringId.stsadm_DiacriticSensitiveOn));
				}
				else
				{
					Console.WriteLine(StringResourceManager.GetString(LocStringId.stsadm_DiacriticSensitiveOff));
				}
				if (flag2)
				{
					Console.WriteLine(StringResourceManager.GetString(LocStringId.stsadm_ResettingIndex));
					value.GathererApplication.Reset();
				}
			}
		}
		catch (Exception ex)
		{
			m_OutputBuilder.Append(ex.Message);
			m_Outcome = Result.Error;
		}
	}
}
