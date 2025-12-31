using System;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.CommandLine;

internal class ProfileDeleteHandler : CommandBase
{
	public override string HelpMessage => "-type <Full Assembly Path>";

	public override void MakeDefaultParameters()
	{
		base.Parameters.Add("type", new Parameter("type", new Field(null, required: true), new Microsoft.Office.Server.CommandLine.ProfileDeleteHandlerValidator()));
	}

	public override void Execute()
	{
		m_OutputBuilder.Append(StringResourceManager.GetString("ProfileDeleteCommandLine_Executing") + "\n");
		SPService value = SPFarm.Local.Services.GetValue<SPWebService>(string.Empty);
		Microsoft.Office.Server.UserProfiles.MySiteCleanupJob value2 = value.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.MySiteCleanupJob>(Microsoft.Office.Server.UserProfiles.MySiteCleanupJob.DefaultJobName);
		m_OutputBuilder.Append(StringResourceManager.GetString("ProfileDeleteCommandLine_OldHandler") + " " + value2.ProfileDeleteEventHandler.ToString() + "\n");
		Type type = Type.GetType(base.Parameters["type"].GetValue(), throwOnError: false, ignoreCase: true);
		m_OutputBuilder.Append(StringResourceManager.GetString("ProfileDeleteCommandLine_NewHandler") + " " + type.ToString() + "\n");
		value2.ProfileDeleteEventHandler = type;
		value2.Update();
		m_OutputBuilder.Append(StringResourceManager.GetString("ProfileDeleteCommandLine_Complete") + "\n");
	}
}
