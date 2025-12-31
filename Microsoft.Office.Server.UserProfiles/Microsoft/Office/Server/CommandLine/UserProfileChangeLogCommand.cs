using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.CommandLine;

internal class UserProfileChangeLogCommand : CommandBase
{
	private class ExistingUPAValidator : ParameterValidator
	{
		public override string Validate(Field[] fields)
		{
			string text = base.Validate(fields);
			if (text == null && Microsoft.Office.Server.Administration.UserProfileService.Service.Applications[fields[0].Value] == null)
			{
				text = "Invalid UserProfileApplication";
			}
			return text;
		}
	}

	private string k_ParamUPAName = "userprofileapplication";

	private string k_ParamHistory = "daysofhistory";

	private string k_ParamAnniversary = "generateanniversaries";

	public override string HelpMessage => "-" + k_ParamUPAName + " <UserProfileApplication Name> -" + k_ParamHistory + " <number of days> -" + k_ParamAnniversary;

	public override void MakeDefaultParameters()
	{
		base.Parameters.Add(k_ParamUPAName, new Parameter(k_ParamUPAName, new Field(null, required: true), new ExistingUPAValidator()));
		base.Parameters.Add(k_ParamHistory, new Parameter(k_ParamHistory, new Field(null, required: false), new IntegerValidator()));
		base.Parameters.Add(k_ParamAnniversary, new Parameter(k_ParamAnniversary, new Field(null, required: false), null));
	}

	public override void Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = Microsoft.Office.Server.Administration.UserProfileService.Service.Applications[base.Parameters[k_ParamUPAName].GetValue()];
		if (userProfileApplication != null)
		{
			Parameter parameter = base.Parameters[k_ParamHistory];
			Parameter parameter2 = base.Parameters[k_ParamAnniversary];
			if (parameter.IsSpecified)
			{
				userProfileApplication.DaysWorthOfEventsToKeep = int.Parse(parameter.GetValue(), CultureInfo.InvariantCulture);
				userProfileApplication.Update();
			}
			if (parameter2.IsSpecified)
			{
				Microsoft.Office.Server.UserProfiles.UserProfileChangeJob.GenerateAnniversaryEvents(userProfileApplication, SPServiceApplicationUtilities.DefaultPartitionId);
			}
			m_Outcome = Result.Success;
		}
	}
}
