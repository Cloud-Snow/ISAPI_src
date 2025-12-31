namespace Microsoft.Office.Server.Audience;

/// <summary>Indicates the status of the <see cref="M:Microsoft.Office.Server.Audience.AudienceJob.RunAudienceJob(System.String[])" /> method call.</summary>
public enum AudienceJobReturnCode
{
	/// <summary>Audience job was successful.</summary>
	AUDIENCEJOB_JOBRUN,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_INPUTPARAM_FORMAT_ERROR,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_INPUTPARAM_SITEGUID_ERROR,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_INPUTPARAM_VALUE_ERROR,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_NOPORTALSITE_ERROR,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_SQLACCESS_ERROR,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_GETPORTALINFO_ERROR,
	/// <summary>Indicates an error when running the audience job.</summary>
	AUDIENCEJOB_UNEXPECT_ERROR
}
