using System;
using System.Diagnostics;
using System.Reflection;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Upgrade;

internal abstract class BaseDatabaseSequence : SPDatabaseSequence, IBuildVersioned
{
	private const string Moss2010RtmDotBuild = "14.0.4756.1000";

	private static readonly Version Moss2010RtmVersion = new Version("14.0.4756.1000");

	private static readonly Guid BuildVersionId = Guid.Empty;

	private static Version s_verCurrentBuild;

	public static Version ExecutingAssemblyVersion
	{
		get
		{
			if (null == s_verCurrentBuild)
			{
				s_verCurrentBuild = new Version(FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).FileVersion);
			}
			return s_verCurrentBuild;
		}
	}

	public virtual Version TargetBuildVersion => ExecutingAssemblyVersion;

	public virtual Version BuildVersion
	{
		get
		{
			return GetVersion(BuildVersionId, null);
		}
		set
		{
			SetVersion(BuildVersionId, value);
		}
	}

	public virtual Version MinSupportedBuildVersion => Moss2010RtmVersion;

	public override bool PlaceHolderSequence => 0 == base.Actions.Count;

	internal static string SqlScriptPath => SPUtility.GetCurrentGenericSetupPath("Template\\SQL\\SPS\\");
}
