using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;

namespace Microsoft.SharePoint.Administration;

[Guid("AA2BC911-3E62-49f7-B65D-78897967956C")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal class SPConfigurationRefreshJobDefinition : SPJobDefinition
{
	internal const string DefaultName = "job-config-refresh";

	public override string DisplayName => SPResource.GetString("TimerJobTitleConfigRefresh");

	public override string Description => SPResource.GetString("SPConfigurationRefreshJobDefinitionJobDescription");

	public SPConfigurationRefreshJobDefinition()
	{
	}

	public SPConfigurationRefreshJobDefinition(string name, SPTimerService service)
		: base(name, service, null, SPJobLockType.None)
	{
	}

	protected override void Validate()
	{
		if (base.IsDisabled)
		{
			throw new SPException(SPResource.GetString("JobCannotBeDisabled", DisplayName));
		}
		base.Validate();
	}

	public override void Delete()
	{
		throw new InvalidOperationException();
	}

	public override void Execute(Guid targetInstanceId)
	{
	}

	public void Execute(ref long newestVersion, Guid? resumeJobId, out bool invalidated, out object jobDefinitionsNew, out object objectsDeleted)
	{
		invalidated = false;
		jobDefinitionsNew = null;
		objectsDeleted = null;
		List<SPPersistedObject> newObjects = new List<SPPersistedObject>();
		List<Guid> deletedObjects = new List<Guid>();
		long newestObjectVersion = SPConstants.InvalidRowVersion;
		invalidated = base.ConfigurationDatabase.RefreshCache(newestVersion, ref newObjects, ref deletedObjects, ref newestObjectVersion);
		if (invalidated)
		{
			SPPersistedObjectCollectionCache.RefreshCache(base.ConfigurationDatabase);
		}
		if (invalidated || resumeJobId.HasValue)
		{
			newestVersion = newestObjectVersion;
			invalidated = SPTimerStore.RefreshTimer(newObjects, deletedObjects, resumeJobId, out jobDefinitionsNew, out objectsDeleted);
		}
	}
}
