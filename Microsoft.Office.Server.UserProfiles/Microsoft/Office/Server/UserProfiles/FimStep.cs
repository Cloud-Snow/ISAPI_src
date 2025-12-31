using System;
using System.Collections.Generic;
using System.Globalization;
using System.Management;
using System.Runtime.InteropServices;
using System.Xml;
using Microsoft.Office.Server.UserProfiles.Synchronization;

namespace Microsoft.Office.Server.UserProfiles;

internal class FimStep : Microsoft.Office.Server.UserProfiles.UserProfileImportJob.SyncJobStep
{
	private SynchronizationStage stage;

	private string displayName;

	private string maName;

	protected string profileName;

	public override SynchronizationStage Stage => stage;

	public override string Name => displayName;

	internal Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent ManagementAgent => parentJob.GetManagementAgent(maName);

	public bool SuccessfulFullImport
	{
		get
		{
			if (base.State == SynchronizationState.Idle)
			{
				return profileName.Contains("FULLIMPORT");
			}
			return false;
		}
	}

	public bool SuccessfulFullSync
	{
		get
		{
			if (base.State == SynchronizationState.Idle)
			{
				return profileName.Contains("FULLSYNC");
			}
			return false;
		}
	}

	public FimStep(Microsoft.Office.Server.UserProfiles.UserProfileImportJob parentJob, bool disabled, SynchronizationStage stage, string displayName, string maName, string profileName)
		: base(parentJob, disabled)
	{
		this.stage = stage;
		this.displayName = displayName;
		this.maName = maName;
		this.profileName = profileName;
	}

	protected override SynchronizationState Execute()
	{
		using Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent managementAgent = ManagementAgent;
		if (managementAgent == null)
		{
			throw new InvalidOperationException();
		}
		try
		{
			string text = managementAgent.Execute(profileName);
			if (text == "call-failure:0x800706BE")
			{
				return SynchronizationState.Running;
			}
			if (text == "no-start-ma-already-running" && IsLastResultValid(managementAgent))
			{
				return SynchronizationState.Running;
			}
			SynchronizationState synchronizationState = SynchronizationStatus.ComputeStringState(text);
			if (synchronizationState == SynchronizationState.Error)
			{
				throw new InvalidOperationException(text);
			}
			return synchronizationState;
		}
		catch (ManagementException)
		{
			parentJob.RecycleManagementAgents();
			throw;
		}
		catch (COMException)
		{
			return SynchronizationState.Running;
		}
	}

	protected override void PostExecute(Microsoft.Office.Server.UserProfiles.UserProfileImportJob.RunResult runResult)
	{
		if (runResult.state == SynchronizationState.Idle)
		{
			if (profileName.Contains("FULLIMPORT"))
			{
				parentJob.RunAsFullImport.Remove(Name);
			}
			else if (profileName.Contains("FULLSYNC"))
			{
				parentJob.RunAsFullSync.Remove(Name);
			}
		}
		else if (runResult.state == SynchronizationState.Error && profileName.Contains("DELTAIMPORT") && (runResult.lastFailure == "stopped-error-limit" || runResult.lastFailure == "no-start-full-import-required"))
		{
			parentJob.RunAsFullImport.Add(Name);
			profileName = profileName.Replace("DELTAIMPORT", "FULLIMPORT");
			stage = Microsoft.Office.Server.UserProfiles.UserProfileImportJob.MakeFull(stage);
		}
	}

	protected override void Cancel()
	{
		using Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent managementAgent = ManagementAgent;
		if (IsLastResultValid(managementAgent))
		{
			string text = managementAgent.Stop();
			if (text != "success" && text != "ma-not-running")
			{
				throw new InvalidOperationException(text);
			}
		}
	}

	protected override void UpdateRunStatus(ref int adds, ref int updates, ref int deletes, ref int nochanges, ref int failures, Microsoft.Office.Server.UserProfiles.UserProfileImportJob.RunResult runResult)
	{
		Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent managementAgent = ManagementAgent;
		checked
		{
			try
			{
				if (!IsLastResultValid(managementAgent))
				{
					if (runResult != null)
					{
						runResult.state = SynchronizationState.Canceled;
						string text = managementAgent.RunStartTime();
						if (!string.IsNullOrEmpty(text))
						{
							DateTime.TryParse(text, out runResult.endTime);
						}
					}
					return;
				}
				if (runResult != null)
				{
					string text2 = managementAgent.RunStatus();
					SynchronizationState synchronizationState = (runResult.state = SynchronizationStatus.ComputeStringState(text2));
					if (synchronizationState == SynchronizationState.Error)
					{
						runResult.lastFailure = text2;
					}
					if (synchronizationState != SynchronizationState.Running)
					{
						string text3 = managementAgent.RunEndTime();
						if (!string.IsNullOrEmpty(text3))
						{
							runResult.endTime = DateTime.Parse(text3, CultureInfo.InvariantCulture);
						}
					}
				}
				string text4 = managementAgent.RunDetails();
				if (string.IsNullOrEmpty(text4) || text4[0] != '<')
				{
					throw new InvalidOperationException(text4);
				}
				XmlDocument xmlDocument = Microsoft.Office.Server.UserProfiles.Helpers.LoadXmlDocument(text4);
				adds = 0;
				nochanges = 0;
				updates = 0;
				deletes = 0;
				failures = 0;
				XmlNodeList xmlNodeList = xmlDocument.SelectNodes("/run-history/run-details/step-details");
				foreach (XmlNode item in xmlNodeList)
				{
					adds += GetSafeInt(item.SelectSingleNode("staging-counters/stage-add"));
					updates += GetSafeInt(item.SelectSingleNode("staging-counters/stage-update"));
					deletes += GetSafeInt(item.SelectSingleNode("staging-counters/stage-delete"));
					nochanges += GetSafeInt(item.SelectSingleNode("staging-counters/stage-no-change"));
					failures += GetSafeInt(item.SelectSingleNode("staging-counters/stage-failure"));
					adds += GetSafeInt(item.SelectSingleNode("export-counters/export-add"));
					updates += GetSafeInt(item.SelectSingleNode("export-counters/export-update"));
					deletes += GetSafeInt(item.SelectSingleNode("export-counters/export-delete"));
					nochanges += GetSafeInt(item.SelectSingleNode("export-counters/export-no-change"));
					failures += GetSafeInt(item.SelectSingleNode("export-counters/export-failure"));
					XmlNodeList xmlNodeList2 = item.SelectNodes("outbound-flow-counters");
					foreach (XmlNode item2 in xmlNodeList2)
					{
						XmlAttribute xmlAttribute = item2.Attributes["ma"];
						if (xmlAttribute != null && !xmlAttribute.Value.Equals("ILMMA"))
						{
							adds += GetSafeInt(item2.SelectSingleNode("provisioned-add-flow"));
						}
					}
				}
			}
			catch (ManagementException)
			{
				parentJob.RecycleManagementAgents();
				throw;
			}
			catch (COMException)
			{
				parentJob.RecycleManagementAgents();
				throw;
			}
			finally
			{
				managementAgent?.Dispose();
			}
		}
	}

	protected override bool CanRetry(SynchronizationState state, string lastFailure)
	{
		if (profileName.Contains("SYNC"))
		{
			return false;
		}
		return true;
	}

	protected override void InitResources(IDictionary<string, int> resources)
	{
		switch (stage)
		{
		case SynchronizationStage.ActiveDirectoryImport:
		case SynchronizationStage.LdapDirectoryImport:
		case SynchronizationStage.ActiveDirectoryFullImport:
		case SynchronizationStage.LdapDirectoryFullImport:
			resources.Add("FIM", 2);
			break;
		case SynchronizationStage.LdapDirectoryExport:
		case SynchronizationStage.ActiveDirectoryExport:
			resources.Add("FIM", 1);
			break;
		case SynchronizationStage.MossImport:
		case SynchronizationStage.MossFullImport:
			resources.Add("FIM", 1);
			resources.Add("MOSS", 1);
			break;
		case SynchronizationStage.MossExport:
			resources.Add("FIM", 1);
			resources.Add("MOSS", 1);
			break;
		case SynchronizationStage.BusinessDataCatalogImport:
		case SynchronizationStage.BusinessDataCatalogFullImport:
			resources.Add("FIM", 1);
			resources.Add("MOSS", 1);
			break;
		case SynchronizationStage.ActiveDirectorySync:
		case SynchronizationStage.LdapDirectorySync:
		case SynchronizationStage.ActiveDirectoryResourceSync:
		case SynchronizationStage.MossSync:
		case SynchronizationStage.BusinessDataCatalogSync:
		case SynchronizationStage.ActiveDirectoryFullSync:
		case SynchronizationStage.ActiveDirectoryResourceFullSync:
		case SynchronizationStage.LdapDirectoryFullSync:
		case SynchronizationStage.MossFullSync:
		case SynchronizationStage.BusinessDataCatalogFullSync:
			resources.Add("FIM", 8);
			break;
		}
		resources.Add(maName, 1);
	}

	private static int GetSafeInt(XmlNode elem)
	{
		if (elem == null)
		{
			return 0;
		}
		return int.Parse(elem.InnerText, CultureInfo.InvariantCulture);
	}

	private bool IsLastResultValid(Microsoft.Office.Server.UserProfiles.Synchronization.ManagementAgent ma)
	{
		if (ma == null)
		{
			return false;
		}
		string text = ma.RunProfile();
		if (string.IsNullOrEmpty(text))
		{
			return false;
		}
		return string.CompareOrdinal(text, profileName) == 0;
	}
}
