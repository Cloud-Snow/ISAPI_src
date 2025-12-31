using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class ActionParameter : Parameter
{
	internal Action Action
	{
		get
		{
			if (string.IsNullOrEmpty(GetValue()))
			{
				return Action.None;
			}
			try
			{
				return (Action)Enum.Parse(typeof(Action), GetValue(), ignoreCase: true);
			}
			catch (ArgumentException)
			{
				return Action.None;
			}
		}
	}

	internal ActionParameter()
		: base("action", new Field(null, required: false), new RegexValidator("^list$|^start$|^stop$|^attachcontentdatabase$|^detachcontentdatabase$|^fullcrawlstart$|^fullcrawlstop$"))
	{
	}

	internal override bool Run(ref StringBuilder output)
	{
		SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
		value = value.Clone() as SPSearchServiceInstance;
		SPObjectStatus status = value.Status;
		try
		{
			if (Action == Action.List)
			{
				List(ref output);
			}
			else if (Action == Action.FullCrawlStart)
			{
				Synchronize(value);
			}
			else if (Action == Action.FullCrawlStop)
			{
				value.GathererApplication.PrimaryGathererProject.StopCatalogCrawl();
			}
			else if (Action != Action.Stop)
			{
				if (Action == Action.Start)
				{
					value.Status = SPObjectStatus.Provisioning;
					try
					{
						value.Update();
					}
					catch (SPUpdatedConcurrencyException)
					{
						value = value.Clone() as SPSearchServiceInstance;
						value.Status = SPObjectStatus.Provisioning;
						value.Update();
					}
				}
				try
				{
					value.Provision();
				}
				catch (SPUpdatedConcurrencyException)
				{
					value = value.Clone() as SPSearchServiceInstance;
					value.Provision();
				}
			}
			else
			{
				value.Status = SPObjectStatus.Unprovisioning;
				try
				{
					value.Update();
				}
				catch (SPUpdatedConcurrencyException)
				{
					value = value.Clone() as SPSearchServiceInstance;
					value.Status = SPObjectStatus.Unprovisioning;
					value.Update();
				}
				try
				{
					value.Unprovision();
				}
				catch (SPUpdatedConcurrencyException)
				{
					value = value.Clone() as SPSearchServiceInstance;
					value.Unprovision();
				}
			}
		}
		catch (Exception ex5)
		{
			output.Append(" ");
			output.Append(string.Format(StringResourceManager.GetString(LocStringId.stsadm_actionfailed), GetValue()));
			output.Append(" ");
			string message = ex5.Message;
			if (string.IsNullOrEmpty(message) && ex5.InnerException != null && !string.IsNullOrEmpty(ex5.InnerException.Message))
			{
				message = ex5.InnerException.Message;
			}
			output.Append(message);
			value.Status = status;
			try
			{
				value.Update();
			}
			catch (SPUpdatedConcurrencyException)
			{
				value = value.Clone() as SPSearchServiceInstance;
				value.Status = status;
				value.Update();
			}
			return false;
		}
		return true;
	}

	private void Synchronize(SPSearchServiceInstance searchServiceInstance)
	{
		if (searchServiceInstance == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoSearchServiceInstanceOnServer), new object[1] { SPServer.Local.Name }));
		}
		if (searchServiceInstance.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.SearchServiceInstanceNoOnline));
		}
		if (!searchServiceInstance.IsConfigurationOnline)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.SearchDatabaseNotOnline));
		}
		searchServiceInstance.Synchronize(installGathererApplication: false, startIncrementalCrawl: false, startFullCrawl: true);
	}

	private void List(ref StringBuilder output)
	{
		if (output == null)
		{
			throw new ArgumentNullException("output");
		}
		SPSearchService service = SPSearchService.GetService(null);
		output.Append(StringResourceManager.GetString(LocStringId.stsadm_FarmServiceAccount));
		output.Append(" ");
		output.AppendLine(service.ProcessIdentity.Username);
		output.Append(StringResourceManager.GetString(LocStringId.stsadm_FarmContentAccessAccount));
		output.Append(" ");
		string value = service.CrawlAccount;
		if (string.IsNullOrEmpty(value))
		{
			value = service.ProcessIdentity.Username;
		}
		output.AppendLine(value);
		output.Append(StringResourceManager.GetString(LocStringId.stsadm_FarmPerformanceLevel));
		output.Append(" ");
		output.AppendLine(service.PerformanceLevel.ToString());
		SPSearchServiceInstance value2 = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
		foreach (SPServiceInstance instance in service.Instances)
		{
			SPSearchServiceInstance sPSearchServiceInstance = instance as SPSearchServiceInstance;
			if (!(sPSearchServiceInstance != null))
			{
				continue;
			}
			output.AppendLine();
			if (value2 == sPSearchServiceInstance)
			{
				output.Append("*");
			}
			output.Append(sPSearchServiceInstance.Server.Name);
			output.AppendLine(":");
			output.Append("  ");
			output.Append(StringResourceManager.GetString(LocStringId.stsadm_Status));
			output.Append(" ");
			output.AppendLine(sPSearchServiceInstance.Status.ToString());
			try
			{
				value = sPSearchServiceInstance.DefaultIndexLocation;
			}
			catch
			{
				value = null;
			}
			if (!string.IsNullOrEmpty(value))
			{
				PrintLongString(output, "  " + StringResourceManager.GetString(LocStringId.stsadm_DefaultIndexLocation) + " ", value);
			}
			if (sPSearchServiceInstance.Status != SPObjectStatus.Disabled)
			{
				try
				{
					value = sPSearchServiceInstance.IndexLocation;
				}
				catch
				{
					value = null;
				}
				PrintLongString(output, "  " + StringResourceManager.GetString(LocStringId.stsadm_IndexLocation) + " ", value);
			}
			if (sPSearchServiceInstance.SearchDatabase != null)
			{
				output.Append("  ");
				output.Append(StringResourceManager.GetString(LocStringId.stsadm_DatabaseServer));
				output.Append(" ");
				output.AppendLine(sPSearchServiceInstance.SearchDatabase.ServiceInstance.NormalizedDataSource);
				output.Append("  ");
				output.Append(StringResourceManager.GetString(LocStringId.stsadm_DatabaseName));
				output.Append(" ");
				output.AppendLine(sPSearchServiceInstance.SearchDatabase.Name);
				output.Append("  ");
				output.Append(StringResourceManager.GetString(LocStringId.stsadm_DatabaseSqlAuthLogin));
				output.Append(" ");
				output.AppendLine(sPSearchServiceInstance.SearchDatabase.Username);
				try
				{
					bool diacriticSensitive = sPSearchServiceInstance.DiacriticSensitive;
					output.Append("  ");
					output.Append(StringResourceManager.GetString(LocStringId.stsadm_DiacriticsSensitiveSearch));
					output.Append(" ");
					output.AppendLine(diacriticSensitive ? StringResourceManager.GetString(LocStringId.stsadm_DiacriticsSensitiveSearchOn) : StringResourceManager.GetString(LocStringId.stsadm_DiacriticsSensitiveSearchOff));
				}
				catch
				{
				}
			}
			Dictionary<string, List<string>> dictionary = new Dictionary<string, List<string>>();
			List<SPWebService> list = new List<SPWebService>();
			list.Add(SPWebService.AdministrationService);
			list.Add(SPWebService.ContentService);
			foreach (SPWebService item in list)
			{
				if (!(item != null))
				{
					continue;
				}
				foreach (SPWebApplication item2 in new SPWebApplicationCollection(item))
				{
					foreach (SPContentDatabase contentDatabase in item2.ContentDatabases)
					{
						if (contentDatabase.SearchServiceInstance == sPSearchServiceInstance)
						{
							string normalizedDataSource = contentDatabase.ServiceInstance.NormalizedDataSource;
							List<string> list2 = null;
							if (dictionary.ContainsKey(normalizedDataSource))
							{
								list2 = dictionary[normalizedDataSource];
							}
							if (list2 == null)
							{
								list2 = new List<string>();
							}
							list2.Add(contentDatabase.Name);
							dictionary[normalizedDataSource] = list2;
						}
					}
				}
			}
			if (dictionary.Count <= 0)
			{
				continue;
			}
			output.Append("  ");
			output.AppendLine(string.Format(StringResourceManager.GetString(LocStringId.stsadm_ContentDatabases), sPSearchServiceInstance.Server.Name));
			foreach (string key in dictionary.Keys)
			{
				output.Append("    ");
				output.Append(StringResourceManager.GetString(LocStringId.stsadm_ContentDatabaseServer));
				output.Append(" ");
				output.AppendLine(key);
				foreach (string item3 in dictionary[key])
				{
					output.Append("      ");
					output.AppendLine(item3);
				}
			}
		}
	}

	private void PrintLongString(StringBuilder output, string description, string longString)
	{
		output.Append(description);
		if (longString == null || longString.Trim().Length == 0)
		{
			output.AppendLine();
			return;
		}
		int length = description.Length;
		if (!string.IsNullOrEmpty(longString) && longString.Length > 79 - length)
		{
			output.AppendLine(longString.Substring(0, 79 - length));
			longString = string.Empty.PadLeft(length) + longString.Substring(79 - length);
			if (longString.Length > 79)
			{
				output.AppendLine(longString.Substring(0, 79));
				longString = string.Empty.PadLeft(length) + longString.Substring(79);
			}
		}
		output.AppendLine(longString);
	}
}
