using System;
using System.Text;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class ActionParameter : Microsoft.Search.Administration.CommandLine.Parameter
{
	internal Microsoft.Search.Administration.CommandLine.Action Action
	{
		get
		{
			if (string.IsNullOrEmpty(GetValue()))
			{
				return Microsoft.Search.Administration.CommandLine.Action.None;
			}
			try
			{
				return (Microsoft.Search.Administration.CommandLine.Action)Enum.Parse(typeof(Microsoft.Search.Administration.CommandLine.Action), GetValue(), ignoreCase: true);
			}
			catch (ArgumentException)
			{
				return Microsoft.Search.Administration.CommandLine.Action.None;
			}
		}
	}

	internal ActionParameter()
		: base("action", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), new Microsoft.Search.Administration.CommandLine.RegexValidator("^list$|^start$|^stop$"))
	{
	}

	internal override bool Run(ref StringBuilder output)
	{
		SearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>();
		value = value.Clone() as SearchServiceInstance;
		SPObjectStatus status = value.Status;
		try
		{
			if (Action == Microsoft.Search.Administration.CommandLine.Action.List)
			{
				List(ref output);
			}
			else if (Action != Microsoft.Search.Administration.CommandLine.Action.Stop)
			{
				if (Action == Microsoft.Search.Administration.CommandLine.Action.Start)
				{
					value.Status = SPObjectStatus.Provisioning;
					try
					{
						value.Update();
					}
					catch (SPUpdatedConcurrencyException)
					{
						value = value.Clone() as SearchServiceInstance;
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
					value = value.Clone() as SearchServiceInstance;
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
					value = value.Clone() as SearchServiceInstance;
					value.Status = SPObjectStatus.Unprovisioning;
					value.Update();
				}
				try
				{
					value.Unprovision();
				}
				catch (SPUpdatedConcurrencyException)
				{
					value = value.Clone() as SearchServiceInstance;
					value.Unprovision();
				}
			}
		}
		catch (Exception ex5)
		{
			output.Append(" ");
			output.Append(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_actionfailed), GetValue()));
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
				value = value.Clone() as SearchServiceInstance;
				value.Status = status;
				value.Update();
			}
			return false;
		}
		return true;
	}

	private void List(ref StringBuilder output)
	{
		if (output == null)
		{
			throw new ArgumentNullException("output");
		}
		SearchService service = SearchService.GetService(null);
		output.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_ContactEmail));
		output.Append(" ");
		output.AppendLine(service.ContactEmail);
		output.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_FarmServiceAccount));
		output.Append(" ");
		output.AppendLine(service.ProcessIdentity.Username);
		output.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_FarmPerformanceLevel));
		output.Append(" ");
		output.AppendLine(service.PerformanceLevel.ToString());
		SearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>();
		foreach (SPServiceInstance instance in service.Instances)
		{
			SearchServiceInstance searchServiceInstance = instance as SearchServiceInstance;
			if (searchServiceInstance != null)
			{
				output.AppendLine();
				if (value == searchServiceInstance)
				{
					output.Append("*");
				}
				output.Append(searchServiceInstance.Server.Name);
				output.AppendLine(":");
				output.Append("  ");
				output.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_Status));
				output.Append(" ");
				output.AppendLine(searchServiceInstance.Status.ToString());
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
