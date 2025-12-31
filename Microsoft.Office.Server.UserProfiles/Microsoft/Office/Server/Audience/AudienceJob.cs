using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Provides a method to start and stop full and incremental audience compilations </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AudienceJob
{
	private AudienceJob()
	{
	}

	/// <summary>The main entry method to run audience jobs.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.Audience.AudienceJobReturnCode" /> value indicating the status code.</returns>
	/// <param name="args">Takes the following four arguments:ApplicationIDFlag: 1 = start, 0 = stop (required)Flag: 1 = full, 0 = incremental (optional, default = 0Audience name (optional; if null or not supplied, all audiences are run)</param>
	public static int RunAudienceJob(string[] args)
	{
		int result = 7;
		try
		{
			result = InternalRunAudienceJob(args);
		}
		catch (Exception ex)
		{
			ULSEvent.eventSpsAudienceCompilationFailed.Send(ex.Message);
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Unexpected exception happened in audience calculation: " + ex.Message + ". StartTime={0}", DateTime.Now);
		}
		return result;
	}

	internal static int InternalRunAudienceJob(string[] args)
	{
		int num = Microsoft.Office.Server.Audience.AudienceCalGlobal.INCRECRAWL_FLAG;
		string text = null;
		Thread thread = null;
		int num2 = args.Length;
		if (num2 < 2)
		{
			Console.WriteLine("AudienceJob.exe <Application Id> <Command> [Crawl Type] [Audience Name]\r\n\tApplication Id: Guid corresponding to UserProfile application\r\n\tCommand: 1 = Start, 0 = Stop\r\n\tCrawl Type: 1 = Full, 0 = Incremental (default = 1)\r\n\tAudience Name: Specific audience to compile (default = all)\r\n");
			Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
			if (value != null)
			{
				foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in value.Applications)
				{
					Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "Application Id for {0}: {1}", new object[2] { application.Name, application.Id }));
				}
			}
			ULSEvent.eventSpsAudienceCompilationError.Send();
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Job input param meters are not correct, should pass in ApplicationId, start/stop flag, Job start threshold, Full/Inc computing. Job will not start. LogTime={0}", DateTime.Now);
			return 1;
		}
		Guid guid;
		try
		{
			guid = new Guid(args[0]);
		}
		catch
		{
			ULSEvent.eventSpsAudienceCompilationError.Send();
			Console.WriteLine("Application Id parameter is not a valid Guid.");
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Job input parameters are not correct, ApplicationId which is the first input param is not correct. LogTime={0}", DateTime.Now);
			return 2;
		}
		int num3;
		try
		{
			num3 = Convert.ToInt16(args[1], NumberFormatInfo.InvariantInfo);
			Console.WriteLine("Command (Start/Stop) = {0}", num3);
		}
		catch
		{
			ULSEvent.eventSpsAudienceCompilationError.Send();
			Console.WriteLine("Command parameter is not a valid value (Stop = 0, Start = 1).");
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Job input param meters are not correct, Start/Stop which is second input param, correct value is either 1 for start or 0 for stop. LogTime={0}", DateTime.Now);
			return 3;
		}
		if (num3 != Microsoft.Office.Server.Audience.AudienceCalGlobal.START_FLAG && num3 != Microsoft.Office.Server.Audience.AudienceCalGlobal.STOP_FLAG)
		{
			Console.WriteLine("Command parameter is not a valid value (Stop = 0, Start = 1).");
			ULSEvent.eventSpsAudienceCompilationError.Send();
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Job Second input param (start/stop flag) is not correct, correct value is either 1 for start or 0 for stop; job will not start. LogTime={0}", DateTime.Now);
			return 3;
		}
		if (num2 > 2)
		{
			try
			{
				num = Convert.ToInt16(args[2], NumberFormatInfo.InvariantInfo);
			}
			catch
			{
				Console.WriteLine("Crawl type parameter is not a valid value (Incremental = 0, Full = 1).");
				Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceJob: the input param (fourth param) is out of range: Full crawl=1, Incremental Crawl=2. Job will start with default to incremental. ");
			}
		}
		if (num != Microsoft.Office.Server.Audience.AudienceCalGlobal.FULLCRAWL_FLAG && num != Microsoft.Office.Server.Audience.AudienceCalGlobal.INCRECRAWL_FLAG)
		{
			Console.WriteLine("Crawl type parameter is not a valid value (Incremental = 0, Full = 1).");
			Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceJob: the input param (fourth param) is out of range: correct value should be either Full crawl=1, Incremental Crawl=0, no other value, will default to incremental. ");
		}
		if (num2 > 3)
		{
			text = args[3];
		}
		Guid partitionID = SPServiceApplicationUtilities.DefaultPartitionId;
		if (num2 > 4)
		{
			partitionID = new Guid(args[4]);
		}
		Console.WriteLine("ApplicationId = " + guid.ToString());
		Console.WriteLine("Command =" + num3);
		Console.WriteLine("Crawl Type =" + num);
		Console.WriteLine("Audience Name = " + text);
		Console.WriteLine("PartitionID = " + partitionID.ToString());
		try
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = SPFarm.Local.GetObject(guid) as Microsoft.Office.Server.Administration.UserProfileApplication;
			if (null == userProfileApplication)
			{
				ULSEvent.eventSpsAudienceCompilationError.Send();
				Console.WriteLine("No UserProfileApplication, cancel job.");
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceJob: No corresponding UserProfileApplication, job will not start. ");
				return 4;
			}
		}
		catch (SqlException ex)
		{
			ULSEvent.eventSpsAudienceCompilationError.Send();
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical topology can't be read. StartTime={0}, error={1}.", DateTime.Now, ex.Message);
			return 5;
		}
		catch (Exception ex2)
		{
			try
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical topology can't be read. StartTime={0}, error={1}.", DateTime.Now, ex2.Message);
			}
			catch (SqlException)
			{
				ULSEvent.eventSpsAudienceCompilationError.Send();
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical topology sql error. StartTime={0}", DateTime.Now);
				return 5;
			}
			catch
			{
			}
			ULSEvent.eventSpsAudienceCompilationError.Send();
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical topology can't be read. StartTime={0}", DateTime.Now);
			return 6;
		}
		ManualResetEvent manualResetEvent = null;
		try
		{
			manualResetEvent = new ManualResetEvent(initialState: false);
			if (manualResetEvent == null)
			{
				ULSEvent.eventSpsAudienceCompilationError.Send();
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical synchronization object can't be created. StartTime={0}", DateTime.Now);
				throw new OutOfMemoryException(StringResourceManager.GetString("Exception_AudienceJob_cs0"));
			}
			if (num3 == Microsoft.Office.Server.Audience.AudienceCalGlobal.STOP_FLAG)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass audienceJobClass = new Microsoft.Office.Server.Audience.AudienceJobClass(guid, null, num, manualResetEvent, partitionID);
				thread = new Thread(audienceJobClass.GoCancel);
				if (thread == null)
				{
					ULSEvent.eventSpsAudienceCompilationError.Send();
					Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical thread object can't be created. StartTime={0}", DateTime.Now);
					throw new OutOfMemoryException(StringResourceManager.GetString("Exception_AudienceJob_cs1"));
				}
				thread.Start();
			}
			else
			{
				if (text == null)
				{
					if (thread == null)
					{
						Microsoft.Office.Server.Audience.AudienceJobClass audienceJobClass2 = new Microsoft.Office.Server.Audience.AudienceJobClass(guid, null, num, manualResetEvent, partitionID);
						thread = new Thread(audienceJobClass2.Go);
					}
				}
				else if (thread == null)
				{
					Microsoft.Office.Server.Audience.AudienceJobClass audienceJobClass3 = new Microsoft.Office.Server.Audience.AudienceJobClass(guid, text, num, manualResetEvent, partitionID);
					thread = new Thread(audienceJobClass3.GoSingle);
				}
				if (thread == null)
				{
					ULSEvent.eventSpsAudienceCompilationError.Send();
					Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, critical thread object can't be created. StartTime={0}", DateTime.Now);
					throw new OutOfMemoryException(StringResourceManager.GetString("Exception_AudienceJob_cs1"));
				}
				thread.Start();
			}
			thread.Join();
		}
		catch (Exception ex4)
		{
			ULSEvent.eventSpsAudienceCompilationFailed.Send(ex4.Message);
			Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("Failed to start the process, exception: " + ex4.Message + ". StartTime={0}", DateTime.Now);
			return 7;
		}
		finally
		{
			if (manualResetEvent != null)
			{
				manualResetEvent.Close();
				manualResetEvent = null;
			}
		}
		return 0;
	}
}
