using System;
using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.ConversionServices.Service;

[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
public abstract class ConversionServiceApplicationBackupAttribute : IisWebServiceApplicationBackupBehaviorAttribute
{
	internal ConversionServiceApplicationBackupAttribute()
	{
	}

	public override bool OnPrepareBackup(object sender, SPBackupInformation args)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		ConversionServiceApplication conversionServiceApplication = (ConversionServiceApplication)base.ServiceApplication;
		if (conversionServiceApplication.QueueJob != null)
		{
			args.SetParameter("TimerJobFrequency", conversionServiceApplication.QueueJob.Frequency.Ticks.ToString(CultureInfo.InvariantCulture));
		}
		return base.OnPrepareBackup(sender, args);
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		ConversionServiceApplication conversionServiceApplication = (ConversionServiceApplication)base.ServiceApplication;
		args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, "{0:T}: OnPostRestore begin core", new object[1] { conversionServiceApplication }));
		conversionServiceApplication.Database.DoUpgrade();
		conversionServiceApplication.QueueJob = QueueJob.Create(conversionServiceApplication.Name, conversionServiceApplication.Service);
		long result = Constants.TimerJobFrequencyDefault.Ticks;
		if (!long.TryParse(args.GetParameter("TimerJobFrequency"), out result))
		{
			args.Log(SPBackupRestoreLogSeverity.Warning, string.Format(CultureInfo.InvariantCulture, "{0:T}: Ignoring invalid timer job frequency value", new object[1] { conversionServiceApplication }));
		}
		conversionServiceApplication.UpdateTimerJobFrequency(TimeSpan.FromTicks(result));
		args.Log(SPBackupRestoreLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, "{0:T}: OnPostRestore end core", new object[1] { conversionServiceApplication }));
		return base.OnPostRestore(sender, args);
	}
}
