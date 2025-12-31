using System;
using System.IO;
using System.IO.Packaging;
using System.Management.Automation;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SocialData;
using Microsoft.SharePoint;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Export", "SPTagsAndNotesData", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletExportTagsAndNotes : SPCmdlet
{
	private SPSitePipeBind m_Site;

	private SPServiceContext m_ServiceContext;

	private string m_FilePath;

	private string m_extension = ".zip";

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPSitePipeBind Site
	{
		get
		{
			return m_Site;
		}
		set
		{
			m_Site = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNullOrEmpty]
	public string FilePath
	{
		get
		{
			return m_FilePath;
		}
		set
		{
			m_FilePath = value;
		}
	}

	protected override void InternalValidate()
	{
		if (m_Site != null)
		{
			SPSite sPSite = m_Site.Read();
			if (sPSite == null)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidSiteSubscription")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			m_ServiceContext = SPServiceContext.GetContext(sPSite);
		}
		if (string.IsNullOrEmpty(m_FilePath))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("ParamNotNullOrEmpty")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (File.Exists(m_FilePath))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("Exception_ExportFileAlreadyExists")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!Path.GetExtension(m_FilePath).Equals(m_extension, StringComparison.OrdinalIgnoreCase))
		{
			StringBuilder stringBuilder = new StringBuilder(m_FilePath);
			stringBuilder.Append(m_extension);
			m_FilePath = stringBuilder.ToString();
		}
	}

	protected override void InternalProcessRecord()
	{
		SocialCommentManager socialCommentManager = new SocialCommentManager(m_ServiceContext);
		SocialTagManager socialTagManager = new SocialTagManager(m_ServiceContext);
		ULS.SendTraceTag(8430878u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "Tags and Notes: gather data start.");
		try
		{
			using FileStream stream = new FileStream(m_FilePath, FileMode.Create);
			using Package package = Package.Open(stream, FileMode.OpenOrCreate);
			PackagePart packagePart = package.CreatePart(new Uri("/Notes.txt", UriKind.Relative), "text/plain", CompressionOption.Normal);
			socialCommentManager.ExportComments(packagePart.GetStream());
			PackagePart packagePart2 = package.CreatePart(new Uri("/Tags.txt", UriKind.Relative), "text/plain", CompressionOption.Normal);
			socialTagManager.ExportTags(packagePart2.GetStream());
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(8430879u, ULSCat.msoulscat_MOSS_SocialData, ex, "Tags and Notes: gather data has an exception.");
			WriteObject(ex.Message);
		}
	}
}
