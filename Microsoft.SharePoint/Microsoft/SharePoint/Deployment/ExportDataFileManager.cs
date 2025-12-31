using System;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

internal class ExportDataFileManager : DataFileManager
{
	private const string constManifestFileName = "Manifest";

	private SPExportSettings m_exportSettings;

	private SPFileNameGenerator m_nameGenerator;

	public ExportDataFileManager(SPExportSettings settings)
		: base(settings)
	{
		m_exportSettings = settings;
		m_nameGenerator = new SPFileNameGenerator(".dat");
	}

	public override void Initialize()
	{
		if (base.DeploymentSettings.FileCompression)
		{
			CreateTempDirectory(allowCurrentUserWriteAccess: true);
		}
		VerifyDataFileLocation();
		FileStream fileStream = base.ExportSettingsFile.Create();
		fileStream.Close();
	}

	public override FileInfo GetNextManifestFile()
	{
		FileInfo fileInfo = null;
		string text = null;
		text = ((base.NextManifestFileId != 0) ? string.Format(CultureInfo.InvariantCulture, "{0}{1}.xml", new object[2]
		{
			"Manifest",
			base.NextManifestFileId.ToString(CultureInfo.InvariantCulture)
		}) : string.Format(CultureInfo.InvariantCulture, "{0}.xml", new object[1] { "Manifest" }));
		fileInfo = new FileInfo(Path.Combine(base.DataFilePath, text));
		base.ManifestFiles.Add(text);
		base.NextManifestFileId++;
		return fileInfo;
	}

	public override Stream GetNextManifestStream()
	{
		throw new NotImplementedException();
	}

	public string AddFile(Stream fileStream)
	{
		if (fileStream == null)
		{
			throw new ArgumentNullException("fileStream");
		}
		string text = m_nameGenerator.NextFileName();
		using (FileStream fileStream2 = File.Create(Path.Combine(base.DataFilePath, text)))
		{
			int num = 65536;
			byte[] buffer = new byte[num];
			int num2 = (int)fileStream.Length;
			int num3 = 0;
			while (num2 > 0)
			{
				int num4 = fileStream.Read(buffer, 0, num);
				if (num4 != 0)
				{
					fileStream2.Write(buffer, 0, num4);
					num3 += num4;
					num2 -= num4;
					continue;
				}
				break;
			}
		}
		return text;
	}

	public string AddFile(byte[] fileBinary)
	{
		if (fileBinary == null)
		{
			throw new ArgumentNullException("fileBinary");
		}
		string text = m_nameGenerator.NextFileName();
		using FileStream fileStream = File.Create(Path.Combine(base.DataFilePath, text));
		fileStream.Write(fileBinary, 0, fileBinary.GetLength(0));
		return text;
	}

	public void Compress(SPRequest request)
	{
		if (!base.DeploymentSettings.FileCompression)
		{
			return;
		}
		FileInfo fileInfo = new FileInfo(base.CompressedFile);
		if (!fileInfo.Directory.Exists)
		{
			DataFileManager.CreateDirectoryAsProcessAccount(fileInfo.Directory.FullName, allowCurrentUserWriteAccess: true);
		}
		SecurityContext.RunAsProcess(delegate
		{
			uint uMaxCabFileSize = (uint)(m_exportSettings.FileMaxSize << 20);
			string text = null;
			try
			{
				text = request.BuildCabinetFile(base.DataFilePath, base.CompressedFile, uMaxCabFileSize);
			}
			catch (SPException ex)
			{
				if (ex.ErrorCode == -2130575171)
				{
					throw;
				}
				m_exportSettings.Logger.Log(DeploymentLogSeverity.Error, ex.Message);
				m_exportSettings.Logger.Log(DeploymentLogSeverity.Debug, ex.StackTrace);
				string strMessage = SPResource.GetString("FailedToCompressCab");
				SPException ex2 = new SPException(strMessage, ex);
				throw ex2;
			}
			if (!string.IsNullOrEmpty(text))
			{
				char[] separator = new char[1] { '\n' };
				string[] array = text.Split(separator);
				foreach (string text2 in array)
				{
					if (!string.IsNullOrEmpty(text2) && !m_exportSettings.InternalDataFiles.Contains(text2))
					{
						m_exportSettings.InternalDataFiles.Add(text2);
					}
				}
			}
		});
	}

	private void VerifyDataFileLocation()
	{
		if (base.DeploymentSettings.FileCompression)
		{
			VerifyFileLocation();
		}
		else
		{
			VerifyDirectoryLocation();
		}
	}

	private void VerifyFileLocation()
	{
		FileStream fileStream = null;
		bool flag = false;
		FileInfo fileInfo = new FileInfo(base.CompressedFile);
		if (fileInfo.Exists)
		{
			if (!m_exportSettings.OverwriteExistingDataFile)
			{
				throw new SPException(SPResource.GetString("DataFileExists", base.CompressedFile));
			}
			fileStream = fileInfo.Open(FileMode.Open, FileAccess.ReadWrite);
			fileStream.Close();
			VerifyPotentialFileExistance(fileInfo);
			return;
		}
		if (!fileInfo.Directory.Exists)
		{
			fileInfo.Directory.Create();
			flag = true;
		}
		fileStream = fileInfo.Create();
		fileStream.Close();
		try
		{
			VerifyPotentialFileExistance(fileInfo);
		}
		finally
		{
			fileInfo.Delete();
			if (flag)
			{
				fileInfo.Directory.Delete();
			}
		}
	}

	private void VerifyPotentialFileExistance(FileInfo fileInfo)
	{
		if (fileInfo == null)
		{
			throw new ArgumentNullException("fileInfo");
		}
		if (m_exportSettings.OverwriteExistingDataFile)
		{
			return;
		}
		DirectoryInfo directory = fileInfo.Directory;
		string text = fileInfo.Name.Substring(0, fileInfo.Name.LastIndexOf(fileInfo.Extension));
		FileInfo[] files = directory.GetFiles(text + "*" + fileInfo.Extension);
		string pattern = text + "[0-9]+" + fileInfo.Extension;
		for (int i = 0; i < files.Length; i++)
		{
			if (!object.Equals(files[i], fileInfo.Name) && Regex.IsMatch(files[i].Name, pattern))
			{
				throw new SPException(SPResource.GetString("PotentialDataFileExists", files[i].Name));
			}
		}
	}

	private void VerifyDirectoryLocation()
	{
		DirectoryInfo directoryInfo = new DirectoryInfo(base.DataFilePath);
		if (directoryInfo.Exists)
		{
			if (directoryInfo.GetFiles().Length > 0 && !m_exportSettings.OverwriteExistingDataFile)
			{
				throw new SPException(SPResource.GetString("DataFileExists", base.DataFilePath));
			}
		}
		else
		{
			directoryInfo.Create();
		}
	}
}
