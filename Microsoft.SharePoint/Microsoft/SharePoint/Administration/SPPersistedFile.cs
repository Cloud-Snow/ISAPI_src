using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a file stored in the configuration store that is used for administration and deployment.</summary>
[Guid("8DB85FC9-F090-4762-93AA-022E2BA0CC55")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPPersistedFile : SPPersistedObject
{
	private string m_FileName;

	[Persisted]
	private long m_FileSize = -1L;

	internal long FileSize => m_FileSize;

	public SPPersistedFile()
	{
	}

	public SPPersistedFile(string name, string filename, SPPersistedObject owner)
		: base(name, owner, Guid.NewGuid())
	{
		m_FileName = filename;
	}

	/// <summary>Initializes a new version of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedFile" /> class to create an object that can be used to manage a file stored in the configuration store.</summary>
	/// <param name="filename">A string that contains the full, local file system path of the file to store.</param>
	/// <param name="owner">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object of this class instance.</param>
	public SPPersistedFile(string filename, SPPersistedObject owner)
		: this(Path.GetFileName(filename), filename, owner)
	{
	}

	/// <summary>Ensures that the file is in the configuration store and updates the class metadata.</summary>
	public override void Update()
	{
		if (m_FileSize == -1)
		{
			using (FileStream fileStream = new FileStream(m_FileName, FileMode.Open, FileAccess.Read))
			{
				m_FileSize = fileStream.Length;
				m_FileName = null;
				base.Update();
				PutFile(fileStream);
				return;
			}
		}
		base.Update();
	}

	/// <summary>Retrieves the file from the configuration store and writes it to the specified location.</summary>
	/// <param name="fileName">A string that specifies the local path where the file will be written.</param>
	public void SaveAs(string fileName)
	{
		int persistedFileChunkSize = base.Farm.PersistedFileChunkSize;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getFile(base.Id);
		using SqlDataReader sqlDataReader = base.ConfigurationDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.SequentialAccess | CommandBehavior.CloseConnection);
		if (!sqlDataReader.Read())
		{
			throw new InvalidDataException(SPResource.GetString("UnableToReadPersistedFile", fileName, base.Id));
		}
		long num = 0L;
		long num2 = 0L;
		int num3 = 0;
		using FileStream output = new FileStream(fileName, FileMode.Create, FileAccess.Write);
		using BinaryWriter binaryWriter = new BinaryWriter(output);
		do
		{
			byte[] buffer = new byte[persistedFileChunkSize];
			num3 = (int)GetNextChunkSize(num2);
			num = sqlDataReader.GetBytes(0, num2, buffer, 0, num3);
			binaryWriter.Write(buffer, 0, (int)num);
			binaryWriter.Flush();
			num2 += num;
		}
		while (num > 0);
	}

	private long GetNextChunkSize(long offset)
	{
		int persistedFileChunkSize = base.Farm.PersistedFileChunkSize;
		long result = persistedFileChunkSize;
		if (persistedFileChunkSize > m_FileSize - offset)
		{
			result = m_FileSize - offset;
		}
		return result;
	}

	private void PutFile(FileStream fs)
	{
		int persistedFileChunkSize = base.Farm.PersistedFileChunkSize;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_putFileSegment(base.Id, null, 0);
		sPSqlCommand.Parameters["@Bytes"].Size = persistedFileChunkSize;
		using BinaryReader binaryReader = new BinaryReader(fs);
		byte[] array = binaryReader.ReadBytes(persistedFileChunkSize);
		int num = 0;
		while (array.Length > 0)
		{
			sPSqlCommand.Parameters["@Bytes"].Value = array;
			base.ConfigurationDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
			num += array.Length;
			sPSqlCommand.Parameters["@Offset"].Value = num;
			array = binaryReader.ReadBytes((int)GetNextChunkSize(num));
		}
	}
}
