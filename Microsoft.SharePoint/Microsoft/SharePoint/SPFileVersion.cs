using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a version of an <see cref="T:Microsoft.SharePoint.SPFile" /> object.</summary>
[ClientCallableType(Name = "FileVersion", ServerTypeId = "96e4bc1b-e67f-4967-9327-36b79e20aebc", FactoryType = typeof(SPObjectFactory), ObjectIdentityPropertyName = "CanonicalId", EntityKeyPropertyNames = "ID", DeleteMethodClientName = "DeleteObject", ReadStreamMethodClientName = "OpenBinaryStream", SampleUrl = "{apiroot}/web/folders/getbyurl({folderrelativeurl})/files/getbyurl({filerelativeurl})/versions({versionid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFileVersion
{
	private SPFileVersionCollection m_FileVersions;

	private byte[] m_FileBuffer;

	private int m_iIndex;

	private SPWeb m_Web;

	/// <summary>Gets the parent file object for the version. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the parent file.</returns>
	public SPFile File => m_FileVersions.File;

	internal SPWeb Web => m_Web;

	/// <summary>Gets metadata for the file version. </summary>
	/// <returns>A System.Collections.Hashtable object that contains the metadata.</returns>
	public Hashtable Properties => m_FileVersions.GetProperties(m_iIndex);

	/// <summary>Gets the creation date and time for the file version. </summary>
	/// <returns>A System.DateTime object that specifies when the file version was created.</returns>
	[ClientCallable]
	public DateTime Created => DateTime.SpecifyKind((DateTime)Properties["vti_timelastmodified"], DateTimeKind.Utc);

	internal long NextBSN => long.Parse((string)Properties["vti_nextbsn"], CultureInfo.InvariantCulture);

	internal SPFileStreamSchema StreamSchema => (SPFileStreamSchema)Convert.ToByte(Properties["vti_streamschema"], CultureInfo.InvariantCulture);

	/// <summary>Gets the internal identifier for the file version. </summary>
	/// <returns>A 32-bit integer that specifies the ID.</returns>
	[ClientCallable]
	public int ID => SPFileVersionCollection.VersionIdFromObject(Properties);

	internal int MajorVersionNumber => ID / SPFile.MAX_MINORVERSION;

	internal int MinorVersionNumber => ID % SPFile.MAX_MINORVERSION;

	/// <summary>Gets the version as a string.  </summary>
	/// <returns>A string containing the version in the format n.n, for example, 3.1.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string VersionLabel => (ID / SPFile.MAX_MINORVERSION).ToString() + '.' + (ID % SPFile.MAX_MINORVERSION).ToString();

	[ClientCallable]
	public long Length
	{
		get
		{
			object obj = Properties["vti_filesize"];
			if (!(obj is long))
			{
				return (int)obj;
			}
			return (long)obj;
		}
	}

	[ClientCallable(Name = "Size")]
	internal int Size_Client
	{
		get
		{
			if (Length > int.MaxValue)
			{
				throw new InvalidOperationException();
			}
			return (int)Length;
		}
	}

	/// <summary>Gets the size of the file version in bytes. </summary>
	/// <returns>A 32-bit integer that indicates the size.</returns>
	[Obsolete("Use SPFileVersion.Length instead.")]
	public int Size => Size_Client;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the creator of the file version.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the creator of the file version.</returns>
	public SPUser CreatedBy => GetCreatedBy(throwIfNotExists: true);

	[ClientCallable(Name = "CreatedBy")]
	internal SPUser CreatedBy_Client => GetCreatedBy(throwIfNotExists: false);

	/// <summary>Gets the relative URL of the file version based on the URL for the site or subsite. </summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.RelativeUrl)]
	[ClientCallable]
	public string Url
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder("_vti_history/");
			stringBuilder.Append(ID);
			stringBuilder.Append('/');
			stringBuilder.Append(File.Url);
			return stringBuilder.ToString();
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the file version is the current version of the file.  </summary>
	/// <returns>true if the file version is the current version; otherwise, false.</returns>
	[ClientCallable]
	public bool IsCurrentVersion
	{
		get
		{
			object obj = Properties["vti_currentversion"];
			if ((string)obj == "true")
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the latest check-in comment for the file before it became a version. </summary>
	/// <returns>A string that contains the comment.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = "1023")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string CheckInComment
	{
		get
		{
			string text = (string)Properties["vti_sourcecontrolcheckincomment"];
			if (text == null)
			{
				text = "";
			}
			return text;
		}
	}

	/// <summary>Gets the level of publication for the file version.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileLevel" /> value that indicates the level of publication.</returns>
	public SPFileLevel Level
	{
		get
		{
			int num = (int)Properties["vti_level"];
			return (SPFileLevel)num;
		}
	}

	internal string CanonicalId => SPObjectFactory.GetFileVersionCanonicalId(this);

	internal SPFileVersion(SPFileVersionCollection fileversions, int iIndex)
	{
		m_FileVersions = fileversions;
		m_FileBuffer = null;
		m_iIndex = iIndex;
		m_Web = ((m_FileVersions != null) ? m_FileVersions.Web : null);
	}

	private SPUser GetCreatedBy(bool throwIfNotExists)
	{
		string text = (string)Properties["vti_modifiedby"];
		SPWeb web = m_FileVersions.Web;
		if (string.IsNullOrEmpty(text))
		{
			if (File == null)
			{
				return null;
			}
			return File.Author;
		}
		if (throwIfNotExists)
		{
			return web.SiteUsers[text];
		}
		return web.SiteUsers.GetByLoginNoThrow(text);
	}

	/// <summary>Returns a byte array that contains the file version. </summary>
	/// <returns>A byte array that contains the file version.</returns>
	public byte[] OpenBinary()
	{
		if (m_FileBuffer == null)
		{
			using Stream stream = OpenBinaryStream();
			m_FileBuffer = new byte[stream.Length];
			stream.Read(m_FileBuffer, 0, m_FileBuffer.Length);
		}
		return m_FileBuffer;
	}

	[ClientCallableMethod(OperationType = OperationType.Read, ClientLibraryTargets = (ClientLibraryTargets.DotNetFramework | ClientLibraryTargets.Silverlight | ClientLibraryTargets.RESTful))]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public Stream OpenBinaryStream()
	{
		return OpenBinaryStream(OpenBinaryFlags.OpenBinaryFlags_None);
	}

	internal Stream OpenBinaryStream(OpenBinaryFlags options)
	{
		return GetFileVersionStream(m_Web, File.Url, ID, options);
	}

	internal static Stream GetFileVersionStream(SPWeb web, string fileUrl, int versionId, OpenBinaryFlags flags)
	{
		object fileVersionAsStream = web.Request.GetFileVersionAsStream(web.Url, fileUrl, versionId, flags);
		if (fileVersionAsStream == null)
		{
			return null;
		}
		if (fileVersionAsStream is SPCoordinatedLockBytesBase clbb)
		{
			return new SPFileStream(clbb, web, readOnly: false);
		}
		if (fileVersionAsStream is CobaltStream cobaltStream)
		{
			return new SPFileStream(cobaltStream.GetStream(), web, readOnly: false);
		}
		return null;
	}

	private void DeleteCore(DeleteOp deleteOp)
	{
		m_Web.Request.DeleteFileVersion(m_Web.Url, File.Url, ID, (uint)deleteOp);
		m_FileVersions.Dirty();
	}

	/// <summary>Deletes the file version.  </summary>
	[ClientCallableExceptionConstraint(FixedId = "accessdenied", Condition = "User does not have permissions to update this file version.", ErrorType = typeof(UnauthorizedAccessException))]
	[ClientCallableExceptionConstraint(FixedId = "notsupported", ErrorCode = -2147024846, Condition = "Recycle bin is disabled.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		DeleteCore(DeleteOp.Delete);
	}

	/// <summary>Sends the file version to the recycle bin.</summary>
	public void Recycle()
	{
		DeleteCore(DeleteOp.Recycle);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPLimitedWebPartManager GetLimitedWebPartManager()
	{
		Uri pageUrl = new Uri(m_Web.Url + '/' + Url);
		return m_Web.GetLimitedWebPartManagerInternal(pageUrl, ID, PageView.Shared, forRender: false, includeHidden: true);
	}
}
