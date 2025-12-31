using System;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security.Cryptography;
using System.Text;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the results of proxy generation.</summary>
[DataContract]
public sealed class ProxyGenerationResult
{
	private static HashAlgorithm hashAlgorithm = SHA256.Create();

	[DataMember]
	private string sourceCode;

	private Assembly assembly;

	[DataMember]
	private byte[] compiledBytes;

	[DataMember]
	private byte[] fingerprint;

	/// <summary>Gets or sets the source code of the proxy.</summary>
	/// <returns>The source code of the proxy.</returns>
	public string SourceCode
	{
		get
		{
			return sourceCode;
		}
		set
		{
			sourceCode = value;
		}
	}

	/// <summary>Gets or sets the generated assembly.</summary>
	/// <returns>The generated assembly.</returns>
	public Assembly Assembly
	{
		get
		{
			return assembly;
		}
		set
		{
			assembly = value;
		}
	}

	/// <summary>Gets or sets the binary bytes of the compiled proxy code (which may represent one or more System.Reflection.Assemblies).</summary>
	/// <returns>The binary bytes of the compiled proxy code.</returns>
	public byte[] CompiledBytes
	{
		get
		{
			return compiledBytes;
		}
		set
		{
			compiledBytes = value;
		}
	}

	/// <summary>Gets or sets the fingerprint or conceptual signature of the proxy, which may be used as a unique key with which to cache the result.</summary>
	/// <returns>The fingerprint or the conceptual signature of the proxy.</returns>
	public byte[] Fingerprint
	{
		get
		{
			if (fingerprint != null || (sourceCode == null && compiledBytes == null))
			{
				return fingerprint;
			}
			if (sourceCode != null)
			{
				byte[] bytes = Encoding.Unicode.GetBytes(sourceCode);
				return hashAlgorithm.ComputeHash(bytes);
			}
			if (compiledBytes != null)
			{
				return hashAlgorithm.ComputeHash(compiledBytes);
			}
			throw new InvalidProgramException();
		}
		set
		{
			fingerprint = value;
		}
	}

	/// <summary>Determines whether the result is valid.</summary>
	/// <returns>true if the result is valid; otherwise, false.</returns>
	public bool IsValid
	{
		get
		{
			if (!(assembly != null))
			{
				if (compiledBytes != null)
				{
					return compiledBytes.Length > 0;
				}
				return false;
			}
			return true;
		}
	}

	/// <summary>Initializes a new instance of the class.</summary>
	public ProxyGenerationResult()
	{
	}
}
