using System;

namespace Microsoft.Office.Server.Metabase;

internal sealed class Metabase
{
	private static Metabase m_Local = new Metabase(MetabasePath.LocalRoot);

	private MetabasePath m_RootPath;

	public static Metabase Local => m_Local;

	public WebService WebService => new WebService(new MetabasePath(m_RootPath, "W3SVC"));

	private Metabase(MetabasePath path)
	{
		if (path == null)
		{
			throw new ArgumentNullException("path");
		}
		m_RootPath = path;
	}
}
