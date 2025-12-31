using System;

namespace Microsoft.Office.Server.Administration;

internal static class ServerLicenseStates
{
	internal static class MOSS_Bypass
	{
		public static Guid Acid => new Guid("4F593424-7178-467A-B612-D02D85C56940");
	}

	internal static class MOSS_BypassTrial180
	{
		public static Guid Acid => new Guid("642FB36F-0459-4E42-B1E4-5D7AFDC900C3");
	}

	internal static class MOSSFISEnt_Bypass
	{
		public static Guid Acid => new Guid("EC94B650-6455-46FC-BC70-293A6A3898A0");
	}

	internal static class MOSSFISEnt_BypassTrial180
	{
		public static Guid Acid => new Guid("7F361AF8-17D5-4E98-B95C-31B50777F27F");
	}

	internal static class MOSSFISStd_Bypass
	{
		public static Guid Acid => new Guid("760115A6-CAC6-4332-A753-4FFCD48E55AC");
	}

	internal static class MOSSFISStd_BypassTrial180
	{
		public static Guid Acid => new Guid("AFE6DC2F-8CC3-4DD6-A041-9D61EF1A7552");
	}

	internal static class MOSSPremium_Bypass
	{
		public static Guid Acid => new Guid("716578D2-2029-4FF2-8053-637391A7E683");
	}

	internal static class MOSSPremium_BypassTrial180
	{
		public static Guid Acid => new Guid("5DB351B8-C548-4C3C-BFD1-82308C9A519B");
	}

	internal static class ProjectServer_Bypass
	{
		public static Guid Acid => new Guid("2A4BD395-D598-491C-803A-14F01FB8AFAB");
	}

	internal static class ProjectServer_BypassTrial180
	{
		public static Guid Acid => new Guid("D18832CC-8F17-4E66-87FB-9252456BBA4C");
	}

	internal static class ServerLPK_Bypass
	{
		public static Guid Acid => new Guid("00E3F497-477F-492F-A38D-C8EB3E2FB564");
	}

	internal static class WCServer_Bypass
	{
		public static Guid Acid => new Guid("689E735A-1962-4193-9666-1E2F059EC391");
	}

	internal static class WSS_Bypass
	{
		public static Guid Acid => new Guid("435D4D60-F4CF-421D-ABC8-129E4B57F7A6");
	}

	internal static class WSSLPK_Bypass
	{
		public static Guid Acid => new Guid("CE859B07-C60C-4B87-BBB7-25DDC95E5D07");
	}
}
