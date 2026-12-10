namespace MarkedWorkSharePoint.Config;

/// <summary>One class site in Settings' class list: the short Code that's actually used to build the
/// SharePoint URL (e.g. "U2FTUCO06A"), plus the full course Title - course codes for similar courses can
/// look near-identical (e.g. "U2FTUCO06A" vs "U2FTUCO06B"), so the title is what actually lets a teacher
/// tell two courses apart in the dropdown.</summary>
public class ClassEntry
{
    public string Code { get; set; } = "";
    public string Title { get; set; } = "";

    /// <summary>What the Settings dropdown displays - ComboBox renders items via ToString() when no
    /// DisplayMember is set.</summary>
    public override string ToString() => Title.Length > 0 ? $"{Code} - {Title}" : Code;
}
