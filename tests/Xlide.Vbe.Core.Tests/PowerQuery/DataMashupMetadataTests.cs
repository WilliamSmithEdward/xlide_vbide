using System.Buffers.Binary;
using System.Text;
using Xlide.Vbe.Core.PowerQuery;
using Xunit;

namespace Xlide.Vbe.Core.Tests.PowerQuery;

public sealed class DataMashupMetadataTests
{
    [Fact]
    public void ParseCustomXmlExtractsGroupsOrderAndParameterFlags()
    {
        const string metadataXml = """
            <?xml version="1.0" encoding="utf-8"?>
            <LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema">
              <Items>
                <Item>
                  <ItemLocation>
                    <ItemType>AllFormulas</ItemType>
                    <ItemPath></ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroups" Value="s[{&quot;id&quot;:&quot;g-root&quot;,&quot;name&quot;:&quot;Staging&quot;,&quot;description&quot;:&quot;Raw sources&quot;,&quot;parentId&quot;:null,&quot;order&quot;:0},{&quot;id&quot;:&quot;g-child&quot;,&quot;name&quot;:&quot;Finance&quot;,&quot;description&quot;:&quot;&quot;,&quot;parentId&quot;:&quot;g-root&quot;,&quot;order&quot;:1}]" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/Sales%20Data</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroupID" Value="sg-child" />
                    <Entry Type="Order" Value="l2" />
                    <Entry Type="ResultType" Value="sTable" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/TaxRate</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="IsParameterQuery" Value="l1" />
                    <Entry Type="Order" Value="l0" />
                  </StableEntries>
                </Item>
              </Items>
            </LocalPackageMetadataFile>
            """;

        var binary = BuildMashupPayload(metadataXml);
        var customXml =
            $"<DataMashup xmlns=\"{DataMashupMetadata.MashupNamespace}\">{Convert.ToBase64String(binary)}</DataMashup>";

        var snapshot = DataMashupMetadata.ParseCustomXml(customXml);

        Assert.Equal(2, snapshot.Groups.Count);
        Assert.Equal("g-root", snapshot.Groups[0].Id);
        Assert.Equal("Staging", snapshot.Groups[0].Name);
        Assert.Null(snapshot.Groups[0].ParentId);
        Assert.Equal("g-child", snapshot.Groups[1].Id);
        Assert.Equal("g-root", snapshot.Groups[1].ParentId);

        Assert.True(snapshot.Entries.TryGetValue("Sales Data", out var sales));
        Assert.Equal("g-child", sales.GroupId);
        Assert.Equal(2, sales.Order);
        Assert.False(sales.IsParameterQuery);
        Assert.Equal("Table", sales.ResultType);

        Assert.True(snapshot.Entries.TryGetValue("TaxRate", out var param));
        Assert.True(param.IsParameterQuery);
        Assert.Equal(0, param.Order);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("<not-valid")]
    [InlineData("<DataMashup>!!!not-base64!!!</DataMashup>")]
    public void ParseCustomXmlHandlesMalformedInputsGracefully(string? raw)
    {
        var snapshot = DataMashupMetadata.ParseCustomXml(raw);
        Assert.Empty(snapshot.Groups);
        Assert.Empty(snapshot.Entries);
    }

    [Fact]
    public void ParseBinaryRejectsUnknownVersionAndTruncatedBuffers()
    {
        var wrongVersion = new byte[16];
        BinaryPrimitives.WriteUInt32LittleEndian(wrongVersion, 99);
        Assert.Empty(DataMashupMetadata.ParseBinary(wrongVersion).Groups);

        Assert.Empty(DataMashupMetadata.ParseBinary([0, 0, 0]).Groups);
    }

    [Fact]
    public void ParseCustomXmlIgnoresStepPathsKeepsEncodedSlashNamesAndBreaksGroupCycles()
    {
        const string metadataXml = """
            <?xml version="1.0" encoding="utf-8"?>
            <LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema">
              <Items>
                <Item>
                  <ItemLocation>
                    <ItemType>AllFormulas</ItemType>
                    <ItemPath></ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroups" Value="s[{&quot;id&quot;:&quot;g1&quot;,&quot;name&quot;:&quot;LoopA&quot;,&quot;parentId&quot;:&quot;g2&quot;,&quot;order&quot;:0},{&quot;id&quot;:&quot;g2&quot;,&quot;name&quot;:&quot;LoopB&quot;,&quot;parentId&quot;:&quot;g1&quot;,&quot;order&quot;:1},{&quot;id&quot;:&quot;g3&quot;,&quot;name&quot;:&quot;First&quot;,&quot;parentId&quot;:null,&quot;order&quot;:2},{&quot;id&quot;:&quot;g3&quot;,&quot;name&quot;:&quot;Dup&quot;,&quot;parentId&quot;:null,&quot;order&quot;:3}]" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/Sales%2FQ1</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroupID" Value="sg1" />
                    <Entry Type="Order" Value="l1" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/Sales%2FQ1/FilteredRows</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroupID" Value="sg2" />
                    <Entry Type="Order" Value="l99" />
                  </StableEntries>
                </Item>
              </Items>
            </LocalPackageMetadataFile>
            """;

        var binary = BuildMashupPayload(metadataXml);
        var customXml =
            $"<DataMashup xmlns=\"{DataMashupMetadata.MashupNamespace}\">{Convert.ToBase64String(binary)}</DataMashup>";
        var snapshot = DataMashupMetadata.ParseCustomXml(customXml);

        // Duplicate g3 collapsed (3 unique groups, not 4) and pure g1<->g2 cycle broken cleanly
        Assert.Equal(3, snapshot.Groups.Count);
        var g1 = Assert.Single(snapshot.Groups, g => g.Id == "g1");
        var g2 = Assert.Single(snapshot.Groups, g => g.Id == "g2");
        Assert.True(g1.ParentId is null || g2.ParentId is null, "Cycle between g1 and g2 must be broken");

        // Percent-encoded slash query kept, unencoded step-level path ignored
        Assert.Single(snapshot.Entries);
        Assert.True(snapshot.Entries.TryGetValue("Sales/Q1", out var entry));
        Assert.Equal("g1", entry.GroupId);
        Assert.Equal(1, entry.Order);
    }

    [Fact]
    public void ParseCustomXmlRejectsDtdAndNonZeroMetadataVersion()
    {
        const string dtdXml = """
            <?xml version="1.0" encoding="utf-8"?>
            <!DOCTYPE foo [ <!ENTITY xxe "boom"> ]>
            <LocalPackageMetadataFile><Items /></LocalPackageMetadataFile>
            """;
        var dtdBinary = BuildMashupPayload(dtdXml);
        var dtdOuter =
            $"<DataMashup xmlns=\"{DataMashupMetadata.MashupNamespace}\">{Convert.ToBase64String(dtdBinary)}</DataMashup>";
        Assert.Empty(DataMashupMetadata.ParseCustomXml(dtdOuter).Entries);

        var badMetaVer = BuildMashupPayload(
            "<LocalPackageMetadataFile><Items /></LocalPackageMetadataFile>",
            metaVersion: 2
        );
        var badMetaOuter =
            $"<DataMashup xmlns=\"{DataMashupMetadata.MashupNamespace}\">{Convert.ToBase64String(badMetaVer)}</DataMashup>";
        Assert.Empty(DataMashupMetadata.ParseCustomXml(badMetaOuter).Entries);
    }

    [Fact]
    public void ParseCustomXmlHandlesNullGroupOrderAndDecimalOrderLiterals()
    {
        const string metadataXml = """
            <?xml version="1.0" encoding="utf-8"?>
            <LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema">
              <Items>
                <Item>
                  <ItemLocation>
                    <ItemType>AllFormulas</ItemType>
                    <ItemPath></ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="QueryGroups" Value="s[{&quot;id&quot;:&quot;g-null&quot;,&quot;name&quot;:&quot;NullOrder&quot;,&quot;parentId&quot;:null,&quot;order&quot;:null},{&quot;id&quot;:&quot;g-str&quot;,&quot;name&quot;:&quot;StrOrder&quot;,&quot;parentId&quot;:null,&quot;order&quot;:&quot;2&quot;}]" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/DecOrder</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="Order" Value="d3.0" />
                  </StableEntries>
                </Item>
                <Item>
                  <ItemLocation>
                    <ItemType>Formula</ItemType>
                    <ItemPath>Section1/RealOrder</ItemPath>
                  </ItemLocation>
                  <StableEntries>
                    <Entry Type="Order" Value="r4.0" />
                  </StableEntries>
                </Item>
              </Items>
            </LocalPackageMetadataFile>
            """;

        var binary = BuildMashupPayload(metadataXml);
        var customXml =
            $"<DataMashup xmlns=\"{DataMashupMetadata.MashupNamespace}\">{Convert.ToBase64String(binary)}</DataMashup>";
        var snapshot = DataMashupMetadata.ParseCustomXml(customXml);

        Assert.Equal(2, snapshot.Groups.Count);
        Assert.Equal(0, Assert.Single(snapshot.Groups, g => g.Id == "g-null").Order);
        Assert.Equal(0, Assert.Single(snapshot.Groups, g => g.Id == "g-str").Order);

        Assert.True(snapshot.Entries.TryGetValue("DecOrder", out var decEntry));
        Assert.Equal(3, decEntry.Order);
        Assert.True(snapshot.Entries.TryGetValue("RealOrder", out var realEntry));
        Assert.Equal(4, realEntry.Order);
    }

    private static byte[] BuildMashupPayload(string metadataXml, uint metaVersion = 0)
    {
        var packageBytes = "PK"u8.ToArray();
        var permBytes = "<Permissions />"u8.ToArray();
        var metaXmlBytes = Encoding.UTF8.GetBytes(metadataXml);

        var metaSection = new byte[8 + metaXmlBytes.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(metaSection.AsSpan(0, 4), metaVersion);
        BinaryPrimitives.WriteUInt32LittleEndian(metaSection.AsSpan(4, 4), (uint)metaXmlBytes.Length);
        metaXmlBytes.CopyTo(metaSection.AsSpan(8));

        var total = 8 + packageBytes.Length + 4 + permBytes.Length + 4 + metaSection.Length;
        var payload = new byte[total];
        var pos = 0;

        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), 0);
        pos += 4;
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), (uint)packageBytes.Length);
        pos += 4;
        packageBytes.CopyTo(payload.AsSpan(pos));
        pos += packageBytes.Length;

        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), (uint)permBytes.Length);
        pos += 4;
        permBytes.CopyTo(payload.AsSpan(pos));
        pos += permBytes.Length;

        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(pos, 4), (uint)metaSection.Length);
        pos += 4;
        metaSection.CopyTo(payload.AsSpan(pos));

        return payload;
    }
}
