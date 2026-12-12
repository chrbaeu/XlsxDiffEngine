namespace XlsxDiffEngineTests;

internal class ExcelDiffBuilderGroupingTests
{
    private readonly ExcelDiffBuilder excelDiffBuilder = new();

    private readonly object?[][] oldFileContent = ExcelTestData.GroupedOld();

    private readonly object?[][] newFileContent = ExcelTestData.GroupedNew();

    [Test]
    public async Task Diff_WithKeyAndGroupKey()
    {
        // Arrange
        using ExcelPackage oldExcelPackage = ExcelTestHelper.ConvertToExcelPackage(oldFileContent);
        using ExcelPackage newExcelPackage = ExcelTestHelper.ConvertToExcelPackage(newFileContent);
        using var oldFileStream = oldExcelPackage.ToMemoryStream();
        using var newFileStream = newExcelPackage.ToMemoryStream();

        // Act
        using ExcelPackage result = excelDiffBuilder
            .AddFiles(x => x
                .SetOldFile(oldFileStream, "OldFile.xlsx")
                .SetNewFile(newFileStream, "NewFile.xlsx")
                )
            .SetKeyColumns("Title")
            .SetGroupKeyColumns("Group")
            .Build();

        // Assert
        using ExcelPackage expectedResult = ExcelTestHelper.ConvertToExcelPackage([
            ["Title", "Title", "Group", "Group", "Value", "Value"],
            ["A", "A", "1", "1", 1, 1],
            [null, "E", null, "1", null, 5],
            ["B", null, "1", null, 2, null],
            ["C", "C", "2", "2", 3, 3],
            [null, "F", null, "2", null, 6],
            ["D", null, "2", null, 4, null],
        ]);

        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[3, 1, 3, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[4, 1, 4, 6], DefaultCellStyles.RemovedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[6, 1, 6, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[7, 1, 7, 6], DefaultCellStyles.RemovedRow);

        await ExcelTestHelper.AssertExcelPackagesIdentical(result, expectedResult, true);
    }

    [Test]
    public async Task Diff_WithKeyAndGroupKeyAndEmptyRowBetweenGroups()
    {
        // Arrange
        using ExcelPackage oldExcelPackage = ExcelTestHelper.ConvertToExcelPackage(oldFileContent);
        using ExcelPackage newExcelPackage = ExcelTestHelper.ConvertToExcelPackage(newFileContent);
        using var oldFileStream = oldExcelPackage.ToMemoryStream();
        using var newFileStream = newExcelPackage.ToMemoryStream();

        // Act
        using ExcelPackage result = excelDiffBuilder
            .AddFiles(x => x
                .SetOldFile(oldFileStream, "OldFile.xlsx")
                .SetNewFile(newFileStream, "NewFile.xlsx")
                )
            .SetKeyColumns("Title")
            .SetGroupKeyColumns("Group")
            .AddEmptyRowAfterGroups()
            .Build();

        // Assert
        using ExcelPackage expectedResult = ExcelTestHelper.ConvertToExcelPackage([
            ["Title", "Title", "Group", "Group", "Value", "Value"],
            [null, null, null, null, null, null],
            ["A", "A", "1", "1", 1, 1],
            [null, "E", null, "1", null, 5],
            ["B", null, "1", null, 2, null],
            [null, null, null, null, null, null],
            ["C", "C", "2", "2", 3, 3],
            [null, "F", null, "2", null, 6],
            ["D", null, "2", null, 4, null],
        ]);

        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[4, 1, 4, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[5, 1, 5, 6], DefaultCellStyles.RemovedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[8, 1, 8, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[9, 1, 9, 6], DefaultCellStyles.RemovedRow);

        await ExcelTestHelper.AssertExcelPackagesIdentical(result, expectedResult, true);
    }

    [Test]
    public async Task Diff_WithKeyGroupKeyAndSort_KeepsGroupsTogether()
    {
        // Arrange
        using ExcelPackage oldExcelPackage = ExcelTestHelper.ConvertToExcelPackage(oldFileContent);
        using ExcelPackage newExcelPackage = ExcelTestHelper.ConvertToExcelPackage(newFileContent);
        using var oldFileStream = oldExcelPackage.ToMemoryStream();
        using var newFileStream = newExcelPackage.ToMemoryStream();

        // Act
        using ExcelPackage result = new ExcelDiffBuilder()
            .AddFiles(x => x
                .SetOldFile(oldFileStream, "OldFile.xlsx")
                .SetNewFile(newFileStream, "NewFile.xlsx")
                )
            .SetKeyColumns("Title")
            .SetGroupKeyColumns("Group")
            .SetColumnsToSortBy("Value")
            .AddEmptyRowAfterGroups()
            .Build();

        // Assert
        using ExcelPackage expectedResult = ExcelTestHelper.ConvertToExcelPackage([
            ["Title", "Title", "Group", "Group", "Value", "Value"],
            [null, null, null, null, null, null],
            ["A", "A", "1", "1", 1, 1],
            ["B", null, "1", null, 2, null],
            [null, "E", null, "1", null, 5],
            [null, null, null, null, null, null],
            ["C", "C", "2", "2", 3, 3],
            ["D", null, "2", null, 4, null],
            [null, "F", null, "2", null, 6],
        ]);

        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[4, 1, 4, 6], DefaultCellStyles.RemovedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[5, 1, 5, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[8, 1, 8, 6], DefaultCellStyles.RemovedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[9, 1, 9, 6], DefaultCellStyles.AddedRow);

        await ExcelTestHelper.AssertExcelPackagesIdentical(result, expectedResult, true);
    }

    [Test]
    public async Task Diff_WithIgnoreCase_GroupKeysAreMergedCaseInsensitively()
    {
        // Arrange
        object[][] oldFile = [
            ["Title", "Group", "Value"],
            ["A", "Sales", 1],
            ["B", "sales", 2],
        ];
        object[][] newFile = [
            ["Title", "Group", "Value"],
            ["A", "sales", 1],
            ["C", "SALES", 3],
        ];
        using ExcelPackage oldExcelPackage = ExcelTestHelper.ConvertToExcelPackage(oldFile);
        using ExcelPackage newExcelPackage = ExcelTestHelper.ConvertToExcelPackage(newFile);
        using var oldFileStream = oldExcelPackage.ToMemoryStream();
        using var newFileStream = newExcelPackage.ToMemoryStream();

        // Act
        using ExcelPackage result = new ExcelDiffBuilder()
            .AddFiles(x => x
                .SetOldFile(oldFileStream, "OldFile.xlsx")
                .SetNewFile(newFileStream, "NewFile.xlsx")
                )
            .SetKeyColumns("Title")
            .SetGroupKeyColumns("Group")
            .AddEmptyRowAfterGroups()
            .IgnoreCase()
            .Build();

        // Assert
        using ExcelPackage expectedResult = ExcelTestHelper.ConvertToExcelPackage([
            ["Title", "Title", "Group", "Group", "Value", "Value"],
            [null, null, null, null, null, null],
            ["A", "A", "Sales", "sales", 1, 1],
            [null, "C", null, "SALES", null, 3],
            ["B", null, "sales", null, 2, null],
        ]);

        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[4, 1, 4, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[5, 1, 5, 6], DefaultCellStyles.RemovedRow);

        await ExcelTestHelper.AssertExcelPackagesIdentical(result, expectedResult, true);
    }

    [Test]
    public async Task Diff_WithIgnoreDataCase_GroupKeysAreMergedCaseInsensitively()
    {
        // Arrange
        object[][] oldFile = [
            ["Title", "Group", "Value"],
            ["A", "Sales", 1],
            ["B", "sales", 2],
        ];
        object[][] newFile = [
            ["Title", "Group", "Value"],
            ["A", "sales", 1],
            ["C", "SALES", 3],
        ];
        using ExcelPackage oldExcelPackage = ExcelTestHelper.ConvertToExcelPackage(oldFile);
        using ExcelPackage newExcelPackage = ExcelTestHelper.ConvertToExcelPackage(newFile);
        using var oldFileStream = oldExcelPackage.ToMemoryStream();
        using var newFileStream = newExcelPackage.ToMemoryStream();

        // Act
        using ExcelPackage result = new ExcelDiffBuilder()
            .AddFiles(x => x
                .SetOldFile(oldFileStream, "OldFile.xlsx")
                .SetNewFile(newFileStream, "NewFile.xlsx")
                )
            .SetKeyColumns("Title")
            .SetGroupKeyColumns("Group")
            .AddEmptyRowAfterGroups()
            .IgnoreDataCase()
            .Build();

        // Assert
        using ExcelPackage expectedResult = ExcelTestHelper.ConvertToExcelPackage([
            ["Title", "Title", "Group", "Group", "Value", "Value"],
            [null, null, null, null, null, null],
            ["A", "A", "Sales", "sales", 1, 1],
            [null, "C", null, "SALES", null, 3],
            ["B", null, "sales", null, 2, null],
        ]);

        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[4, 1, 4, 6], DefaultCellStyles.AddedRow);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[5, 1, 5, 6], DefaultCellStyles.RemovedRow);

        await ExcelTestHelper.AssertExcelPackagesIdentical(result, expectedResult, true);
    }

    [Test]
    public async Task Diff_WithChangedGroup_WritesMatchedRowOnceInNewGroup()
    {
        // Arrange
        using var oldExcelPackage = ExcelTestHelper.ConvertToExcelPackage([
            ["ID", "Group"],
            ["1", "A"],
            ["2", "B"],
            ["3", "A"],
        ]);
        using var newExcelPackage = ExcelTestHelper.ConvertToExcelPackage([
            ["ID", "Group"],
            ["1", "B"],
            ["2", "B"],
            ["3", "A"],
        ]);
        using var oldFileStream = oldExcelPackage.ToMemoryStream();
        using var newFileStream = newExcelPackage.ToMemoryStream();

        // Act
        using var result = excelDiffBuilder
            .AddFiles(x => x
                .SetOldFile(oldFileStream, "OldFile.xlsx")
                .SetNewFile(newFileStream, "NewFile.xlsx"))
            .SetKeyColumns("ID")
            .SetGroupKeyColumns("Group")
            .Build();

        // Assert
        using var expectedResult = ExcelTestHelper.ConvertToExcelPackage([
            ["ID", "ID", "Group", "Group"],
            ["1", "1", "A", "B"],
            ["2", "2", "B", "B"],
            ["3", "3", "A", "A"],
        ]);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[2, 1, 2, 2], DefaultCellStyles.ChangedRowKeyColumns);
        ExcelHelper.SetCellStyle(expectedResult.Workbook.Worksheets[0].Cells[2, 3, 2, 4], DefaultCellStyles.ChangedCell);
        await ExcelTestHelper.AssertExcelPackagesIdentical(result, expectedResult, true);
    }
}
