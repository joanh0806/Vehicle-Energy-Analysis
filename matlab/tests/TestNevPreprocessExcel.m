classdef TestNevPreprocessExcel < matlab.unittest.TestCase
    properties
        WorkFolder
        MatlabFolder
    end

    methods (TestMethodSetup)
        function createTestFolder(testCase)
            testCase.WorkFolder = tempname;
            mkdir(testCase.WorkFolder);

            testFile = mfilename('fullpath');
            testCase.MatlabFolder = fileparts(fileparts(testFile));
            addpath(genpath(testCase.MatlabFolder));
        end
    end

    methods (TestMethodTeardown)
        function removeTestFolder(testCase)
            if isfolder(testCase.WorkFolder)
                rmdir(testCase.WorkFolder, 's');
            end
        end
    end

    methods (Test)
        function testFixedIntervalResampling(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'basic_input.xlsx');
            inputData = table( ...
                [0; 0.10; 0.15], ...
                [0; 10; 15], ...
                [90; 89.9; 89.8], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph', 'SOC_pct'});
            writetable(inputData, inputFile, 'Sheet', 'CycleA');

            result = nevPreprocessExcel(inputFile, 'SampleTime_s', 0.05);
            outputData = readtable(result.OutputFile, ...
                'Sheet', result.ProcessedSheets{1});

            testCase.verifyEqual(outputData.Time, [0; 0.05; 0.10; 0.15], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(outputData.VehicleSpeed_kph, [0; 5; 10; 15], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(result.QualityReport.Status{1}, 'Processed');
        end

        function testCsvInput(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'csv_input.csv');
            inputData = table( ...
                [0; 0.10; 0.20], ...
                [0; 10; 20], ...
                [90; 89.9; 89.8], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph', 'SOC_pct'});
            writetable(inputData, inputFile);

            result = nevPreprocessExcel(inputFile, 'SampleTime_s', 0.05);
            outputData = readtable(result.OutputFile, ...
                'Sheet', result.ProcessedSheets{1});

            testCase.verifyEqual(outputData.Time, [0; 0.05; 0.10; 0.15; 0.20], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(outputData.VehicleSpeed_kph, [0; 5; 10; 15; 20], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(result.QualityReport.Status{1}, 'Processed');
            testCase.verifyEqual(result.QualityReport.SheetName{1}, 'CSV_Data');
        end

        function testSemicolonDelimitedCsvInput(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'semicolon_input.csv');
            inputData = table( ...
                [0; 0.10; 0.20], ...
                [0; 10; 20], ...
                'VariableNames', {'Time_s', 'VehicleSpeed_kph'});
            writetable(inputData, inputFile, 'Delimiter', ';');

            result = nevPreprocessExcel(inputFile, 'SampleTime_s', 0.05);
            outputData = readtable(result.OutputFile, ...
                'Sheet', result.ProcessedSheets{1});

            testCase.verifyEqual(outputData.Time_s, [0; 0.05; 0.10; 0.15; 0.20], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(outputData.VehicleSpeed_kph, [0; 5; 10; 15; 20], ...
                'AbsTol', 1e-10);
        end


        function testGbkTwoHeaderTimestampCsvInput(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'gbk_two_header_input.csv');
            csvLines = {
                'vin,time,VehicleSpeed_kph,SOC_pct';
                '车架号,时间,车速,电池SOC';
                'LS6JMG641TK500245,[2026-12-14 11:02:59],0,90';
                'LS6JMG641TK500245,[2026-12-14 11:02:58],10,89.9';
                'LS6JMG641TK500245,[2026-12-14 11:02:57],20,89.8'
            };
            fileText = [strjoin(csvLines, sprintf('\n')), sprintf('\n')];
            encodedText = unicode2native(fileText, 'GBK');

            fid = fopen(inputFile, 'wb');
            testCase.assertGreaterThan(fid, 0, 'Could not create GBK test CSV.');
            fwrite(fid, encodedText, 'uint8');
            fclose(fid);

            result = nevPreprocessExcel(inputFile, 'SampleTime_s', 0.5);
            outputData = readtable(result.OutputFile, ...
                'Sheet', result.ProcessedSheets{1});

            testCase.verifyEqual(outputData.time, [0; 0.5; 1; 1.5; 2], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(outputData.VehicleSpeed_kph, [20; 15; 10; 5; 0], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(result.QualityReport.InputRows(1), 3);
            testCase.verifyEqual(result.QualityReport.InvalidTimeRows(1), 0);
            testCase.verifyEqual(result.QualityReport.Status{1}, 'Processed');
        end

        function testDuplicateTimeUsesMean(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'duplicate_input.xlsx');
            inputData = table( ...
                [0; 0.05; 0.05; 0.10], ...
                [0; 5; 7; 10], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph'});
            writetable(inputData, inputFile, 'Sheet', 'CycleA');

            result = nevPreprocessExcel(inputFile, ...
                'SampleTime_s', 0.05, ...
                'DuplicateTimePolicy', 'mean');
            outputData = readtable(result.OutputFile, ...
                'Sheet', result.ProcessedSheets{1});

            testCase.verifyEqual(outputData.VehicleSpeed_kph, [0; 6; 10], ...
                'AbsTol', 1e-10);
            testCase.verifyEqual(result.QualityReport.DuplicateTimeStamps(1), 1);
        end

        function testExistingOutputIsNotOverwritten(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'collision_input.xlsx');
            inputData = table([0; 0.1], [0; 10], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph'});
            writetable(inputData, inputFile, 'Sheet', 'CycleA');

            firstResult = nevPreprocessExcel(inputFile);
            secondResult = nevPreprocessExcel(inputFile);

            testCase.verifyNotEqual(firstResult.OutputFile, secondResult.OutputFile);
            testCase.verifyTrue(isfile(firstResult.OutputFile));
            testCase.verifyTrue(isfile(secondResult.OutputFile));
        end

        function testMultipleSheetsAndSkippedInfoSheet(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'multi_sheet_input.xlsx');
            firstData = table([0; 0.1], [0; 10], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph'});
            secondData = table([0; 0.1], [20; 30], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph'});
            infoData = table("No time signal on this sheet", ...
                'VariableNames', {'Description'});

            writetable(firstData, inputFile, 'Sheet', 'CycleA');
            writetable(secondData, inputFile, 'Sheet', 'CycleB');
            writetable(infoData, inputFile, 'Sheet', 'Info');

            result = nevPreprocessExcel(inputFile, 'SampleTime_s', 0.05);

            testCase.verifyEqual(numel(result.ProcessedSheets), 2);
            testCase.verifyEqual(sum(strcmp(result.QualityReport.Status, 'Processed')), 2);
            testCase.verifyEqual(sum(strcmp(result.QualityReport.Status, 'Skipped')), 1);
            testCase.verifyTrue(isfile(result.OutputFile));
        end

        function testLargeGapIsNotInterpolated(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'gap_input.xlsx');
            inputData = table( ...
                [0; 0.1; 1.0; 1.1], ...
                [0; 10; 100; 110], ...
                'VariableNames', {'Time', 'VehicleSpeed_kph'});
            writetable(inputData, inputFile, 'Sheet', 'CycleA');

            result = nevPreprocessExcel(inputFile, ...
                'SampleTime_s', 0.1, ...
                'MaxInterpolationGap_s', 0.2);
            outputData = readtable(result.OutputFile, ...
                'Sheet', result.ProcessedSheets{1});

            testCase.verifyEqual(outputData.VehicleSpeed_kph(1:2), [0; 10], ...
                'AbsTol', 1e-10);
            testCase.verifyTrue(all(isnan(outputData.VehicleSpeed_kph(3:10))));
            testCase.verifyEqual(outputData.VehicleSpeed_kph(11:12), [100; 110], ...
                'AbsTol', 1e-10);
        end

        function testExplicitTimeColumnMapping(testCase)
            inputFile = fullfile(testCase.WorkFolder, 'mapped_input.xlsx');
            inputData = table([0; 0.1], [0; 10], ...
                'VariableNames', {'TestTime', 'VehSpd'});
            writetable(inputData, inputFile, 'Sheet', 'CycleA');

            signalMap = struct('time_s', 'TestTime', ...
                'vehicle_speed_kph', 'VehSpd');
            result = nevPreprocessExcel(inputFile, 'SignalMap', signalMap);

            testCase.verifyTrue(isfile(result.OutputFile));
            testCase.verifyEqual(result.QualityReport.Status{1}, 'Processed');
        end
    end
end
