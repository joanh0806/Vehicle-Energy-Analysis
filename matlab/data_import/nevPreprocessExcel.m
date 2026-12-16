function result = nevPreprocessExcel(inputFile, varargin)
% NEVPREPROCESSEXCEL Read, validate and resample NEV test data.
%
%   RESULT = NEVPREPROCESSEXCEL(INPUTFILE) supports Excel workbooks and CSV
%   files. Excel worksheets are processed individually; a CSV is treated as
%   one data table. Numeric signals are resampled at 0.05 s by default, and
%   results are written to a new workbook named "<source>_Output.xlsx".
%
%   Name-value options:
%       'SampleTime_s'            Resampling interval in seconds (default 0.05)
%       'SheetNames'              "all" or a list of worksheet names
%       'TimeColumn'              Explicit time-column name (optional)
%       'SignalMap'               Struct of canonical-name-to-column mappings
%       'DuplicateTimePolicy'     "mean" (default), "first", or "error"
%       'MaxInterpolationGap_s'   Do not interpolate across larger gaps
%                                 (default Inf; no gap limit)
%       'OutputFile'              Explicit output .xlsx path (optional)
%       'Overwrite'               Replace output workbook (default false)
%       'MaxOutputRows'            Safety limit (default 2,000,000)
%
%   The source workbook is never modified. Numeric columns are linearly
%   interpolated. Non-numeric columns are carried forward from the previous
%   sample. Missing numeric values are not silently extrapolated: only
%   intervals with two valid adjacent samples are interpolated.
%
%   Example:
%       result = nevPreprocessExcel("E:\TestData\CDCS.xlsx", ...
%           'SampleTime_s', 0.05, ...
%           'DuplicateTimePolicy', 'mean', ...
%           'MaxInterpolationGap_s', 0.5);
%
%   MATLAB R2020b or newer is required (uses readtable VariableNamingRule).
%
%   See also READTABLE, WRITETABLE, INTERP1.

    parser = inputParser;
    parser.FunctionName = mfilename;
    addRequired(parser, 'inputFile', @(x) ischar(x) || (isstring(x) && isscalar(x)));
    addParameter(parser, 'SampleTime_s', 0.05, ...
        @(x) isnumeric(x) && isscalar(x) && isfinite(x) && x > 0);
    addParameter(parser, 'SheetNames', "all", ...
        @(x) ischar(x) || isstring(x) || iscellstr(x)); %#ok<ISCLSTR>
    addParameter(parser, 'TimeColumn', "", ...
        @(x) ischar(x) || (isstring(x) && isscalar(x)));
    addParameter(parser, 'SignalMap', struct(), @isstruct);
    addParameter(parser, 'DuplicateTimePolicy', "mean", ...
        @(x) (ischar(x) || (isstring(x) && isscalar(x))) && ...
        any(strcmpi(string(x), ["mean", "first", "error"])));
    addParameter(parser, 'MaxInterpolationGap_s', Inf, ...
        @(x) isnumeric(x) && isscalar(x) && x > 0);
    addParameter(parser, 'OutputFile', "", ...
        @(x) ischar(x) || (isstring(x) && isscalar(x)));
    addParameter(parser, 'Overwrite', false, ...
        @(x) islogical(x) && isscalar(x));
    addParameter(parser, 'MaxOutputRows', 2000000, ...
        @(x) isnumeric(x) && isscalar(x) && isfinite(x) && ...
        x >= 2 && fix(x) == x);
    parse(parser, inputFile, varargin{:});
    opts = parser.Results;

    inputFile = char(string(inputFile));
    if ~isfile(inputFile)
        error('nevPreprocessExcel:InputNotFound', ...
            'Input file does not exist: %s', inputFile);
    end

    [sourceFolder, sourceName] = fileparts(inputFile);
    if isempty(sourceFolder)
        sourceFolder = pwd;
    end

    if strlength(string(opts.OutputFile)) == 0
        outputFile = fullfile(sourceFolder, [sourceName, '_Output.xlsx']);
    else
        outputFile = char(string(opts.OutputFile));
        [outFolder, outName, outExt] = fileparts(outputFile);
        if isempty(outFolder)
            outFolder = sourceFolder;
        end
        if isempty(outExt)
            outExt = '.xlsx';
        end
        if ~strcmpi(outExt, '.xlsx')
            error('nevPreprocessExcel:OutputExtension', ...
                'OutputFile must use the .xlsx extension.');
        end
        outputFile = fullfile(outFolder, [outName, outExt]);
    end

    if isfile(outputFile)
        if opts.Overwrite
            delete(outputFile);
        else
            outputFile = makeAvailableOutputName(outputFile);
        end
    end

    [~, ~, inputExtension] = fileparts(inputFile);
    inputExtension = lower(string(inputExtension));
    isCsvInput = inputExtension == ".csv";

    excelExtensions = [".xlsx", ".xls", ".xlsm", ".xlsb", ...
        ".xltx", ".xltm", ".ods"];
    if ~isCsvInput && ~any(inputExtension == excelExtensions)
        error('nevPreprocessExcel:UnsupportedFileType', ...
            ['Unsupported input extension "%s". Supported formats are Excel ' ...
             '(.xlsx, .xls, .xlsm, .xlsb, .xltx, .xltm, .ods) and CSV (.csv).'], ...
            inputExtension);
    end

    if isCsvInput
        availableSheets = "CSV_Data";
    else
        availableSheets = string(sheetnames(inputFile));
    end
    requestedSheets = normalizeSheetSelection(opts.SheetNames, availableSheets);

    processedTables = {};
    processedSheetNames = {};
    summaryRows = cell(0, 12);
    signalRows = cell(0, 9);

    for sheetIndex = 1:numel(requestedSheets)
        currentSheet = requestedSheets(sheetIndex);
        inputRows = NaN;
        invalidTimeRows = NaN;
        duplicateCount = NaN;
        nonMonotonicCount = NaN;

        try
            if isCsvInput
                if ~strcmpi(currentSheet, "CSV_Data")
                    error('nevPreprocessExcel:SheetNotFound', ...
                        'CSV input has one logical data sheet named "CSV_Data".');
                end
                % Detect the CSV delimiter and import settings first.
                % This supports comma-, semicolon-, and tab-delimited text
                % where MATLAB's import detection can identify the separator.
                importOptions = detectImportOptions(inputFile);
                if isprop(importOptions, 'VariableNamingRule')
                    importOptions.VariableNamingRule = 'preserve';
                end
                dataTable = readtable(inputFile, importOptions);
            else
                if ~any(strcmpi(currentSheet, availableSheets))
                    error('nevPreprocessExcel:SheetNotFound', ...
                        'Worksheet "%s" was not found in the workbook.', currentSheet);
                end
                dataTable = readtable(inputFile, ...
                    'Sheet', char(currentSheet), ...
                    'VariableNamingRule', 'preserve');
            end

            inputRows = height(dataTable);
            if width(dataTable) < 1 || height(dataTable) < 1
                error('nevPreprocessExcel:EmptySheet', ...
                    'Worksheet "%s" is empty.', currentSheet);
            end

            variableNames = string(dataTable.Properties.VariableNames);
            timeColumnName = resolveTimeColumn( ...
                variableNames, opts.TimeColumn, opts.SignalMap);

            [timeSeconds, invalidMask, timeNote] = ...
                convertTimeToSeconds(dataTable.(char(timeColumnName)));

            invalidTimeRows = sum(invalidMask);
            missingNumericCells = countMissingNumericCells(dataTable);
            currentSignalRows = buildSignalQualityRows( ...
                dataTable, currentSheet, opts.SignalMap);
            signalRows = [signalRows; currentSignalRows]; %#ok<AGROW>

            validRows = ~invalidMask;
            if sum(validRows) < 1
                error('nevPreprocessExcel:NoValidTime', ...
                    'Worksheet "%s" has no valid time values.', currentSheet);
            end

            dataTable = dataTable(validRows, :);
            timeSeconds = timeSeconds(validRows);
            nonMonotonicCount = sum(diff(timeSeconds) < 0);

            [timeSeconds, sortOrder] = sort(timeSeconds(:), 'ascend');
            dataTable = dataTable(sortOrder, :);

            timeDifferences = diff(timeSeconds);
            duplicateCount = sum(timeDifferences == 0);
            duplicatePolicy = lower(string(opts.DuplicateTimePolicy));
            if duplicateCount > 0 && duplicatePolicy == "error"
                error('nevPreprocessExcel:DuplicateTime', ...
                    'Worksheet "%s" contains %d duplicate time stamps.', ...
                    currentSheet, duplicateCount);
            end

            [timeSeconds, dataTable] = collapseDuplicateTimes( ...
                timeSeconds, dataTable, duplicatePolicy);

            if numel(timeSeconds) < 2
                resampleTime = timeSeconds(:);
            else
                duration_s = timeSeconds(end) - timeSeconds(1);
                outputCount = floor(duration_s / opts.SampleTime_s + 1e-10) + 1;
                if outputCount > opts.MaxOutputRows
                    error('nevPreprocessExcel:OutputTooLarge', ...
                        ['Resampling would create %d rows. Increase SampleTime_s ' ...
                         'or MaxOutputRows after checking the input data.'], outputCount);
                end
                resampleTime = timeSeconds(1) + ...
                    (0:outputCount-1)' * opts.SampleTime_s;
            end

            outputTable = resampleDataTable( ...
                dataTable, timeSeconds, resampleTime, timeColumnName, ...
                opts.MaxInterpolationGap_s);

            usedSheetNames = [{'QualityReport'}, {'SignalQuality'}, processedSheetNames(:)'];
            outputSheet = makeValidSheetName( ...
                char(currentSheet), '_Resampled', usedSheetNames);

            processedTables{end+1, 1} = outputTable; %#ok<AGROW>
            processedSheetNames{end+1, 1} = outputSheet; %#ok<AGROW>

            if numel(timeSeconds) > 1
                maxTimeStep = max(diff(timeSeconds));
                medianTimeStep = median(diff(timeSeconds));
            else
                maxTimeStep = NaN;
                medianTimeStep = NaN;
            end

            noteParts = {sprintf('Detected time column: %s.', char(timeColumnName))};
            if strlength(timeNote) > 0
                noteParts{end+1} = char(timeNote); %#ok<AGROW>
            end
            if duplicateCount > 0
                noteParts{end+1} = sprintf( ...
                    'Duplicate timestamps handled using "%s".', duplicatePolicy); %#ok<AGROW>
            end
            if nonMonotonicCount > 0
                noteParts{end+1} = sprintf( ...
                    '%d non-monotonic time steps; rows were sorted by time.', ...
                    nonMonotonicCount); %#ok<AGROW>
            end
            noteParts{end+1} = sprintf( ...
                'Missing numeric cells in source data: %d.', missingNumericCells); %#ok<AGROW>
            noteText = strjoin(noteParts, ' ');

            summaryRows(end+1, :) = { ...
                char(currentSheet), 'Processed', inputRows, height(outputTable), ...
                invalidTimeRows, duplicateCount, nonMonotonicCount, ...
                missingNumericCells, maxTimeStep, medianTimeStep, ...
                outputSheet, noteText}; %#ok<AGROW>

        catch ME
            skipNote = sprintf('%s: %s', ME.identifier, ME.message);
            summaryRows(end+1, :) = { ...
                char(currentSheet), 'Skipped', inputRows, NaN, ...
                invalidTimeRows, duplicateCount, nonMonotonicCount, ...
                NaN, NaN, NaN, '', skipNote}; %#ok<AGROW>
            warning('nevPreprocessExcel:SheetSkipped', ...
                'Skipped worksheet "%s": %s', currentSheet, ME.message);
        end
    end

    if isempty(processedTables)
        if isempty(summaryRows)
            failureDetails = 'No data sheets were selected.';
        else
            failureMessages = strings(size(summaryRows, 1), 1);
            for failureIndex = 1:size(summaryRows, 1)
                failureMessages(failureIndex) = string(summaryRows{failureIndex, 1}) + ...
                    ": " + string(summaryRows{failureIndex, 12});
            end
            failureDetails = strjoin(failureMessages, newline);
        end
        error('nevPreprocessExcel:NoProcessedSheets', ...
            'No data sheet could be processed. Detailed reason(s):\n%s', ...
            failureDetails);
    end

    summaryReport = cell2table(summaryRows, 'VariableNames', { ...
        'SheetName', 'Status', 'InputRows', 'OutputRows', ...
        'InvalidTimeRows', 'DuplicateTimeStamps', 'NonMonotonicSteps', ...
        'MissingNumericCells', 'MaxInputTimeStep_s', 'MedianInputTimeStep_s', ...
        'OutputSheet', 'Notes'});

    if isempty(signalRows)
        signalReport = table();
    else
        signalReport = cell2table(signalRows, 'VariableNames', { ...
            'SheetName', 'VariableName', 'StandardSignalName', 'DataType', ...
            'MissingCount', 'NonFiniteCount', 'Minimum', 'Maximum', ...
            'OutOfRangeCount'});
    end

    for k = 1:numel(processedTables)
        writetable(processedTables{k}, outputFile, ...
            'Sheet', processedSheetNames{k});
    end
    writetable(summaryReport, outputFile, 'Sheet', 'QualityReport');
    if ~isempty(signalReport)
        writetable(signalReport, outputFile, 'Sheet', 'SignalQuality');
    end

    result = struct();
    result.InputFile = inputFile;
    result.OutputFile = outputFile;
    result.ProcessedSheets = processedSheetNames;
    result.QualityReport = summaryReport;
    result.SignalQuality = signalReport;
    result.SampleTime_s = opts.SampleTime_s;

    fprintf('\nNEV test data preprocessing completed.\n');
    fprintf('Input : %s\n', inputFile);
    fprintf('Output: %s\n', outputFile);
    fprintf('Sheets processed: %d / %d\n\n', ...
        numel(processedTables), numel(requestedSheets));
    disp(summaryReport);
end


function requestedSheets = normalizeSheetSelection(selection, availableSheets)
    if ischar(selection) || (isstring(selection) && isscalar(selection))
        selection = string(selection);
        if strcmpi(selection, "all")
            requestedSheets = availableSheets;
        else
            requestedSheets = selection;
        end
    else
        requestedSheets = string(selection(:));
    end
end


function columnName = resolveTimeColumn(variableNames, requestedName, signalMap)
    columnName = "";
    if strlength(string(requestedName)) > 0
        columnName = findExactColumn(variableNames, string(requestedName));
        if strlength(columnName) == 0
            error('nevPreprocessExcel:TimeColumnNotFound', ...
                'Specified TimeColumn "%s" does not exist.', string(requestedName));
        end
        return;
    end

    if isfield(signalMap, 'time_s') && ...
            strlength(string(signalMap.time_s)) > 0
        columnName = findExactColumn(variableNames, string(signalMap.time_s));
        if strlength(columnName) == 0
            error('nevPreprocessExcel:TimeColumnNotFound', ...
                'SignalMap.time_s refers to missing column "%s".', ...
                string(signalMap.time_s));
        end
        return;
    end

    aliases = ["time", "times", "timesec", "timesecs", "timestamp", ...
        "testtime", "testtimes", "relativetime", "relativetimes", ...
        "elapsedtime", "elapsedtimes", "运行时间", "时间", "时间s", ...
        "试验时间", "相对时间", "测试时间"];
    columnName = findAliasedColumn(variableNames, aliases);
    if strlength(columnName) == 0
        error('nevPreprocessExcel:TimeColumnNotFound', ...
            ['Could not detect a time column. Imported columns: %s. ' ...
             'Set the TimeColumn option explicitly.'], ...
            strjoin(cellstr(variableNames), ', '));
    end
end


function columnName = findExactColumn(variableNames, requestedName)
    match = find(strcmpi(variableNames, requestedName), 1);
    if isempty(match)
        target = normalizeName(requestedName);
        for k = 1:numel(variableNames)
            if normalizeName(variableNames(k)) == target
                match = k;
                break;
            end
        end
    end
    if isempty(match)
        columnName = "";
    else
        columnName = variableNames(match);
    end
end


function columnName = findAliasedColumn(variableNames, aliases)
    normalizedVariables = strings(size(variableNames));
    normalizedAliases = strings(size(aliases));
    for k = 1:numel(variableNames)
        normalizedVariables(k) = normalizeName(variableNames(k));
    end
    for k = 1:numel(aliases)
        normalizedAliases(k) = normalizeName(aliases(k));
    end
    match = find(ismember(normalizedVariables, normalizedAliases), 1);
    if isempty(match)
        columnName = "";
    else
        columnName = variableNames(match);
    end
end


function normalized = normalizeName(value)
    normalized = lower(strip(string(value)));
    % Remove a UTF-8 BOM and common full-width punctuation from CSV headers.
    normalized = erase(normalized, string(char(65279)));
    normalized = erase(normalized, ["（", "）", "【", "】"]);
    normalized = regexprep(normalized, '[\s_\-\(\)\[\]\{\}%/\\\.]', '');
end


function [timeSeconds, invalidMask, note] = convertTimeToSeconds(timeValues)
    note = "";
    if isnumeric(timeValues)
        timeSeconds = double(timeValues(:));
        invalidMask = ~isfinite(timeSeconds);
    elseif isduration(timeValues)
        timeValues = timeValues(:);
        invalidMask = ismissing(timeValues);
        firstValid = find(~invalidMask, 1, 'first');
        if isempty(firstValid)
            timeSeconds = NaN(size(timeValues));
        else
            timeSeconds = seconds(timeValues - timeValues(firstValid));
        end
        timeSeconds(invalidMask) = NaN;
        note = "Duration time values converted to elapsed seconds from the first valid sample.";
    elseif isdatetime(timeValues)
        timeValues = timeValues(:);
        invalidMask = isnat(timeValues);
        firstValid = find(~invalidMask, 1, 'first');
        if isempty(firstValid)
            timeSeconds = NaN(size(timeValues));
        else
            timeSeconds = seconds(timeValues - timeValues(firstValid));
        end
        timeSeconds(invalidMask) = NaN;
        note = "Datetime values converted to elapsed seconds from the first valid sample.";
    else
        error('nevPreprocessExcel:UnsupportedTimeType', ...
            'Time column must be numeric, duration, or datetime. Convert text time values first.');
    end
    invalidMask = invalidMask | ~isfinite(timeSeconds);
end


function count = countMissingNumericCells(dataTable)
    count = 0;
    for j = 1:width(dataTable)
        values = dataTable{:, j};
        if isnumeric(values)
            count = count + sum(isnan(values(:)));
        end
    end
end


function rows = buildSignalQualityRows(dataTable, sheetName, signalMap)
    rows = cell(0, 9);
    variableNames = string(dataTable.Properties.VariableNames);
    for j = 1:width(dataTable)
        values = dataTable{:, j};
        if ~isnumeric(values)
            continue;
        end
        values = double(values(:));
        finiteMask = isfinite(values);
        missingCount = sum(isnan(values));
        nonFiniteCount = sum(~finiteMask);
        finiteValues = values(finiteMask);

        if isempty(finiteValues)
            minValue = NaN;
            maxValue = NaN;
        else
            minValue = min(finiteValues);
            maxValue = max(finiteValues);
        end

        [standardName, lowerLimit, upperLimit] = identifyStandardSignal( ...
            variableNames(j), signalMap);
        if isempty(finiteValues) || ~isfinite(lowerLimit) || ~isfinite(upperLimit)
            outOfRangeCount = NaN;
        else
            outOfRangeCount = sum(finiteValues < lowerLimit | finiteValues > upperLimit);
        end

        rows(end+1, :) = { ...
            char(sheetName), char(variableNames(j)), standardName, 'numeric', ...
            missingCount, nonFiniteCount, minValue, maxValue, outOfRangeCount}; %#ok<AGROW>
    end
end


function [standardName, lowerLimit, upperLimit] = identifyStandardSignal(variableName, signalMap)
    standardName = '';
    lowerLimit = NaN;
    upperLimit = NaN;

    mappedFields = fieldnames(signalMap);
    for k = 1:numel(mappedFields)
        mappedColumn = string(signalMap.(mappedFields{k}));
        if strlength(mappedColumn) > 0 && ...
                normalizeName(mappedColumn) == normalizeName(variableName)
            standardName = mappedFields{k};
            break;
        end
    end

    if isempty(standardName)
        normalized = normalizeName(variableName);
        speedAliases = normalizeName(["vehiclespeedkph", "vehiclespeedkmh", ...
            "speedkph", "车速kmh", "车速公里每小时"]);
        socAliases = normalizeName(["socpct", "socpercent", "bmssocpct", ...
            "电池soc百分比", "动力电池soc百分比", "整车soc百分比"]);
        if any(normalized == speedAliases)
            standardName = 'vehicle_speed_kph';
        elseif any(normalized == socAliases)
            standardName = 'soc_pct';
        end
    end

    switch standardName
        case 'vehicle_speed_kph'
            lowerLimit = 0;
            upperLimit = 300;
        case 'soc_pct'
            lowerLimit = 0;
            upperLimit = 100;
    end
end


function [uniqueTime, outputTable] = collapseDuplicateTimes(timeSeconds, dataTable, policy)
    [uniqueTime, ~, groupIndex] = unique(timeSeconds, 'sorted');
    if numel(uniqueTime) == numel(timeSeconds)
        outputTable = dataTable;
        return;
    end

    firstIndex = accumarray(groupIndex, (1:numel(groupIndex))', [], @min);
    outputTable = dataTable(firstIndex, :);
    if policy == "first"
        return;
    end

    for j = 1:width(dataTable)
        variableName = dataTable.Properties.VariableNames{j};
        values = dataTable.(variableName);
        if isnumeric(values)
            averaged = accumarray(groupIndex, double(values(:)), ...
                [numel(uniqueTime), 1], @meanIgnoringNaN, NaN);
            outputTable.(variableName) = averaged;
        end
    end
end


function value = meanIgnoringNaN(values)
    values = values(isfinite(values));
    if isempty(values)
        value = NaN;
    else
        value = mean(values);
    end
end


function outputTable = resampleDataTable( ...
        dataTable, originalTime, resampleTime, timeColumnName, maxGap_s)

    outputTable = table();
    timeColumnName = char(timeColumnName);
    outputTable.(timeColumnName) = resampleTime(:);

    variableNames = dataTable.Properties.VariableNames;
    for j = 1:numel(variableNames)
        variableName = variableNames{j};
        if strcmp(variableName, timeColumnName)
            continue;
        end

        values = dataTable.(variableName);
        if isnumeric(values) && isvector(values)
            outputTable.(variableName) = resampleNumericSignal( ...
                originalTime, double(values(:)), resampleTime, maxGap_s);
        elseif isvector(values)
            outputTable.(variableName) = resamplePrevious( ...
                originalTime, values(:), resampleTime);
        else
            warning('nevPreprocessExcel:UnsupportedVariableShape', ...
                'Variable "%s" is not a vector and was skipped.', variableName);
        end
    end
end


function resampled = resampleNumericSignal(time, values, queryTime, maxGap_s)
    resampled = NaN(numel(queryTime), 1);
    if numel(time) == 1
        if isfinite(values(1))
            resampled(:) = values(1);
        end
        return;
    end

    % Preserve original samples that fall exactly on the output time grid,
    % including endpoints around a gap that is intentionally not interpolated.
    for k = 1:numel(time)
        if isfinite(values(k))
            tolerance = max(1e-12, 4 * eps(max(1, abs(time(k)))));
            exactMask = abs(queryTime - time(k)) <= tolerance;
            resampled(exactMask) = values(k);
        end
    end

    for k = 1:numel(time)-1
        if ~isfinite(values(k)) || ~isfinite(values(k+1))
            continue;
        end
        interval = time(k+1) - time(k);
        if interval <= 0 || interval > maxGap_s
            continue;
        end
        mask = queryTime >= time(k) & queryTime <= time(k+1);
        if any(mask)
            fraction = (queryTime(mask) - time(k)) ./ interval;
            resampled(mask) = values(k) + ...
                (values(k+1) - values(k)) .* fraction;
        end
    end
end


function resampled = resamplePrevious(time, values, queryTime)
    if numel(time) == 1
        resampled = repmat(values(1), numel(queryTime), 1);
        return;
    end

    sampleIndex = interp1(time, (1:numel(time))', queryTime, 'previous');
    sampleIndex(queryTime < time(1) | queryTime > time(end)) = NaN;

    firstValue = values(1);
    resampled = repmat(firstValue, numel(queryTime), 1);
    validIndex = ~isnan(sampleIndex);
    sampleIndex(validIndex) = max(1, min(numel(time), sampleIndex(validIndex)));
    resampled(validIndex) = values(sampleIndex(validIndex));
end


function outputFile = makeAvailableOutputName(outputFile)
    [folder, name, extension] = fileparts(outputFile);
    suffix = 2;
    candidate = fullfile(folder, [name, '_', num2str(suffix), extension]);
    while isfile(candidate)
        suffix = suffix + 1;
        candidate = fullfile(folder, [name, '_', num2str(suffix), extension]);
    end
    outputFile = candidate;
end


function sheetName = makeValidSheetName(sourceName, suffix, usedNames)
    sheetName = regexprep(string(sourceName), '[:\\/?*\[\]]', '_');
    sheetName = strip(sheetName);
    if strlength(sheetName) == 0
        sheetName = "Sheet";
    end

    suffix = string(suffix);
    maxBaseLength = 31 - strlength(suffix);
    if strlength(sheetName) > maxBaseLength
        sheetName = extractBefore(sheetName, maxBaseLength + 1);
    end
    candidate = sheetName + suffix;

    counter = 2;
    while any(strcmpi(candidate, string(usedNames)))
        extra = "_" + counter;
        allowedBaseLength = 31 - strlength(suffix) - strlength(extra);
        baseName = extractBefore(sheetName, allowedBaseLength + 1);
        candidate = baseName + suffix + extra;
        counter = counter + 1;
    end
    sheetName = char(candidate);
end
