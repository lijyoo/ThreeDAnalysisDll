function ThreeDAnalysisDll(jsonStr,zArray)
% =========================================================================
% File Name:      ThreeDAnalysisDll.m
% Author:         Jianyu Li
% Affiliation:    [ZheJiang University.Kuang Lab]
% Created Date:   June 12, 2025
% Version:        v1.0
%
% Description:
%   This function is designed for 3D image analysis. It supports both
%   standalone MATLAB usage and external calls via C# integration.
%   The function accepts JSON-formatted parameters and a matrix input,
%   performs visualization and profile analysis, and outputs results
%   accordingly.
%
% License:
%   Copyright (c) 2025 Kuang Lab& Jianyu Li. All rights reserved.
%   This software is intended for research and educational use only.
%   Redistribution, modification, or commercial use without permission
%   is strictly prohibited.
%
% Contact:
%   Email: 22330097@zju.edu.cn
% =========================================================================

%% 默认参数配置
        if nargin < 2 % 如果没有参数，使用默认数据进行调试
            % 默认 zArray（模拟图像数据）
            zArray = peaks(200);  % 200x200 的示例数据
            zArray = zArray .* log(1 + abs(zArray));
            % 默认 jsonStr（视场大小、采样信息等）
            jsonStr = jsonencode(struct( 'Magnification', '10X', 'Zoom', 1,  'XPixels', 1024,'YPixels', 1024, 'ZUpper', 20.0, 'ZLower', -20.0, 'ZPitch', 1,  'PZPitch', 0.1, 'XRange', 1400.0, 'YRange', 1400.0));
          
        end
%% UI色彩风格
            UIStyle = struct();   %统一管理UI色彩风格
            UIStyle.BackgroundColor       = [0.12, 0.15, 0.20];% 整体背景颜色
            UIStyle.ButtonBackgroundColor = [0.1, 0.2, 0.3];% 按钮背景颜色
            UIStyle.ButtonFontColor       = [0.9, 0.9, 0.9];% 按钮字体颜色
            UIStyle.AxBgColor = [0.1 0.15 0.25];% 坐标轴背景颜色
            UIStyle.AxAxisColor = [1 1 1];% 坐标轴颜色
            UIStyle.GridColor = [0.6 0.6 0.6];% 坐标轴网格颜色
            UIStyle.PanelBgColor = [0.1, 0.15, 0.25];    % 面板背景色，深蓝色调
            UIStyle.PanelFgColor = [1, 1, 1];             % 面板文字颜色，白色
            UIStyle.PlotLineColor = [0 0.7 1];  % axline绘制曲线颜色，明蓝
            UIStyle.TextColor = [1 1 1];   % axline标记文字颜色，白色
%% UI界面设置与初始化
        % 创建主窗口
        fig = figure('Name', '三维形貌分析软件', 'Position', [100, 100, 1400, 800],'Color', UIStyle.BackgroundColor);
        FontName = 'Microsoft YaHei';
        uicontrol('Style', 'pushbutton', ...
              'String', '导入Excel文件', ...
              'Units', 'normalized', ...
              'Position', [0.01, 0.93, 0.1, 0.05], ...
              'BackgroundColor', UIStyle.ButtonBackgroundColor, ...
              'ForegroundColor', UIStyle.ButtonFontColor, ...
              'FontName',FontName,...
              'FontWeight', 'bold', ...
              'FontSize',9,...
              'Callback', @importExcelCallback, ...
              'TooltipString', '点击导入Excel文件');
        
        % 创建三维图窗口（左上角）
        ax3D = axes('Parent', fig, 'Position', [0.16, 0.50, 0.31, 0.4]); 
    
        % 创建伪彩图窗口（中间左侧）
        axImage = axes('Parent', fig, 'Position', [0.52, 0.50, 0.35, 0.4]); 
    
        % 创建数据曲线窗口（底部中间）
        axLine = axes('Parent', fig, 'Position', [0.16, 0.05, 0.71, 0.35]); 
        % 统一设置坐标轴风格
        axesArray = [ax3D, axImage, axLine];
        for ax = axesArray
            set(ax, 'Color', UIStyle.AxBgColor, 'XColor', UIStyle.AxAxisColor , 'YColor', UIStyle.AxAxisColor );
            grid(ax, 'on');
            box(ax, 'on');
            ax.FontSize = 12;
        end
    
        buttonStyle = { ...
        'Style', 'pushbutton', ...
        'Units', 'normalized', ...
        'FontSize', 9, ...
        'FontWeight', 'bold', ...
        'FontName',FontName,...
        'BackgroundColor', UIStyle.ButtonBackgroundColor, ...    % 深蓝灰背景
        'ForegroundColor', UIStyle.ButtonFontColor};       % 高亮白字
    
        %创建伪彩图选项卡组（tab group）
        tabImageGroup = uitabgroup('Parent', fig, 'Position', [0.88, 0.50, 0.1, 0.4]); % 设置位置为相对位置
        tabImage = uitab('Parent', tabImageGroup, 'Title', '伪彩图工具','FontName',FontName);
        
        uicontrol('Parent', tabImage, buttonStyle{:}, ...
                  'String','One Line', 'Position', [0.07, 0.7, 0.35, 0.25], ...
                  'Callback', @selectLineCallback);
        uicontrol('Parent', tabImage, buttonStyle{:}, ...
                  'String','De-tilt', 'Position', [0.07, 0.37, 0.35, 0.25], ...
                  'Callback',@removeTiltCallback);
        uicontrol('Parent', tabImage, buttonStyle{:}, ...
                  'String','Multi-Line', 'Position', [0.5, 0.7, 0.35, 0.25], ...
                  'Callback', @selectMultipleLinesCallback);
        uicontrol('Parent', tabImage, buttonStyle{:}, ...
                  'String','Region', 'Position', [0.5, 0.37, 0.35, 0.25], ...
                  'Callback', @regionSelectionCallback);
        uicontrol('Parent', tabImage, buttonStyle{:}, ...
                  'String','Circle', 'Position', [0.07, 0.04, 0.35, 0.25], ...
                  'Callback', @circleCallback);
        % 创建数据曲线选项卡组
        tabdataGroup = uitabgroup('Parent', fig, 'Position', [0.88, 0.1, 0.1, 0.3]);
        dataTab = uitab('Parent', tabdataGroup, 'Title', '数据曲线工具','FontName',FontName);
    
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', '点-点', 'Position', [0.07, 0.74, 0.35, 0.2], 'Callback', @pointToPointCallback);
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', '线-线', 'Position', [0.57, 0.74, 0.35, 0.2], 'Callback', @lineToLineCallback);
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', 'Max-Min', 'Position', [0.07, 0.52, 0.35, 0.2], 'Callback', @maxMinCallback);
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', '清除', 'Position', [0.07, 0.08, 0.35, 0.2], 'Callback', @clearPlotCallback);
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', 'Ra', 'Position', [0.07, 0.30, 0.35, 0.2], 'Callback', @raMeasurementCallback);
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', 'SurRa', 'Position', [0.57, 0.30, 0.35, 0.2], 'Callback', @surfaceRaCallback);
        uicontrol('Parent', dataTab, buttonStyle{:}, 'String', 'Inter', 'Position',  [0.57, 0.52, 0.35, 0.2],'Callback', @interlineCallback);
        % 滤波工具页
        filterTab = uitab('Parent', tabdataGroup, 'Title', '滤波降噪','FontName',FontName);
        
        uicontrol('Parent', filterTab, buttonStyle{:}, 'String', '高斯滤波', 'Position', [0.07, 0.7, 0.35, 0.25], 'Callback', @applyGaussianFilter);
        uicontrol('Parent', filterTab, buttonStyle{:}, 'String', '双边滤波', 'Position', [0.57, 0.7, 0.35, 0.25], 'Callback', @bilateralFilterCallback);
        uicontrol('Parent', filterTab, buttonStyle{:}, 'String', '中值滤波', 'Position', [0.07, 0.37, 0.35, 0.25], 'Callback', @applyMedianFilter);
        
        set(tabImage, 'BackgroundColor', UIStyle.BackgroundColor);
        set(dataTab, 'BackgroundColor', UIStyle.BackgroundColor);
        set(filterTab, 'BackgroundColor', UIStyle.BackgroundColor);
    
        % 创建独立、通用的 UITable
        dataTable = uitable(fig, ...
            'Units', 'normalized', ...
            'Position', [0.01, 0.05, 0.10, 0.34], ... % 自行调整位置和大小
            'ColumnName', {}, ...                     % 初始列名为空，可动态修改
            'ColumnEditable', [], ...                 % 默认不可编辑，可按需调整
            'RowName', {}, ...                        % 不显示行名
            'FontSize', 11, ...
            'FontName',FontName,...
            'BackgroundColor', [1 1 1], ...
            'ForegroundColor', [0 0 0], ...
            'Tag', 'DataTable','Visible', 'off');                      % Tag方便后续获取

        % === 给伪彩图添加右键菜单 ===
        cmImage = uicontextmenu;
        axImage.UIContextMenu = cmImage;
        uimenu(cmImage, 'Label', '切换坐标单位','Callback', @(src,evt) toggleAxisUnits(axImage));
        
        % === 给三维图添加右键菜单 ===
        cm3D = uicontextmenu;
        ax3D.UIContextMenu = cm3D;
        uimenu(cm3D, 'Label', '切换坐标单位', 'Callback', @(src,evt) toggleAxisUnits(ax3D));

        % 数据变量
        data = []; % 存储导入的Excel数据
        lineData = []; % 存储伪彩图直线上的数据

        % 添加在全局变量或主函数初始化区
        FOV = []; % 单位：微米，分别是X和Y方向的视场
        pixelSize=[];   % 每像素尺寸 [umX, umY]
        global rows cols
    
        config = jsondecode(jsonStr);
        % 提取关键参数
        FOV = [config.XRange, config.YRange];
        xPixels = config.XPixels;
        yPixels = config.YPixels;
        pixelSize = FOV ./ [xPixels, yPixels];
        zRange = [config.ZLower, config.ZUpper];

        % 参数查看面板区域：右上角
        uipanelParam = uipanel('Title','参数配置','FontSize',11,'FontName',FontName,...
                           'Position',[0.01, 0.42, 0.1, 0.5], ...
                           'BackgroundColor', UIStyle.PanelBgColor, ...
                           'ForegroundColor', UIStyle.PanelFgColor);  % 标题颜色
    
        % 通用函数：创建一组标签和只读输入框
        % 只需要 yPos 和 FontName，其余参数用默认值
        createParamField(uipanelParam, '物镜倍率',        'Objective_Input', 0.85, FontName);
        createParamField(uipanelParam, 'Zoom倍率',    'Zoom_Input',      0.72, FontName);
        
        % 指定 editWidth 和 isEditable
        createParamField(uipanelParam, '视场(μm×μm)', 'FOV_Input',       0.59, FontName, 0.5, true);
        
        % 指定 editWidth（不编辑）
        createParamField(uipanelParam, '像素(X×Y)',   'Pixels_Input',    0.46, FontName, 0.5);
        
        % 指定 editWidth（不编辑）
        createParamField(uipanelParam, 'Z轴范围(μm)', 'ZRange_Input',    0.33, FontName, 0.62);
        
        % 只用默认 editWidth / isEditable
        createParamField(uipanelParam, 'Z步长(μm)',   'ZPitch_Input',    0.20, FontName);
        createParamField(uipanelParam, 'PZ步长(nm)',  'PZPitch_Input',   0.07, FontName);
                     
        % 设置 UI 显示
        set(findobj('Tag','Objective_Input'), 'String', config.Magnification);
        set(findobj('Tag','Zoom_Input'), 'String', num2str(config.Zoom));
        
        set(findobj('Tag','FOV_Input'), 'String', sprintf('%.0f×%.0f', FOV(1), FOV(2)));
        set(findobj('Tag','Pixels_Input'), 'String', sprintf('%d×%d', xPixels, yPixels));
        
        set(findobj('Tag','ZRange_Input'), 'String', sprintf('%.2f~%.2f', zRange(1), zRange(2)));
        set(findobj('Tag','ZPitch_Input'), 'String', num2str(config.ZPitch));
        set(findobj('Tag','PZPitch_Input'), 'String', num2str(config.PZPitch));

        [data,rows,cols,FOV,pixelSize]=initializeWithData(zArray, axImage, ax3D, UIStyle,FontName);
%%    
    %导入
    function importExcelCallback(~, ~)
        [fileName, filePath] = uigetfile({'*.xlsx;*.xls;*.csv', 'Excel Files (*.xlsx, *.xls)'; '*.*', 'All Files (*.*)'}, '选择一个Excel文件');
        if fileName == 0, return; end
        fullPath = fullfile(filePath, fileName);
        try
            data = readmatrix(fullPath)';   % Z 轴，单位 μm
        catch
            errordlg('无法读取该文件，请确保文件格式正确。', '读取错误');
            return;
        end
        if isempty(data) || size(data, 2) < 3
            errordlg('数据无效或无法解析为三维。', '数据错误');
            return;
        end
    
        [rows, cols] = size(data);
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        
        % 存到全局 appdata（挂在 figure 上）
        setappdata(gcf, 'pixelSize', pixelSize);

        % === 三维显示 ===
        axes(ax3D); 
        [X, Y] = meshgrid(1:cols, 1:rows);   % X, Y 单位：像素
        surf(X, Y, data, 'EdgeColor', 'none');
        axis tight;
        view(3);                             % 3D 视角
        set(gca, 'YDir', 'reverse');         % ✅ 关键：翻转 Y，让它和 imagesc 一致
        setAxesStyle(ax3D, '三维图', 'X（像素）', 'Y（像素）', 'Z（μm）', parula, true, UIStyle);
    
        % === 伪彩图显示（保持原样，不要转置/翻转） ===
        axes(axImage);
        imagesc(data);
        axis image;
        setAxesStyle(axImage, '伪彩图显示', '列（像素）', '行（像素）', '', jet, true, UIStyle);
    end

    %One-Line
    function selectLineCallback(~, ~)
    if isempty(data)
        errordlg('请先导入数据！', '操作错误');
        return;
    end

    % 清除原数据
    cla(axLine);
    clearCustomDraw(axLine);
    clearCustomDraw(axImage, {'CircleROI', 'CustomDraw'});

    % 用户选择直线
    uiwait(msgbox('请在伪彩图上点击两次，选择直线的起点和终点。', '提示'));
    axes(axImage);
    [x, y] = ginput(2);
    x = round(x); y = round(y);
    x = max(1, min(size(data, 2), x));
    y = max(1, min(size(data, 1), y));
    [lineX, lineY] = bresenham(x(1), y(1), x(2), y(2));

    % 获取直线上的像素高度数据
    lineData = arrayfun(@(xi, yi) data(yi, xi), lineX, lineY);

    % 横坐标（μm）
    [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
    distance_um = (0:length(lineData)-1) * mean(pixelSize);

    %% 1. 绘制距离-高度曲线
    axes(axLine);
    plot(distance_um, lineData, 'LineWidth', 1.5, 'Color', UIStyle.PlotLineColor);
    setAxesStyle(axLine, '直线截取曲线数据', '距离（μm）', '高度（μm）', '', [], false, UIStyle);
    grid on;

    %% 2. 在伪彩图上绘制直线
    axes(axImage);
    hold on;
    plot([x(1), x(2)], [y(1), y(2)], 'r-', 'LineWidth', 1, 'Tag', 'CustomDraw');
%     % 直线两端像素
%     x1 = x(1); x2 = x(2);
%     y1 = y(1); y2 = y(2);
% 
%     % 直线方向向量
%     dx = x2 - x1;
%     dy = y2 - y1;
%     len = sqrt(dx^2 + dy^2);
%     lineVec = [dx, dy] / len;          % 沿直线方向单位向量
%     perpVec = [-dy, dx] / len;         % 直线垂直方向单位向量
% 
%     % 偏移量（沿垂直方向）
%     offset_px = 20;
%     cx = mean([x1,x2]) + perpVec(1)*offset_px;
%     cy = mean([y1,y2]) + perpVec(2)*offset_px;
% 
%     % mini axes 宽高（以像素为参考，后转换为归一化）
%     miniWidth_px = len;      % 与直线长度一致
%     miniHeight_px = 50;      % 高度显示像素数
%     % 计算小坐标轴四个角点（像素坐标系）
%     halfW_vec = lineVec * miniWidth_px/2;
%     halfH_vec = perpVec * miniHeight_px/2;
% 
%     P_tr = [cx, cy] - halfW_vec + halfH_vec;
%     P_tl = [cx, cy] + halfW_vec + halfH_vec;
%     P_bl = [cx, cy] - halfW_vec - halfH_vec;
%     P_br = [cx, cy] + halfW_vec - halfH_vec;
% 
%     figPos = get(gcf,'Position');      % figure 尺寸
%     axPos  = get(axImage,'Position');  % axImage 在 figure 中的归一化位置
% 
%     % 创建水平放置的小坐标轴
% miniX_norm = axPos(1) + (cx - miniWidth_px/2)/cols * axPos(3);
% miniY_norm = axPos(2) + (cy - miniHeight_px/2)/rows * axPos(4);
% miniW_norm = miniWidth_px / cols * axPos(3);
% miniH_norm = miniHeight_px / rows * axPos(4);
% 
% hMiniAxes = axes('Position',[miniX_norm, miniY_norm, miniW_norm, miniH_norm],...
%                  'Color','none','Box','on');
% 
% % 使用 hgtransform 旋转曲线
% t = hgtransform('Parent', hMiniAxes);
% 
% % 在 hgtransform 下绘制曲线
% hLine = plot(distance_um, lineData, 'b', 'LineWidth', 1.2, 'Parent', t);
% 
% % 旋转矩阵
% R = makehgtform('zrotate', -theta); % 坐标轴内容旋转
% set(t,'Matrix',R);
% 
% % 设置背景透明、放到 axImage 上方
% set(hMiniAxes,'Color','none');
% uistack(hMiniAxes,'top');
% hold(axImage,'off');
% 
% % 坐标轴标题和刻度仍显示水平
% xlabel(hMiniAxes,'距离（μm）'); 
% ylabel(hMiniAxes,'高度（μm）'); 
% title(hMiniAxes,'直线高度曲线');

end


    % 多段折线
    function selectMultipleLinesCallback(~, ~)
        if isempty(data)
            errordlg('请先导入数据！', '操作错误');
            return;
        end
    
        cla(axLine);
        clearCustomDraw(axLine);
        clearCustomDraw(axImage, {'CircleROI', 'CustomDraw'});
    
        allLineData = [];
    
        % 循环选择折线
        axes(axImage);
        while true
            choice = questdlg('是否要选择一条新的折线？', ...
                              '选择折线', '是', '否', '否');
            if strcmp(choice, '否')
                break;
            end
    
            uiwait(msgbox('请在伪彩图上点击两次，选择折线的起点和终点。', '提示'));
            [x, y] = ginput(2);
            if isempty(x) || length(x) < 2, break; end
    
            x = round(x); y = round(y);
            x = max(1, min(size(data, 2), x));
            y = max(1, min(size(data, 1), y));
    
            [lineX, lineY] = bresenham(x(1), y(1), x(2), y(2));
            lineSegmentData = arrayfun(@(xi, yi) data(yi, xi), lineX, lineY);
            allLineData = [allLineData, lineSegmentData]; %#ok<AGROW>
    
            hold on;
            plot([x(1), x(2)], [y(1), y(2)], 'r-', 'LineWidth', 1, 'Tag', 'CustomDraw');
            hold off;
        end
    
        if isempty(allLineData), return; end
    
        % 横坐标（μm）
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        totalLength_um = length(allLineData) * mean(pixelSize);
        x_um = linspace(0, totalLength_um, length(allLineData));
    
        % 绘制曲线
        axes(axLine);
        plot(x_um, allLineData, 'LineWidth', 1.5, 'Color', UIStyle.PlotLineColor);
        setAxesStyle(axLine, '折线截取曲线数据', '累计距离（μm）', '高度（μm）', '', [], false, UIStyle);
        grid on;
    end

    %Region
    function regionSelectionCallback(~, ~)
        if isempty(data)
            errordlg('请先导入数据！', '操作错误');
            return;
        end

        clearCustomDraw(axImage, {'CircleROI', 'CustomDraw'});
        % 用户交互绘制任意形状区域
        roi = drawpolygon(axImage, 'Color', 'r', 'LineWidth', 1,'Tag', 'CustomDraw');

        % 获取选区的坐标
        pos = roi.Position;
        x = round(pos(:, 1));
        y = round(pos(:, 2));

        % 创建一个逻辑掩码，用于统计选区内的像素数量
        mask = poly2mask(x, y, size(data, 1), size(data, 2));

        % 计算选区内的像素数量
        pixelCount = sum(mask(:));

        % 计算文本显示位置（多边形中心）
        centerX = mean(x);
        centerY = mean(y);

        % 移除旧的文本标签
        delete(findall(axImage, 'Type', 'text'));

        % 在选区中心显示像素信息
        hold on;
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        realArea = pixelCount * pixelSize(1) * pixelSize(2);  % 单位：μm²
      
        text(centerX, centerY, sprintf('面积/μm²: %d', realArea), ...
            'Color', 'w', 'FontSize', 12, 'FontWeight', 'bold', ...
            'HorizontalAlignment', 'center', 'BackgroundColor', 'k','Tag', 'CustomDraw');
        hold off;
    end
    
    %圆
    function circleCallback(~, ~)
        if isempty(data)
            errordlg('请先导入伪彩图数据！', '操作错误');
            return;
        end
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        % 提示用户交互式绘制圆
        uiwait(msgbox('请在伪彩图上绘制一个圆（按住拖动）。', '提示'));
        axes(axImage);
        clearCustomDraw(axImage, {'CircleROI', 'CustomDraw'});
        % 交互式绘制圆（使用 drawcircle）
        h = drawcircle('Color', 'r', 'LineWidth', 1);
        h.Tag = 'CircleROI';  % ✅ 添加唯一标识符
        
        % 监听用户绘制完成
        addlistener(h, 'ROIMoved', @(src, event) processCircle(src, pixelSize, data, axImage, axLine,UIStyle));
    end
    % 消倾斜功能实现
    function removeTiltCallback(~, ~)
        if isempty(data)
            errordlg('请先加载伪彩图数据！', '操作错误');
            return;
        end
    
        clearCustomDraw(axImage, {'CircleROI', 'CustomDraw'});
        % 提示用户选择三个点
        uiwait(msgbox('请在伪彩图上依次选择三个认为是同一平面的点，然后关闭此对话框开始选择。', '提示'));
    
        axes(axImage);
        [x_selected, y_selected] = ginput(3); % 用户选择三个点
        x_selected = round(x_selected);
        y_selected = round(y_selected);
    
        % 确保选择点在数据范围内
        x_selected = max(1, min(size(data, 2), x_selected));
        y_selected = max(1, min(size(data, 1), y_selected));
    
        % 获取选中点的 Z 值
        z_selected = data(sub2ind(size(data), y_selected, x_selected));
        points = [x_selected, y_selected, z_selected];
    
        % 显示选中点
        hold on;
        scatter3(points(:, 1), points(:, 2), points(:, 3), 100, 'r', 'filled');
        hold off;
    
        % === 🚀 方法 1：缩放到合适量级 ===
        scaleFactor = max(abs(data(:)));
        if scaleFactor == 0
            scaleFactor = 1; % 避免除零
        end
        data_scaled = data / scaleFactor;
        z_selected_scaled = z_selected / scaleFactor;
    
        % === 计算法向量（基于缩放后的数据） ===
        p1 = [x_selected(1), y_selected(1), z_selected_scaled(1)];
        p2 = [x_selected(2), y_selected(2), z_selected_scaled(2)];
        p3 = [x_selected(3), y_selected(3), z_selected_scaled(3)];
        normal = cross(p2 - p1, p3 - p1); % 叉积计算法向量
        normal = normal / norm(normal);   % 归一化法向量
    
        % === 计算旋转矩阵 ===
        xy_plane_normal = [0, 0, 1];
        rotation_axis = cross(normal, xy_plane_normal);
        rotation_angle = acos(max(-1, min(1, dot(normal, xy_plane_normal)))); % 防止精度误差
    
        if norm(rotation_axis) > 0
            rotation_axis = rotation_axis / norm(rotation_axis);
            R = vrrotvec2mat([rotation_axis, rotation_angle]); % 生成旋转矩阵
        else
            R = eye(3); % 如果法向量已经对齐，不旋转
        end
    
        % === 应用旋转矩阵 ===
        [X, Y] = meshgrid(1:size(data_scaled, 2), 1:size(data_scaled, 1));
        original_points = [X(:), Y(:), data_scaled(:)];
        rotated_points = (R * original_points')';
    
        % === 重建数据，并缩放回原始量级 ===
        X_new = reshape(rotated_points(:, 1), size(X));
        Y_new = reshape(rotated_points(:, 2), size(Y));
        Z_new_scaled = reshape(rotated_points(:, 3), size(data_scaled));
        Z_new = Z_new_scaled * scaleFactor; % 还原回原始量级
    
        % === 更新显示 ===
        data = Z_new; % 更新伪彩图数据
    
        axes(axImage);
        imagesc(Z_new); % 更新伪彩图显示
        setAxesStyle(axImage, '伪彩图显示', '列', '行', '', jet, true, UIStyle);
        colorbar;
    
        axes(ax3D);
        surf(X_new, Y_new, Z_new, 'EdgeColor', 'none'); % 更新三维图显示
        setAxesStyle(ax3D, '三维图', 'X', 'Y', 'Z', parula, true, UIStyle);
    end

    %点-点
    function pointToPointCallback(~, ~)
        if isempty(lineData)
            errordlg('请先选择伪彩图中的直线！', '操作错误');
            return;
        end
    
        clearCustomDraw(axLine);
    
        % ==== 横坐标 μm ====
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);
        xData_um = (0:length(lineData)-1) * pixelStep_um;
    
        % ==== 用户点击 ====
        uiwait(msgbox('请在数据曲线中选择两个点（横纵均为 μm）', '提示'));
        axes(axLine);
        [xClick_um, ~] = ginput(2);
    
        % ==== 最近点索引 ====
        [~, idx1] = min(abs(xData_um - xClick_um(1)));
        [~, idx2] = min(abs(xData_um - xClick_um(2)));
    
        % ==== 获取对应坐标（μm） ====
        x1_um = xData_um(idx1);  
        y1_um = lineData(idx1);  
        x2_um = xData_um(idx2);  
        y2_um = lineData(idx2);
    
        % ==== 计算差值 & 距离 ====
        deltaX_um = x2_um - x1_um;
        deltaY_um = y2_um - y1_um;
        distance_um = sqrt(deltaX_um^2 + deltaY_um^2);
        angle_deg = atan2d(deltaY_um, deltaX_um);
    
        % ==== 绘制双箭头标注 ====
        hold(axLine, 'on');
        plotDoubleArrow(axLine, x1_um, y1_um, x2_um, y2_um, 'r', 1);
    
        % ==== 标注显示 ====
        text(mean([x1_um, x2_um]), mean([y1_um, y2_um]), ...
            sprintf('Δx: %.2f μm\nΔy: %.2f μm\n距离: %.2f μm\n角度: %.2f°', ...
            abs(deltaX_um), abs(deltaY_um), distance_um, angle_deg), ...
            'HorizontalAlignment', 'center', ...
            'Color', UIStyle.TextColor, 'FontSize', 12, 'Tag', 'CustomDraw');
    
        hold(axLine, 'off');
    
    end

    %线-线
    function lineToLineCallback(~, ~)
        if isempty(lineData)
            errordlg('请先选择伪彩图中的直线！', '操作错误');
            return;
        end
    
        % 清除旧绘图
        clearCustomDraw(axLine);
    
        % ==== 横坐标 μm ====
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);
        xData_um = (0:length(lineData)-1) * pixelStep_um;
    
        % ==== 用户选择点 ====
        uiwait(msgbox('请在曲线上选择四个点，按两组分组（拟合两条线）', '提示'));
        axes(axLine);
        [xClick_um, ~] = ginput(4);
    
        % ==== 找到最近索引 ====
        idx = zeros(1, 4);
        for i = 1:4
            [~, idx(i)] = min(abs(xData_um - xClick_um(i)));
        end
    
        % ==== 分组取出值 ====
        x1_um = xData_um(idx(1:2));
        y1_um = lineData(idx(1:2));  % 高度 μm
        x2_um = xData_um(idx(3:4));
        y2_um = lineData(idx(3:4));
    
        % ==== 拟合两条水平线（取平均 y 值）====
        line1Y_um = mean(y1_um);
        line2Y_um = mean(y2_um);
        distance_um = abs(line1Y_um - line2Y_um);  % 直接 μm
    
        % ==== 计算标准差（μm） ====
        stdLine1_um = std(y1_um);
        stdLine2_um = std(y2_um);
    
        hold(axLine, 'on');
    
        % ==== 绘制两条水平线（横坐标 μm） ====
        plot(x1_um, [line1Y_um, line1Y_um], 'g-', 'LineWidth', 1, 'Tag', 'CustomDraw');
        plot(x2_um, [line2Y_um, line2Y_um], 'b-', 'LineWidth', 1, 'Tag', 'CustomDraw');
    
        % ==== 标注标准差 ====
        text(mean(x1_um), line1Y_um, sprintf('Std: %.2f μm', stdLine1_um), ...
            'HorizontalAlignment', 'center', 'VerticalAlignment', 'bottom', ...
            'Color', 'g', 'FontSize', 10, 'Tag', 'CustomDraw');
        text(mean(x2_um), line2Y_um, sprintf('Std: %.2f μm', stdLine2_um), ...
            'HorizontalAlignment', 'center', 'VerticalAlignment', 'top', ...
            'Color', 'y', 'FontSize', 10, 'Tag', 'CustomDraw');
    
        % ==== 绘制距离箭头（横坐标中点，单位 μm） ====
        arrowX_um = mean([mean(x1_um), mean(x2_um)]);
        plotDoubleArrow(axLine, arrowX_um, line1Y_um, arrowX_um, line2Y_um, 'r', 1);
    
        % ==== 显示距离标签 ====
        text(arrowX_um, mean([line1Y_um, line2Y_um]), ...
            sprintf('距离: %.2f μm', distance_um), ...
            'HorizontalAlignment', 'center', ...
            'Color', UIStyle.TextColor, 'FontSize', 12, 'Tag', 'CustomDraw');
    
        hold(axLine, 'off');
    
    end

    %Max-Min
    function maxMinCallback(~, ~)
        if isempty(lineData)
            errordlg('请先选择数据曲线！', '操作错误');
            return;
        end
    
        % 清除旧绘图
        clearCustomDraw(axLine);
    
        % ==== 构造横坐标（单位 μm） ====
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);
        xData_um = (0:length(lineData)-1) * pixelStep_um;
    
        % ==== 提示选择两个点 ====
        uiwait(msgbox('请在数据曲线上选择两个点', '提示'));
        axes(axLine);
        [xClick_um, ~] = ginput(2);  % 用户点击两个横坐标点（μm）
    
        % ==== 将点击的 μm 坐标转换为索引 ====
        idx = zeros(1, 2);
        for i = 1:2
            [~, idx(i)] = min(abs(xData_um - xClick_um(i)));
        end
        idx = sort(idx);  % 保证左小右大
    
        % ==== 提取子区间数据 ====
        selectedY_um = lineData(idx(1):idx(2));   % 高度 μm
        selectedX_um = xData_um(idx(1):idx(2));
    
        % ==== 找最大值和最小值 ====
        [maxVal_um, maxIdx] = max(selectedY_um);
        [minVal_um, minIdx] = min(selectedY_um);
    
        % ==== 获取最大/最小值对应坐标 ====
        maxX_um = selectedX_um(maxIdx);
        minX_um = selectedX_um(minIdx);
    
        % ==== 计算垂直差值（μm） ====
        deltaY_um = maxVal_um - minVal_um;
    
        % ==== 绘图 ====
        hold(axLine, 'on');
        plot(axLine, selectedX_um, selectedY_um, 'g-', 'LineWidth', 1.5, ...
            'Tag', 'CustomDraw', 'Color', UIStyle.PlotLineColor);
        setAxesStyle(axLine, '曲线数据', '距离（μm）', '高度（μm）', '', [], false, UIStyle);
    
        % 标出最大最小值
        plot(axLine, maxX_um, maxVal_um, 'ro', 'MarkerFaceColor', 'r', 'Tag', 'CustomDraw');
        plot(axLine, minX_um, minVal_um, 'bo', 'MarkerFaceColor', 'b', 'Tag', 'CustomDraw');
    
        % 标注值（μm）
        text(maxX_um, maxVal_um, sprintf('最大值: %.2f μm', maxVal_um), ...
            'VerticalAlignment', 'bottom', 'HorizontalAlignment', 'right', ...
            'FontSize', 12, 'Color', 'r', 'Tag', 'CustomDraw');
        text(minX_um, minVal_um, sprintf('最小值: %.2f μm', minVal_um), ...
            'VerticalAlignment', 'top', 'HorizontalAlignment', 'left', ...
            'FontSize', 12, 'Color', 'b', 'Tag', 'CustomDraw');
    
        % 画箭头
        plotDoubleArrow(axLine, maxX_um, maxVal_um, minX_um, minVal_um, 'r', 1);
    
        % 显示差值（μm）
        midX = mean([maxX_um, minX_um]);
        midY = mean([maxVal_um, minVal_um]);
        text(midX, midY, sprintf('差值: %.2f μm', deltaY_um), ...
            'HorizontalAlignment', 'center', 'Color', UIStyle.TextColor, ...
            'FontSize', 12, 'Tag', 'CustomDraw');
    
        hold(axLine, 'off');
    
    end

    %Ra
    function raMeasurementCallback(~, ~)
        if isempty(lineData)
            errordlg('请先选择数据曲线！', '操作错误');
            return;
        end
    
        % 清除旧的标记和绘制（Tag 为 'CustomDraw'）
        clearCustomDraw(axLine);
    
        % ==== 构造横坐标（单位 μm） ====
        [FOV, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);  % μm/像素
        xData_um = (0:length(lineData)-1) * pixelStep_um;
    
        % ==== 提示用户选择起点和终点 ====
        uiwait(msgbox('请在数据曲线上选择两个点以计算 Ra 值。', '提示'));
        axes(axLine);
        [xClick_um, ~] = ginput(2);  % 用户点击点（横坐标 μm）
    
        % ==== 将点击的 μm 坐标转换为索引 ====
        idx = zeros(1, 2);
        for i = 1:2
            [~, idx(i)] = min(abs(xData_um - xClick_um(i)));
        end
        idx = sort(idx);  % 从小到大
    
        % ==== 提取选择的数据区间 ====
        selectedY_um = lineData(idx(1):idx(2));   % 高度 μm
        selectedX_um = xData_um(idx(1):idx(2));
    
        % ==== 计算平均值和 Ra ====
        yMean_um = mean(selectedY_um);
        raValue_um = mean(abs(selectedY_um - yMean_um));
    
        % ==== 绘图 ====
        hold(axLine, 'on');
        plot(axLine, selectedX_um, selectedY_um, 'g-', 'LineWidth', 1.5, ...
            'Tag', 'CustomDraw', 'Color', UIStyle.PlotLineColor);
    
        % 坐标轴标签：μm
        setAxesStyle(axLine, '曲线数据', '距离（μm）', '高度（μm）', '', [], false, UIStyle);
    
        % ==== 标注 Ra ====
        midX_um = mean(selectedX_um);
        text(midX_um, yMean_um, sprintf('Ra: %.2f μm', raValue_um), ...
            'HorizontalAlignment', 'center', 'VerticalAlignment', 'bottom', ...
            'Color', UIStyle.TextColor, 'FontSize', 12, 'Tag', 'CustomDraw');
    
        hold(axLine, 'off');
    
    end

    %表面Ra
    function surfaceRaCallback(~, ~)
        if isempty(data)
            errordlg('请先导入伪彩图数据！', '操作错误');
            return;
        end
        
        % 提示用户选择区域
        uiwait(msgbox('请在伪彩图上选择一个矩形区域以计算 Ra 值。', '提示'));
        axes(axImage);
        rect = getrect(axImage); % 用户选择矩形区域
        
        % 取矩形区域的起点和大小
        xStart = round(rect(1));
        yStart = round(rect(2));
        width  = round(rect(3));
        height = round(rect(4));
        
        % 确保范围在数据的有效区域内
        xStart = max(1, min(size(data, 2), xStart));
        yStart = max(1, min(size(data, 1), yStart));
        xEnd   = max(1, min(size(data, 2), xStart + width));
        yEnd   = max(1, min(size(data, 1), yStart + height));
        
        % 提取选定区域的数据（单位：μm）
        selectedRegion_um = data(yStart:yEnd, xStart:xEnd);
        
        % 计算区域内的平均值和 Ra 值（单位：μm）
        meanValue_um = mean(selectedRegion_um(:));
        raValue_um   = mean(abs(selectedRegion_um(:) - meanValue_um));
        
        % 在伪彩图上绘制选定区域
        hold on;
        rectangle('Position', [xStart, yStart, xEnd - xStart, yEnd - yStart], ...
                  'EdgeColor', 'r', 'LineWidth', 1.5, 'Tag', 'CustomDraw');
        
        % 在矩形中心标注 Ra 值
        centerX = xStart + (xEnd - xStart)/2;
        centerY = yStart + (yEnd - yStart)/2;
        text(centerX, centerY, sprintf('Ra: %.2f μm', raValue_um), ...
            'Color', 'r', 'FontSize', 12, 'FontWeight', 'bold', ...
            'HorizontalAlignment', 'center', 'BackgroundColor', 'w', ...
            'Tag', 'CustomDraw');
        hold off;
        
    end
    
    %交互表格
    function interlineCallback(~, ~)
        if isempty(lineData)
            errordlg('请先选择曲线数据！', '操作错误');
            return;
        end
    
        dataTable.Visible = 'on';
        clearCustomDraw(axLine);
        axes(axLine); hold on;
    
        % 横坐标 μm
        xData_um = (0:length(lineData)-1) * mean(pixelSize);
    
        % 初始横线高度
        y0 = mean(lineData);
        hLine = yline(y0, '--r', 'LineWidth', 1.5);
        % 右键删除
        hLine.Interruptible = 'off';
        hLine.PickableParts = 'all';
        hLine.HitTest = 'on';
        cm = uicontextmenu;
        hLine.UIContextMenu = cm;
        uimenu(cm, 'Label','删除横线','Callback', @(src,evt) delete(hLine));
            
        % 拖动开关
        draggable = true;
        set(hLine, 'ButtonDownFcn', @(src,evt) startDrag(src));
    
        % 初始化表格
        if exist('dataTable','var')
            dataTable.ColumnName = {'颜色', '距离(μm)'};
            dataTable.Data = {};
        end
    
        % ----------------------- 内部函数 -----------------------
        
        function startDrag(h)
            if ~draggable, return; end
            fig = ancestor(axLine,'figure');
            % 拖动时只移动横线，不做绘制和计算
            set(fig, 'WindowButtonMotionFcn', @(src,evt) dragLine(h));
            set(fig, 'WindowButtonUpFcn', @(src,evt) stopDrag(h));
        end
    
        function dragLine(h)
            cp = get(axLine, 'CurrentPoint');
            h.Value = cp(1,2); % 横线移动，但不更新分段或表格
        end
    
        function stopDrag(h)
            fig = ancestor(axLine,'figure');
            set(fig, 'WindowButtonMotionFcn', '');
            set(fig, 'WindowButtonUpFcn', '');
            % 用户松开鼠标后更新分段横线和表格
            updateLineSegments(h.Value);
        end
    
        function updateLineSegments(yVal)
        % 找交点索引
        crossIdx = find(diff(lineData >= yVal));
        crossX = xData_um(crossIdx+1);
        crossY = lineData(crossIdx+1);  % 曲线对应的y值
    
        % 横线分段
        segmentsX = [xData_um(1), crossX, xData_um(end)];
        nSeg = length(segmentsX)-1;
        colors = lines(nSeg);
    
        % 清除原横线分段和标记
        clearCustomDraw(axLine);
    
        % 绘制横线每个段及对应交点
        hold(axLine,'on');
        for i = 1:nSeg
            % 绘制横线段
            plot(axLine, [segmentsX(i), segmentsX(i+1)], [yVal, yVal], ...
                 'Color', colors(i,:), 'LineWidth', 2, 'Tag', 'CustomDraw');
            
            % 绘制左端交点标记（except 第一段的起点）
            if i > 1
                plot(axLine, segmentsX(i), yVal, 'x', 'MarkerSize', 3, ...
                     'MarkerFaceColor', colors(i,:), 'MarkerEdgeColor', 'k', 'Tag', 'CustomDraw');
            end
            % 绘制右端交点标记
            plot(axLine, segmentsX(i+1), yVal, 'x', 'MarkerSize', 3, ...
                 'MarkerFaceColor', colors(i,:), 'MarkerEdgeColor', 'k', 'Tag', 'CustomDraw');
        end
    
       % 更新表格
        distances = diff(segmentsX);
        if exist('dataTable','var')
            dataCell = cell(nSeg,2);
            for k = 1:nSeg
                rgb = colors(k,:);
                hexColor = sprintf('#%02X%02X%02X', round(rgb(1)*255), round(rgb(2)*255), round(rgb(3)*255));
                % 调整色块大小
                dataCell{k,1} = ['<html><body bgcolor="' hexColor '" style="width:60px;height:20px">&nbsp;</body></html>'];
                dataCell{k,2} = distances(k);
            end
            dataTable.Data = dataCell;
            dataTable.ColumnName = {'颜色','距离(μm)'};
            
            % 调整列宽
            dataTable.ColumnWidth = {70, 'auto'}; % 第一列固定70px, 第二列自适应
        end
    
        hold(axLine,'off');
        drawnow;
    end
    
    end

    %高斯滤波
    function applyGaussianFilter(~, ~)
    
        if isempty(lineData)
            errordlg('请先选择数据曲线！', '操作错误');
            return;
        end
    
        % 获取 σ（像素单位）
        answer = inputdlg({'请输入高斯滤波的标准差 σ（单位：像素）:'}, '高斯滤波参数设置', 1, {'2'});
        if isempty(answer), return; end
        sigma_px = str2double(answer{1});
        if isnan(sigma_px)
            errordlg('请输入有效数字'); return;
        end
    
        % 应用滤波
        filteredData = imgaussfilt(lineData, sigma_px);
        lineData = filteredData;
    
        % 横坐标 μm
        [~, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);
        xData_um = (0:length(filteredData)-1) * pixelStep_um;
    
        % 绘制结果
        cla(axLine);
        plot(axLine, xData_um, filteredData, 'LineWidth', 1.5, 'Color', UIStyle.PlotLineColor);
        setAxesStyle(axLine, '高斯滤波后曲线数据', '距离（μm）', '高度（μm）', '', [], false, UIStyle);
    end

    % 中值滤波
    function applyMedianFilter(~, ~)
    
        if isempty(lineData)
            errordlg('请先选择数据曲线！', '操作错误');
            return;
        end
    
        % 获取窗口大小（像素）
        answer = inputdlg({'请输入中值滤波窗口大小（单位：像素）:'}, '中值滤波参数设置', 1, {'5'});
        if isempty(answer), return; end
        windowSize = str2double(answer{1});
        if isnan(windowSize)
            errordlg('请输入有效数字'); return;
        end
    
        % 应用滤波
        filteredData = medfilt1(lineData, windowSize);
        lineData = filteredData;
    
        % 横坐标 μm
        [~, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);
        xData_um = (0:length(filteredData)-1) * pixelStep_um;
    
        % 绘制结果
        cla(axLine);
        plot(axLine, xData_um, filteredData, 'LineWidth', 1.5, 'Color', UIStyle.PlotLineColor);
        setAxesStyle(axLine, '中值滤波后曲线数据', '距离（μm）', '高度（μm）', '', [], false, UIStyle);
    end

    % 双边滤波
    function bilateralFilterCallback(~, ~)
    
        if isempty(lineData)
            errordlg('请先选择数据曲线！', '操作错误');
            return;
        end
    
        % 获取参数
        prompt = {'空间域标准差 σSpatial（像素）:', '强度域标准差 σIntensity:', '滤波窗口大小（像素）:'};
        answer = inputdlg(prompt, '双边滤波参数设置', 1, {'5', '10', '5'});
        if isempty(answer), return; end
    
        sigmaSpatial = str2double(answer{1});
        sigmaIntensity = str2double(answer{2});
        kernelSize = str2double(answer{3});
    
        if any(isnan([sigmaSpatial, sigmaIntensity, kernelSize]))
            errordlg('请输入有效数字'); return;
        end
    
        % 确保 kernelSize 为奇数
        if mod(kernelSize, 2) == 0
            kernelSize = kernelSize + 1;
        end
    
        % 应用滤波
        filteredData = bilateralFilter1D(lineData, kernelSize, sigmaSpatial, sigmaIntensity);
        lineData = filteredData;
    
        % 横坐标 μm
        [~, pixelSize] = getFOVandPixelSize(rows, cols);
        pixelStep_um = mean(pixelSize);
        xData_um = (0:length(filteredData)-1) * pixelStep_um;
    
        % 绘制结果
        cla(axLine);
        plot(axLine, xData_um, filteredData, 'LineWidth', 1.5, 'Color', UIStyle.PlotLineColor);
        setAxesStyle(axLine, '双边滤波后曲线数据', '距离（μm）', '高度（μm）', '', [], false, UIStyle);
    end
    %清除
    function clearPlotCallback(~, ~)
        clearCustomDraw(axLine);
    end

    end


    %以下为所用到的函数
    function [x, y] = bresenham(x1, y1, x2, y2)
        dx = abs(x2 - x1);
        dy = abs(y2 - y1);
        sx = sign(x2 - x1);
        sy = sign(y2 - y1);
        err = dx - dy;
    
        x = [];
        y = [];
        while true
            x = [x, x1];
            y = [y, y1];
            if x1 == x2 && y1 == y2
                break;
            end
            e2 = 2 * err;
            if e2 > -dy, err = err - dy; x1 = x1 + sx; end
            if e2 < dx, err = err + dx; y1 = y1 + sy; end
        end
    end

    function clearCustomDraw(ax, tagsToClear)
        % 如果没有提供标签，则默认清除 'CustomDraw'
        if nargin < 2 || isempty(tagsToClear)
            tagsToClear = {'CustomDraw'};
        elseif ischar(tagsToClear)
            tagsToClear = {tagsToClear};  % 单个字符串包装成 cell
        end
    
        % === 1. 删除轴中的绘图对象 ===
        children = get(ax, 'Children');
        for i = 1:length(children)
            if isprop(children(i), 'Tag')
                thisTag = get(children(i), 'Tag');
                if any(strcmp(thisTag, tagsToClear))
                    delete(children(i));
                end
            end
        end
    
        % === 2. 删除 ROI 对象（如 drawcircle） ===
        roiTypes = {'images.roi.Circle', 'images.roi.Rectangle', 'images.roi.Line'};
        for k = 1:numel(roiTypes)
            rois = findall(ax, 'Type', roiTypes{k});
            for i = 1:length(rois)
                if isprop(rois(i), 'Tag')
                    thisTag = get(rois(i), 'Tag');
                    if any(strcmp(thisTag, tagsToClear))
                        delete(rois(i));
                    end
                end
            end
        end
    
        % === 3. 删除 annotationPane 中的注释对象 ===
        fig = ancestor(ax, 'figure');
        annotationPanes = findall(fig, 'Type', 'annotationpane');
        for i = 1:length(annotationPanes)
            set(annotationPanes(i), 'HandleVisibility', 'on');
            if strcmp(get(annotationPanes(i), 'Tag'), 'scribeOverlay')
                annotationChildren = get(annotationPanes(i), 'Children');
                for j = 1:length(annotationChildren)
                    if isprop(annotationChildren(j), 'Tag')
                        thisTag = get(annotationChildren(j), 'Tag');
                        if any(strcmp(thisTag, tagsToClear))
                            delete(annotationChildren(j));
                        end
                    end
                end
            end
        end
    end


    function plotDoubleArrow(ax, x1, y1, x2, y2, color, lineWidth)
        % 使用 annotation 绘制双箭头
        annotation('doublearrow', ...
            [axesToNorm(ax, x1, 'x'), axesToNorm(ax, x2, 'x')], ...
            [axesToNorm(ax, y1, 'y'), axesToNorm(ax, y2, 'y')], ...
            'Color', color, 'LineWidth', lineWidth, 'Tag', 'CustomDraw');
    end

    function normCoord = axesToNorm(ax, value, axisType)
        % 将轴坐标转换为归一化坐标
        axPos = get(ax, 'Position'); % 获取轴的位置
        axLimits = get(ax, [upper(axisType), 'Lim']); % 获取轴范围
        if axisType == 'x'
            normCoord = axPos(1) + (value - axLimits(1)) / diff(axLimits) * axPos(3);
        else
            normCoord = axPos(2) + (value - axLimits(1)) / diff(axLimits) * axPos(4);
        end
    end

    function result = bilateralFilter1D(data, kernelSize, sigmaSpatial, sigmaIntensity)
        % 输入参数：
        % data:  输入的一维数据（数组）
        % kernelSize: 滤波窗口大小
        % sigmaSpatial: 空间域标准差
        % sigmaIntensity: 强度域标准差
        
        % 数据长度
        n = length(data);
        % 结果数组初始化
        result = zeros(size(data));
        
        % 滤波器窗口的半径
        halfKernel = floor(kernelSize / 2);
        
        % 遍历每个数据点
        for i = 1:n
            % 计算当前点的加权平均
            weightSum = 0;
            filteredValue = 0;
            
            % 遍历窗口中的每个点
            for j = max(1, i - halfKernel):min(n, i + halfKernel)
                % 计算空间权重
                spatialDistance = (i - j)^2;
                spatialWeight = exp(-spatialDistance / (2 * sigmaSpatial^2));
                
                % 计算强度权重
                intensityDistance = data(i) - data(j);
                intensityWeight = exp(-intensityDistance^2 / (2 * sigmaIntensity^2));
                
                % 组合空间权重和强度权重
                weight = spatialWeight * intensityWeight;
                
                % 累加加权值
                filteredValue = filteredValue + weight * data(j);
                weightSum = weightSum + weight;
            end
            
            % 归一化并存储结果
            result(i) = filteredValue / weightSum;
        end
    end

    function processCircle(h, pixelSize, data, axImage, axLine, UIStyle)
        % 获取圆参数
        centerX = h.Center(1);
        centerY = h.Center(2);
        radius = h.Radius;
        
        % 设定最小半径，避免圆太小无法显示
        if radius < 5
            radius = 5;
        end
        
        diameter = 2 * radius;
        
        % 确保坐标在数据范围内
        centerX = max(1, min(size(data, 2), round(centerX)));
        centerY = max(1, min(size(data, 1), round(centerY)));
        
        % 获取圆周上的像素点（增加分辨率）
        theta = linspace(0, 2 * pi, max(100, 10 * round(radius)));  
        xCircle = floor(centerX + radius * cos(theta));
        yCircle = floor(centerY + radius * sin(theta));
        
        % 确保坐标在范围内
        xCircle = max(1, min(size(data, 2), xCircle));
        yCircle = max(1, min(size(data, 1), yCircle));
        
        % 获取圆周上的数据
        circleData = arrayfun(@(xi, yi) data(yi, xi), xCircle, yCircle);
    
        % ==== ✅ 计算真实横坐标（单位 μm） ====
        if exist('pixelSize', 'var') && ~isempty(pixelSize)
            % 每段圆弧等长，整圈总长 = 2πr（像素）
            circleLength_px = 2 * pi * radius;
            circleLength_um = circleLength_px * mean(pixelSize);  % 圆周长度（μm）
            x_um = linspace(0, circleLength_um, length(circleData));  % 等距坐标
        else
            x_um = 1:length(circleData);  % fallback
        end
    
        % ==== ✅ 在图像上绘制直径 ====
        hold(axImage, 'on');
        clearCustomDraw(axImage);
        plot(axImage, [centerX - radius, centerX + radius], [centerY, centerY], ...
             'r--', 'LineWidth', 1, 'Tag', 'CustomDraw');
        
        % 显示直径（μm 或像素）
        if exist('pixelSize', 'var') && ~isempty(pixelSize)
            realDiameter_um = diameter * mean(pixelSize);
            str = sprintf('直径: %.2f μm', realDiameter_um);
        else
            str = sprintf('直径: %.1f 像素', diameter);
        end
        
        % 避免文字挡住圆
        text(axImage, centerX, centerY - 50, str, ...
             'HorizontalAlignment', 'center', ...
             'Color', 'r', 'FontSize', 12, ...
             'FontWeight', 'bold', ...
             'BackgroundColor', 'k', ...
             'Margin', 2, ...
             'Tag', 'CustomDraw');
        hold(axImage, 'off');
    
        % ==== ✅ 绘制圆周曲线 ====
        axes(axLine);
        cla(axLine);
        plot(axLine, x_um, circleData, 'LineWidth', 1.5, ...
             'Tag', 'CustomDraw', 'Color', UIStyle.PlotLineColor);
    
        % 坐标轴单位统一成 μm
        setAxesStyle(axLine, '圆周曲线数据', '圆周距离（μm）', '高度（μm）', '', [], false, UIStyle);
        grid(axLine, 'on');
    end


    function [FOV, pixelSize] = getFOVandPixelSize(rows, cols)
        hFOV = findobj(gcf, 'Tag', 'FOV_Input');
        fovStr = get(hFOV, 'String');
    
        fovStr = regexprep(fovStr, '[xX＊×]', 'x');  % 替换乘号
        parts = strsplit(fovStr, 'x');
        
        if numel(parts) ~= 2
            errordlg('FOV 格式错误，应为 140x140', '格式错误');
            FOV = [140, 140];
            pixelSize = [1, 1];
            return;
        end
    
        FOV = str2double(parts);
        if any(isnan(FOV)) || any(FOV <= 0)
            errordlg('FOV 数值无效，应为正数', '格式错误');
            FOV = [140, 140];
            pixelSize = [1, 1];
            return;
        end
    
        pixelSize = [FOV(1) / cols, FOV(2) / rows];
    end

    function createParamField(parentPanel, labelStr, tagStr, yPos, FontName, editWidth, isEditable)
    % createParamField 在 panel 中创建一个带 label 的参数输入框
    %
    % 参数：
    %   parentPanel : 父级 panel 句柄
    %   labelStr    : 标签文字
    %   tagStr      : 输入框 Tag（方便后续查找）
    %   yPos        : Y 轴位置 (0~1，normalized)
    %   FontName    : 字体名称（例如 'Microsoft YaHei'）
    %   editWidth   : 输入框宽度（normalized，默认 0.3）
    %   isEditable  : 是否可编辑 (true/false，默认 false)

    % --- 默认参数 ---
    if nargin < 6 || isempty(editWidth)
        editWidth = 0.3;
    end
    if nargin < 7 || isempty(isEditable)
        isEditable = false;
    end

    % --- 样式设置 ---
    labelWidth = 1 - editWidth - 0.07;
    bgColor    = [0.1 0.15 0.25];  % 深色背景
    fontColor  = [1 1 1];          % 白色字体

    % --- 标签 ---
    uicontrol('Parent', parentPanel, 'Style','text', 'String', labelStr, ...
              'Units','normalized', 'Position',[0.03, yPos, labelWidth, 0.08], ...
              'HorizontalAlignment', 'left', 'FontSize', 9, 'FontName', FontName, ...
              'BackgroundColor', bgColor, 'ForegroundColor', fontColor);

    % --- 输入框 ---
    uicontrol('Parent', parentPanel, 'Style','edit', 'Tag', tagStr, ...
              'Units','normalized', 'Position',[1 - editWidth - 0.03, yPos, editWidth, 0.08], ...
              'Enable', ternary(isEditable, 'on', 'inactive'), ...
              'FontSize', 9, 'FontName', FontName, ...
              'BackgroundColor', [0.25 0.25 0.3], ...
              'ForegroundColor', fontColor);
end



    function s = logicalStr(val)
        if islogical(val) || isnumeric(val)
            s = ternary(val, '是', '否');
        else
            s = val;
        end
    end

    function out = ternary(cond, valTrue, valFalse)
        if cond
            out = valTrue;
        else
            out = valFalse;
        end
    end

    function setAxesStyle(ax, titleStr, xLabelStr, yLabelStr, zLabelStr, cmap, showColorbar, UIStyle, FontName)
    if nargin < 6 || isempty(cmap)
        cmap = parula;
    end
    if nargin < 7
        showColorbar = true; % 默认开启 colorbar
    end
    if nargin < 5
        zLabelStr = '';
    end
    if nargin < 9 || isempty(FontName)
        FontName = 'Microsoft YaHei'; % 默认字体
    end

    axes(ax);
    colormap(ax, cmap);

    if showColorbar
        colorbar('peer', ax, 'Color', UIStyle.AxAxisColor);
    end

    % 设置标题与标签
    title(ax, titleStr, 'Color', UIStyle.AxAxisColor, 'FontWeight', 'bold', 'FontName', FontName);
    xlabel(ax, xLabelStr, 'Color', UIStyle.AxAxisColor, 'FontName', FontName);
    ylabel(ax, yLabelStr, 'Color', UIStyle.AxAxisColor, 'FontName', FontName);
    if ~isempty(zLabelStr)
        zlabel(ax, zLabelStr, 'Color', UIStyle.AxAxisColor, 'FontName', FontName);
    end

    set(ax, ...
        'Color', UIStyle.AxBgColor, ...
        'XColor', UIStyle.AxAxisColor, ...
        'YColor', UIStyle.AxAxisColor, ...
        'ZColor', UIStyle.AxAxisColor, ...
        'GridColor', UIStyle.GridColor, ...
        'GridAlpha', 0.4, ...
        'FontSize', 10, 'FontName', FontName, ...
        'FontWeight', 'bold', ...
        'Box', 'on');
end

    function [data,rows,cols,FOV,pixelSize] = initializeWithData(zMaxArray, axImage, ax3D, UIStyle, FontName)
    if isempty(zMaxArray), return; end

    data = zMaxArray;
    [rows, cols] = size(data);  % 图像尺寸
    [FOV, pixelSize] = getFOVandPixelSize(rows, cols);

    % ==== 3D 显示 ====
    axes(ax3D);
    [X, Y] = meshgrid(1:cols, 1:rows);
    surf(X, Y, data, 'EdgeColor', 'none');
    setAxesStyle(ax3D, '三维图', 'X', 'Y', 'Z', parula, true, UIStyle, FontName);

    % ==== 伪彩图显示 ====
    axes(axImage);
    imagesc(data);
    setAxesStyle(axImage, '伪彩图显示', '列', '行', '', jet, true, UIStyle, FontName);
end

    function toggleAxisUnits(ax)
        % 获取 pixelSize（在 importExcelCallback 里存的）
        pixelSize = getappdata(gcf, 'pixelSize');
        if isempty(pixelSize)
            warndlg('请先导入数据，未找到 pixelSize！');
            return;
        end
    
        % 判断当前坐标单位（看 xlabel 的内容）
        currentLabel = get(get(ax, 'XLabel'), 'String');
    
        if contains(currentLabel, '像素')  % 当前是像素单位 → 切换到 μm
            xt = get(ax, 'XTick');
            yt = get(ax, 'YTick');
            xt_um = xt * mean(pixelSize);
            yt_um = yt * mean(pixelSize);
    
            set(ax, 'XTickLabel', arrayfun(@(x) sprintf('%.1f', x), xt_um, 'UniformOutput', false));
            set(ax, 'YTickLabel', arrayfun(@(y) sprintf('%.1f', y), yt_um, 'UniformOutput', false));
    
            xlabel(ax, 'X (μm)');
            ylabel(ax, 'Y (μm)');
    
        else  % 当前是 μm → 切换回像素
            set(ax, 'XTickLabelMode', 'auto');
            set(ax, 'YTickLabelMode', 'auto');
            xlabel(ax, 'X (像素)');
            ylabel(ax, 'Y (像素)');
        end
    end

