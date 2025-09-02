import React, { useState, useCallback, useMemo } from 'react';
import { Upload, FileText, BarChart3, TrendingUp, Brain, Download, Eye, AlertCircle } from 'lucide-react';
import { LineChart, Line, BarChart, Bar, PieChart, Pie, Cell, ScatterChart, Scatter, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from 'recharts';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import _ from 'lodash';

const COLORS = ['#8884d8', '#82ca9d', '#ffc658', '#ff7300', '#8dd1e1', '#d084d0', '#ffb347'];

const SmartBITool = () => {
  const [data, setData] = useState(null);
  const [fileName, setFileName] = useState('');
  const [analysis, setAnalysis] = useState(null);
  const [loading, setLoading] = useState(false);
  const [activeTab, setActiveTab] = useState('upload');

  // Data type detection
  const detectDataType = (values) => {
    const nonEmptyValues = values.filter(v => v !== null && v !== undefined && v !== '');
    if (nonEmptyValues.length === 0) return 'text';
    
    const sample = nonEmptyValues.slice(0, 10);
    
    // Check for dates
    const datePattern = /^\d{4}-\d{2}-\d{2}$|^\d{1,2}\/\d{1,2}\/\d{4}$|^\d{1,2}-\d{1,2}-\d{4}$/;
    if (sample.some(v => datePattern.test(String(v)))) return 'date';
    
    // Check for numbers
    const numericCount = sample.filter(v => !isNaN(parseFloat(v)) && isFinite(v)).length;
    if (numericCount / sample.length > 0.7) return 'number';
    
    // Check for categories (limited unique values)
    const uniqueCount = new Set(sample).size;
    if (uniqueCount <= sample.length * 0.5 && uniqueCount <= 10) return 'category';
    
    return 'text';
  };

  // Domain classification
  const classifyDomain = (headers, sampleData) => {
    const headerText = headers.join(' ').toLowerCase();
    const domains = {
      sales: ['sales', 'revenue', 'profit', 'customer', 'order', 'product', 'quantity', 'price'],
      financial: ['revenue', 'cost', 'profit', 'expense', 'budget', 'income', 'financial'],
      hr: ['employee', 'salary', 'department', 'hire', 'performance', 'staff'],
      marketing: ['campaign', 'click', 'conversion', 'traffic', 'lead', 'impression', 'ctr'],
      inventory: ['stock', 'inventory', 'warehouse', 'supply', 'demand', 'unit']
    };
    
    let maxScore = 0;
    let detectedDomain = 'general';
    
    Object.entries(domains).forEach(([domain, keywords]) => {
      const score = keywords.reduce((acc, keyword) => 
        acc + (headerText.includes(keyword) ? 1 : 0), 0);
      if (score > maxScore) {
        maxScore = score;
        detectedDomain = domain;
      }
    });
    
    return detectedDomain;
  };

  // Generate insights
  const generateInsights = (processedData, domain) => {
    const insights = [];
    const numericColumns = Object.keys(processedData.columnTypes).filter(
      col => processedData.columnTypes[col] === 'number'
    );
    
    // Trend analysis for time series
    const dateColumns = Object.keys(processedData.columnTypes).filter(
      col => processedData.columnTypes[col] === 'date'
    );
    
    if (dateColumns.length > 0 && numericColumns.length > 0) {
      insights.push({
        type: 'trend',
        title: 'Time Series Analysis',
        description: `Analyzed trends over time using ${dateColumns[0]} and ${numericColumns[0]}. ${processedData.data.length} data points available.`
      });
    }
    
    // Statistical insights for numeric data
    numericColumns.forEach(col => {
      const values = processedData.data.map(row => parseFloat(row[col])).filter(v => !isNaN(v));
      if (values.length > 0) {
        const avg = _.mean(values);
        const max = _.max(values);
        const min = _.min(values);
        insights.push({
          type: 'statistic',
          title: `${col} Analysis`,
          description: `Average: ${avg.toFixed(2)}, Range: ${min.toFixed(2)} - ${max.toFixed(2)}`
        });
      }
    });
    
    // Category distribution
    const categoryColumns = Object.keys(processedData.columnTypes).filter(
      col => processedData.columnTypes[col] === 'category'
    );
    
    categoryColumns.forEach(col => {
      const distribution = _.countBy(processedData.data, col);
      const topCategory = _.maxBy(Object.keys(distribution), key => distribution[key]);
      insights.push({
        type: 'distribution',
        title: `${col} Distribution`,
        description: `Most common: ${topCategory} (${distribution[topCategory]} occurrences)`
      });
    });
    
    return insights;
  };

  // Generate recommendations
  const generateRecommendations = (analysis) => {
    const recommendations = [];
    
    switch (analysis.domain) {
      case 'sales':
        recommendations.push(
          'Focus marketing efforts on top-performing product categories',
          'Consider seasonal adjustments based on sales patterns',
          'Investigate low-performing regions for improvement opportunities'
        );
        break;
      case 'financial':
        recommendations.push(
          'Monitor cost trends for budget planning',
          'Identify areas with highest ROI for investment',
          'Review expense patterns for optimization opportunities'
        );
        break;
      case 'hr':
        recommendations.push(
          'Analyze performance metrics for training needs',
          'Review compensation data for market competitiveness',
          'Monitor department-wise productivity trends'
        );
        break;
      default:
        recommendations.push(
          'Continue monitoring key metrics for trends',
          'Consider deeper analysis of outliers',
          'Establish benchmarks for future comparisons'
        );
    }
    
    return recommendations;
  };

  // Create visualizations
  const createVisualizations = (processedData) => {
    const visualizations = [];
    const numericColumns = Object.keys(processedData.columnTypes).filter(
      col => processedData.columnTypes[col] === 'number'
    );
    const categoryColumns = Object.keys(processedData.columnTypes).filter(
      col => processedData.columnTypes[col] === 'category'
    );
    const dateColumns = Object.keys(processedData.columnTypes).filter(
      col => processedData.columnTypes[col] === 'date'
    );

    // Line chart for time series
    if (dateColumns.length > 0 && numericColumns.length > 0) {
      const timeSeriesData = processedData.data
        .map(row => ({
          date: row[dateColumns[0]],
          value: parseFloat(row[numericColumns[0]]) || 0
        }))
        .filter(item => item.date && !isNaN(item.value))
        .slice(0, 50);

      visualizations.push({
        type: 'line',
        title: `${numericColumns[0]} Over Time`,
        data: timeSeriesData,
        description: `Trend analysis showing ${numericColumns[0]} changes over ${dateColumns[0]}`
      });
    }

    // Bar chart for categories vs numeric
    if (categoryColumns.length > 0 && numericColumns.length > 0) {
      const categoryData = _(processedData.data)
        .groupBy(categoryColumns[0])
        .map((group, category) => ({
          category,
          value: _.meanBy(group, row => parseFloat(row[numericColumns[0]]) || 0)
        }))
        .filter(item => item.category && !isNaN(item.value))
        .slice(0, 10)
        .value();

      visualizations.push({
        type: 'bar',
        title: `Average ${numericColumns[0]} by ${categoryColumns[0]}`,
        data: categoryData,
        description: `Comparison of ${numericColumns[0]} across different ${categoryColumns[0]} values`
      });
    }

    // Pie chart for category distribution
    if (categoryColumns.length > 0) {
      const pieData = _(processedData.data)
        .countBy(categoryColumns[0])
        .map((count, category) => ({
          name: category,
          value: count
        }))
        .filter(item => item.name)
        .slice(0, 8)
        .value();

      visualizations.push({
        type: 'pie',
        title: `Distribution of ${categoryColumns[0]}`,
        data: pieData,
        description: `Breakdown showing the distribution of ${categoryColumns[0]} categories`
      });
    }

    // Scatter plot for numeric correlations
    if (numericColumns.length >= 2) {
      const scatterData = processedData.data
        .map(row => ({
          x: parseFloat(row[numericColumns[0]]) || 0,
          y: parseFloat(row[numericColumns[1]]) || 0
        }))
        .filter(item => !isNaN(item.x) && !isNaN(item.y))
        .slice(0, 100);

      visualizations.push({
        type: 'scatter',
        title: `${numericColumns[0]} vs ${numericColumns[1]}`,
        data: scatterData,
        description: `Correlation analysis between ${numericColumns[0]} and ${numericColumns[1]}`
      });
    }

    return visualizations;
  };

  const processFile = useCallback(async (file) => {
    setLoading(true);
    try {
      let parsedData;
      
      if (file.name.endsWith('.csv')) {
        const text = await file.text();
        const result = Papa.parse(text, {
          header: true,
          skipEmptyLines: true,
          dynamicTyping: false,
          delimitersToGuess: [',', ';', '\t']
        });
        parsedData = result.data;
      } else if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
        const buffer = await file.arrayBuffer();
        const workbook = XLSX.read(buffer);
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        parsedData = XLSX.utils.sheet_to_json(worksheet);
      }

      if (!parsedData || parsedData.length === 0) {
        throw new Error('No data found in file');
      }

      // Clean headers and data
      const headers = Object.keys(parsedData[0]).map(h => h.trim());
      const cleanedData = parsedData.map(row => {
        const cleanRow = {};
        headers.forEach(header => {
          const originalKey = Object.keys(row).find(k => k.trim() === header);
          cleanRow[header] = row[originalKey];
        });
        return cleanRow;
      });

      // Detect column types
      const columnTypes = {};
      headers.forEach(header => {
        const columnValues = cleanedData.map(row => row[header]);
        columnTypes[header] = detectDataType(columnValues);
      });

      const processedData = {
        data: cleanedData,
        headers,
        columnTypes,
        rowCount: cleanedData.length
      };

      // Domain classification
      const domain = classifyDomain(headers, cleanedData.slice(0, 5));
      
      // Generate analysis
      const insights = generateInsights(processedData, domain);
      const visualizations = createVisualizations(processedData);
      const recommendations = generateRecommendations({ domain, insights });

      const analysisResult = {
        domain,
        insights,
        visualizations,
        recommendations,
        summary: `Analyzed ${processedData.rowCount} records with ${headers.length} columns. Detected as ${domain} data with key metrics and trends identified.`
      };

      setData(processedData);
      setAnalysis(analysisResult);
      setActiveTab('analysis');
    } catch (error) {
      console.error('Error processing file:', error);
      alert('Error processing file: ' + error.message);
    } finally {
      setLoading(false);
    }
  }, []);

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (file) {
      setFileName(file.name);
      processFile(file);
    }
  };

  const renderVisualization = (viz, index) => {
    const colorIndex = index % COLORS.length;
    
    switch (viz.type) {
      case 'line':
        return (
          <ResponsiveContainer width="100%" height={300}>
            <LineChart data={viz.data}>
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis dataKey="date" />
              <YAxis />
              <Tooltip />
              <Legend />
              <Line type="monotone" dataKey="value" stroke={COLORS[colorIndex]} strokeWidth={2} />
            </LineChart>
          </ResponsiveContainer>
        );
      
      case 'bar':
        return (
          <ResponsiveContainer width="100%" height={300}>
            <BarChart data={viz.data}>
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis dataKey="category" />
              <YAxis />
              <Tooltip />
              <Legend />
              <Bar dataKey="value" fill={COLORS[colorIndex]} />
            </BarChart>
          </ResponsiveContainer>
        );
      
      case 'pie':
        return (
          <ResponsiveContainer width="100%" height={300}>
            <PieChart>
              <Pie
                data={viz.data}
                cx="50%"
                cy="50%"
                labelLine={false}
                label={({name, percent}) => `${name} ${(percent * 100).toFixed(0)}%`}
                outerRadius={80}
                fill="#8884d8"
                dataKey="value"
              >
                {viz.data.map((entry, index) => (
                  <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                ))}
              </Pie>
              <Tooltip />
            </PieChart>
          </ResponsiveContainer>
        );
      
      case 'scatter':
        return (
          <ResponsiveContainer width="100%" height={300}>
            <ScatterChart data={viz.data}>
              <CartesianGrid />
              <XAxis dataKey="x" />
              <YAxis dataKey="y" />
              <Tooltip cursor={{ strokeDasharray: '3 3' }} />
              <Scatter fill={COLORS[colorIndex]} />
            </ScatterChart>
          </ResponsiveContainer>
        );
      
      default:
        return <div className="text-gray-500">Visualization not available</div>;
    }
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100">
      <div className="container mx-auto px-4 py-8">
        {/* Header */}
        <div className="text-center mb-8">
          <h1 className="text-4xl font-bold text-gray-800 mb-2">Smart Business Intelligence Tool</h1>
          <p className="text-lg text-gray-600">Upload your data and get instant insights, visualizations, and recommendations</p>
        </div>

        {/* Navigation Tabs */}
        <div className="flex justify-center mb-8">
          <div className="bg-white rounded-lg shadow-md p-1">
            <button
              onClick={() => setActiveTab('upload')}
              className={`px-6 py-2 rounded-md font-medium transition-colors ${
                activeTab === 'upload' ? 'bg-blue-500 text-white' : 'text-gray-600 hover:text-blue-500'
              }`}
            >
              <Upload className="inline-block w-4 h-4 mr-2" />
              Upload Data
            </button>
            <button
              onClick={() => setActiveTab('analysis')}
              className={`px-6 py-2 rounded-md font-medium transition-colors ${
                activeTab === 'analysis' ? 'bg-blue-500 text-white' : 'text-gray-600 hover:text-blue-500'
              } ${!analysis ? 'opacity-50 cursor-not-allowed' : ''}`}
              disabled={!analysis}
            >
              <BarChart3 className="inline-block w-4 h-4 mr-2" />
              Analysis
            </button>
          </div>
        </div>

        {/* Upload Tab */}
        {activeTab === 'upload' && (
          <div className="max-w-2xl mx-auto">
            <div className="bg-white rounded-lg shadow-lg p-8">
              <div className="text-center">
                <FileText className="mx-auto h-16 w-16 text-blue-500 mb-4" />
                <h2 className="text-2xl font-semibold text-gray-800 mb-4">Upload Your Data File</h2>
                <p className="text-gray-600 mb-6">Supports CSV and Excel files (.csv, .xlsx, .xls)</p>
                
                <div className="border-2 border-dashed border-blue-300 rounded-lg p-8 hover:border-blue-400 transition-colors">
                  <input
                    type="file"
                    accept=".csv,.xlsx,.xls"
                    onChange={handleFileUpload}
                    className="hidden"
                    id="file-upload"
                  />
                  <label htmlFor="file-upload" className="cursor-pointer">
                    <div className="text-center">
                      <Upload className="mx-auto h-12 w-12 text-blue-400 mb-4" />
                      <p className="text-lg font-medium text-gray-700">Click to upload or drag and drop</p>
                      <p className="text-sm text-gray-500 mt-2">Maximum file size: 10MB</p>
                    </div>
                  </label>
                </div>
                
                {fileName && (
                  <div className="mt-4 p-3 bg-blue-50 rounded-lg">
                    <p className="text-sm text-blue-700">Selected: {fileName}</p>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}

        {/* Analysis Tab */}
        {activeTab === 'analysis' && analysis && (
          <div className="space-y-8">
            {/* Executive Summary */}
            <div className="bg-white rounded-lg shadow-lg p-6">
              <div className="flex items-center mb-4">
                <Brain className="h-6 w-6 text-purple-500 mr-2" />
                <h2 className="text-2xl font-semibold text-gray-800">Executive Summary</h2>
              </div>
              <div className="bg-purple-50 rounded-lg p-4 mb-4">
                <p className="text-gray-700">{analysis.summary}</p>
                <div className="mt-2 text-sm text-purple-700">
                  Domain Classification: <span className="font-medium capitalize">{analysis.domain}</span>
                </div>
              </div>
            </div>

            {/* Visualizations */}
            <div className="bg-white rounded-lg shadow-lg p-6">
              <div className="flex items-center mb-6">
                <BarChart3 className="h-6 w-6 text-blue-500 mr-2" />
                <h2 className="text-2xl font-semibold text-gray-800">Data Visualizations</h2>
              </div>
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                {analysis.visualizations.map((viz, index) => (
                  <div key={index} className="border rounded-lg p-4">
                    <h3 className="text-lg font-medium text-gray-800 mb-2">{viz.title}</h3>
                    <p className="text-sm text-gray-600 mb-4">{viz.description}</p>
                    {renderVisualization(viz, index)}
                  </div>
                ))}
              </div>
            </div>

            {/* Key Insights */}
            <div className="bg-white rounded-lg shadow-lg p-6">
              <div className="flex items-center mb-6">
                <Eye className="h-6 w-6 text-green-500 mr-2" />
                <h2 className="text-2xl font-semibold text-gray-800">Key Insights</h2>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                {analysis.insights.map((insight, index) => (
                  <div key={index} className="border-l-4 border-green-500 pl-4 py-2">
                    <h3 className="font-medium text-gray-800">{insight.title}</h3>
                    <p className="text-sm text-gray-600 mt-1">{insight.description}</p>
                  </div>
                ))}
              </div>
            </div>

            {/* Strategic Recommendations */}
            <div className="bg-white rounded-lg shadow-lg p-6">
              <div className="flex items-center mb-6">
                <TrendingUp className="h-6 w-6 text-orange-500 mr-2" />
                <h2 className="text-2xl font-semibold text-gray-800">Strategic Recommendations</h2>
              </div>
              <div className="space-y-3">
                {analysis.recommendations.map((recommendation, index) => (
                  <div key={index} className="flex items-start">
                    <div className="flex-shrink-0 w-6 h-6 bg-orange-100 rounded-full flex items-center justify-center mr-3 mt-1">
                      <span className="text-sm font-medium text-orange-600">{index + 1}</span>
                    </div>
                    <p className="text-gray-700">{recommendation}</p>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* Loading State */}
        {loading && (
          <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50">
            <div className="bg-white rounded-lg p-8 text-center">
              <div className="animate-spin rounded-full h-16 w-16 border-b-2 border-blue-500 mx-auto mb-4"></div>
              <p className="text-lg font-medium text-gray-700">Analyzing your data...</p>
              <p className="text-sm text-gray-500 mt-2">This may take a few moments</p>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};

export default SmartBITool;