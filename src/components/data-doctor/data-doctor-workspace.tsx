"use client";

import { useState, useEffect, useCallback } from "react";
import * as React from 'react';
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { DataTable } from "./data-table";
import { IssuePanel } from "./issue-panel";
import { RulesEditor } from "./rules-editor";
import { parseCsv, exportToCsv } from "@/lib/data-doctor/utils";
import type { ColumnConfig, DataRow, DataType, Issue, Rule } from "@/lib/data-doctor/types";
import { validateData, cleanData } from "@/lib/data-doctor/engine";
import { FileUp, FileDown, Sparkles, UploadCloud } from "lucide-react";

const MAX_FILE_SIZE_MB = 10;
const MAX_FILE_SIZE_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024;

export function DataDoctorWorkspace() {
  const [data, setData] = useState<DataRow[]>([]);
  const [columns, setColumns] = useState<ColumnConfig[]>([]);
  const [issues, setIssues] = useState<Issue[]>([]);
  const [isCleaning, setIsCleaning] = useState(false);
  const [editingColumn, setEditingColumn] = useState<ColumnConfig | null>(null);

  const hasData = data.length > 0;

  const runValidation = useCallback((currentData: DataRow[], currentColumns: ColumnConfig[]) => {
    if (currentData.length > 0 && currentColumns.length > 0) {
      const detectedIssues = validateData(currentData, currentColumns);
      setIssues(detectedIssues);
    } else {
      setIssues([]);
    }
  }, []);

  useEffect(() => {
    runValidation(data, columns);
  }, [data, columns, runValidation]);

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    if (file.size > MAX_FILE_SIZE_BYTES) {
        alert(`File is too large. Max size is ${MAX_FILE_SIZE_MB}MB.`);
        return;
    }

    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target?.result as string;
      const { header, data: parsedData } = parseCsv(text);

      setData(parsedData);
      const initialColumns: ColumnConfig[] = header.map((colName, index) => ({
        id: `${colName}_${index}`,
        name: colName,
        dataType: 'string',
        rules: [],
      }));
      setColumns(initialColumns);
    };
    reader.readAsText(file);
    event.target.value = '';
  };

  const handleDataTypeChange = (columnId: string, dataType: DataType) => {
    setColumns(prev => prev.map(c => c.id === columnId ? { ...c, dataType } : c));
  };

  const handleSaveRules = (columnId: string, newRules: Rule[]) => {
    setColumns(prev => prev.map(c => c.id === columnId ? { ...c, rules: newRules } : c));
    setEditingColumn(null);
  };

  const handleCleanData = () => {
    setIsCleaning(true);
    const cleanedData = cleanData(data, columns);
    setData(cleanedData);
    // Re-validation will happen in the useEffect
    setTimeout(() => setIsCleaning(false), 500);
  };
  
  const handleExport = () => {
    exportToCsv(data, columns.map(c => c.name));
  };

  const uploadInputRef = React.useRef<HTMLInputElement>(null);

  return (
    <div className="space-y-6">
      {!hasData && (
        <Card className="text-center">
            <CardHeader>
                <div className="mx-auto bg-accent rounded-full p-4 w-fit">
                    <UploadCloud className="h-12 w-12 text-primary" />
                </div>
                <CardTitle className="mt-4">Upload Your Dataset</CardTitle>
                <CardDescription>Upload a CSV file to start cleaning and validating your data.</CardDescription>
            </CardHeader>
            <CardContent>
                <Button size="lg" onClick={() => uploadInputRef.current?.click()}>
                    <FileUp className="mr-2 h-5 w-5" />
                    Upload CSV
                </Button>
                <input
                    ref={uploadInputRef}
                    type="file"
                    accept=".csv"
                    onChange={handleFileUpload}
                    className="hidden"
                />
                 <p className="text-xs text-muted-foreground mt-4">Max file size: {MAX_FILE_SIZE_MB}MB. XLSX support coming soon.</p>
            </CardContent>
        </Card>
      )}

      {hasData && (
        <>
            <div className="flex flex-wrap gap-4 justify-between items-center">
                <h1 className="text-2xl font-bold text-foreground">Data Workspace</h1>
                <div className="flex gap-2">
                    <Button onClick={handleCleanData} disabled={isCleaning}>
                        <Sparkles className="mr-2 h-4 w-4" />
                        {isCleaning ? 'Cleaning...' : 'Clean Data'}
                    </Button>
                    <Button onClick={handleExport} variant="outline">
                        <FileDown className="mr-2 h-4 w-4" />
                        Export CSV
                    </Button>
                </div>
            </div>

            <Card>
                <CardHeader>
                    <CardTitle>Data Preview</CardTitle>
                    <CardDescription>Your dataset is shown below. You can change column types and define cleaning rules.</CardDescription>
                </CardHeader>
                <CardContent>
                    <DataTable
                        data={data}
                        columns={columns}
                        issues={issues}
                        onDataTypeChange={handleDataTypeChange}
                        onEditRules={setEditingColumn}
                    />
                </CardContent>
            </Card>

            <IssuePanel issues={issues} columns={columns} />
        </>
      )}
      
      {editingColumn && (
        <RulesEditor
          column={editingColumn}
          isOpen={!!editingColumn}
          onClose={() => setEditingColumn(null)}
          onSave={handleSaveRules}
        />
      )}
    </div>
  );
}
