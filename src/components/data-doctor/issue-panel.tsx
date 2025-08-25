"use client";

import type { FC } from 'react';
import {
  Accordion,
  AccordionContent,
  AccordionItem,
  AccordionTrigger,
} from "@/components/ui/accordion";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import type { Issue, ColumnConfig } from '@/lib/data-doctor/types';
import { Badge } from '@/components/ui/badge';
import { AlertTriangle } from 'lucide-react';

interface IssuePanelProps {
  issues: Issue[];
  columns: ColumnConfig[];
}

export const IssuePanel: FC<IssuePanelProps> = ({ issues, columns }) => {
  const issuesByColumn = columns.reduce((acc, col) => {
    const colIssues = issues.filter(issue => issue.column === col.name);
    if (colIssues.length > 0) {
      acc[col.name] = colIssues;
    }
    return acc;
  }, {} as Record<string, Issue[]>);

  const columnNamesWithIssues = Object.keys(issuesByColumn);
  const totalIssues = issues.length;

  if (totalIssues === 0) {
    return null;
  }

  return (
    <Card>
      <CardHeader>
        <CardTitle className="flex items-center gap-2">
          <AlertTriangle className="h-6 w-6 text-destructive" />
          Detected Issues
          <Badge variant="destructive">{totalIssues}</Badge>
        </CardTitle>
        <CardDescription>
          {totalIssues} issue{totalIssues > 1 ? 's' : ''} found in your dataset. Expand columns to see details.
        </CardDescription>
      </CardHeader>
      <CardContent>
        <Accordion type="multiple" className="w-full">
          {columnNamesWithIssues.map(colName => (
            <AccordionItem key={colName} value={colName}>
              <AccordionTrigger className="hover:no-underline">
                <div className="flex items-center gap-2">
                  <span className="font-semibold">{colName}</span>
                  <Badge variant="secondary">{issuesByColumn[colName].length} issues</Badge>
                </div>
              </AccordionTrigger>
              <AccordionContent>
                <div className="max-h-60 overflow-y-auto pr-4">
                  <ul className="space-y-2">
                    {issuesByColumn[colName].map((issue, index) => (
                      <li key={index} className="flex items-start text-sm p-2 rounded-md bg-muted/50">
                        <span className="font-mono text-xs bg-secondary text-secondary-foreground rounded-sm px-1.5 py-0.5 mr-2 mt-0.5">
                          Row {issue.rowIndex + 1}
                        </span>
                        <span>{issue.message}: <code className="font-code text-destructive bg-destructive/10 px-1 rounded-sm">'{String(issue.value)}'</code></span>
                      </li>
                    ))}
                  </ul>
                </div>
              </AccordionContent>
            </AccordionItem>
          ))}
        </Accordion>
      </CardContent>
    </Card>
  );
};
