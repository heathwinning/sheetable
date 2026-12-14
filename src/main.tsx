import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import { createHashRouter, createRoutesFromElements, Navigate, Route, RouterProvider } from 'react-router-dom'
import { DialogProvider } from './DialogProvider'
import { NEW_BOOK_PATH } from './navigation'
import './index.css'
import { App, WorkbookPage, HomePage, InviteRoute, SettingsRoute, EditTablePage, TableViewPage, ImportPage, ChartSheetPage, ReportSheetPage, ViewSheetPage } from './App.tsx'

const router = createHashRouter(createRoutesFromElements(
  <Route path="/" element={<DialogProvider><App /></DialogProvider>}>
    <Route index element={<WorkbookPage component={HomePage} />} />
    <Route id="invite" path="invite/:bookId" element={<InviteRoute />} />
    <Route path={NEW_BOOK_PATH} element={<SettingsRoute createMode />} />
    <Route path="book/:bookId">
      <Route index handle="sheet" element={<WorkbookPage component={HomePage} />} />
      <Route id="book-settings" path="settings" element={<SettingsRoute />} />
      <Route path="table/new" handle="sheet" element={<WorkbookPage component={EditTablePage} rows="all" />} />
      <Route id="table" path="table/:tableId" handle="sheet" element={<WorkbookPage component={TableViewPage} rows="table" />} />
      <Route path="table/:tableId/edit" handle="sheet" element={<WorkbookPage component={EditTablePage} rows="all" />} />
      <Route path="table/:tableId/import" handle="sheet" element={<WorkbookPage component={ImportPage} rows="all" />} />
      <Route path="import" handle="sheet" element={<WorkbookPage component={ImportPage} rows="all" />} />
      <Route path="chart/:chartId" handle="sheet" element={<WorkbookPage component={ChartSheetPage} />} />
      <Route path="report/:reportId" handle="sheet" element={<WorkbookPage component={ReportSheetPage} />} />
      <Route path="view/:viewId" handle="sheet" element={<WorkbookPage component={ViewSheetPage} rows="view" />} />
    </Route>
    <Route path="table/new" element={<WorkbookPage component={EditTablePage} rows="all" legacy />} />
    <Route path="table/:tableId" element={<WorkbookPage component={TableViewPage} rows="table" legacy />} />
    <Route path="table/:tableId/edit" element={<WorkbookPage component={EditTablePage} rows="all" legacy />} />
    <Route path="table/:tableId/import" element={<WorkbookPage component={ImportPage} rows="all" legacy />} />
    <Route path="import" element={<WorkbookPage component={ImportPage} rows="all" legacy />} />
    <Route path="chart/:chartId" element={<WorkbookPage component={ChartSheetPage} legacy />} />
    <Route path="*" element={<Navigate to="/" replace />} />
  </Route>,
))

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <RouterProvider router={router} />
  </StrictMode>,
)
