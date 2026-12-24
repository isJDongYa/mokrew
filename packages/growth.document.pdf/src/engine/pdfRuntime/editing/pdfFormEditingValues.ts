/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
export const PDF_FORM_VALUE_RESET = Symbol('mokrew.pdf.form-value-reset');

export type FormInput = string | string[] | null;
export type FormChange = FormInput | typeof PDF_FORM_VALUE_RESET;
export interface FillField { fieldName: string; value: FormInput; selectedIndexes?: number[] }
export interface ResetFields { fieldNames?: string[]; exclude?: boolean }
export interface ExecuteAction { fieldName: string; widgetId: string }
export interface FormImport { dataBase64: string; fieldNames?: string[] }
export type FormCommand =
    | ({kind: 'pdf.setFormFieldValue'} & FillField)
    | ({kind: 'pdf.resetForm'} & ResetFields)
    | ({kind: 'pdf.executeFormAction'} & ExecuteAction);
export type SetFormAction = { fieldId: string } & (
    | { action: 'calculate'; widgetId?: string; rule: Parameters<typeof import('../document/pdfStandardFormRules.js').pdfCalculationScript>[0] }
    | { action: 'none'; widgetId: string }
    | ({ action: 'reset'; widgetId: string } & ResetFields)
);
