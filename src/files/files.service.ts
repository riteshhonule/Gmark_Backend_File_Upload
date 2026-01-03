import {
    Injectable,
    BadRequestException,
    InternalServerErrorException,
} from '@nestjs/common';
import * as ExcelJS from 'exceljs';
import type { Response } from 'express';

const pdfParse = require('pdf-parse');
const mammoth = require('mammoth');

interface InvoiceItem {
    item: string;
    qty: number;
    price: number;
    total: number;
}

@Injectable()
export class FilesService {
    async processFile(file: Express.Multer.File, res: Response) {
        try {
            let extractedText = '';

            //  PDF
            if (file.mimetype === 'application/pdf') {
                const pdfData = await pdfParse(file.buffer);
                extractedText = pdfData.text;
            }

            //  DOCX
            else if (
                file.mimetype ===
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            ) {
                const result = await mammoth.extractRawText({ buffer: file.buffer });
                extractedText = result.value;
            } else {
                throw new BadRequestException('Unsupported file type');
            }

            if (!extractedText) {
                throw new BadRequestException('No readable text found');
            }

            //  Parse invoice data
            const invoice = this.parseInvoice(extractedText);

            //  Create Excel
            const workbook = new ExcelJS.Workbook();
            const sheet = workbook.addWorksheet('Invoice');

            // Header section
            sheet.addRow(['Invoice Number', invoice.invoiceNumber]);
            sheet.addRow(['Date', invoice.date]);
            sheet.addRow(['Customer Name', invoice.customerName]);
            sheet.addRow([]);

            // Table header
            sheet.addRow(['Item', 'Quantity', 'Price', 'Total']);

            invoice.items.forEach(item => {
                sheet.addRow([
                    item.item,
                    item.qty,
                    item.price,
                    item.total,
                ]);
            });

            sheet.columns = [
                { width: 25 },
                { width: 15 },
                { width: 15 },
                { width: 15 },
            ];

            // Send Excel
            res.setHeader(
                'Content-Type',
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            );
            res.setHeader(
                'Content-Disposition',
                'attachment; filename=invoice.xlsx',
            );

            await workbook.xlsx.write(res);
            res.end();

        } catch (error) {
            console.error(' Invoice processing error:', error);
            throw new InternalServerErrorException(error.message);
        }
    }

    //  Invoice parser 
    private parseInvoice(text: string): {
        invoiceNumber: string;
        date: string;
        customerName: string;
        items: InvoiceItem[];
    } {
        const lines = text
            .split('\n')
            .map(l => l.trim())
            .filter(Boolean);

        let invoiceNumber = '';
        let date = '';
        let customerName = '';

        const items: InvoiceItem[] = [];

        for (const line of lines) {
            if (line.toLowerCase().includes('invoice')) {
                invoiceNumber = line.split(':').pop()?.trim() || '';
            }

            if (line.toLowerCase().startsWith('date')) {
                date = line.split(':').pop()?.trim() || '';
            }

            if (line.toLowerCase().includes('customer')) {
                customerName = line.split(':').pop()?.trim() || '';
            }

            // Laptop - Qty: 1 - Price: 55000
            if (line.includes('Qty') && line.includes('Price')) {
                const item = line.split('-')[0].trim();
                const qty = Number(line.match(/Qty:\s*(\d+)/)?.[1] || 0);
                const price = Number(line.match(/Price:\s*(\d+)/)?.[1] || 0);

                items.push({
                    item,
                    qty,
                    price,
                    total: qty * price,
                });
            }
        }

        return {
            invoiceNumber,
            date,
            customerName,
            items,
        };
    }

}
