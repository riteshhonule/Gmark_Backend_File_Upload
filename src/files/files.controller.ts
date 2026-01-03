import {
    Controller,
    Post,
    UploadedFile,
    UseInterceptors,
    BadRequestException,
    Res,
} from '@nestjs/common';
import { FileInterceptor } from '@nestjs/platform-express';
import { FilesService } from './files.service';
import type { Response } from 'express';

import {
    ApiTags,
    ApiConsumes,
    ApiBody,
} from '@nestjs/swagger';

@ApiTags('Files')
@Controller('files')
export class FilesController {
    constructor(private readonly filesService: FilesService) { }

    @Post('upload')
    @ApiConsumes('multipart/form-data')
    @ApiBody({
        schema: {
            type: 'object',
            properties: {
                file: {
                    type: 'string',
                    format: 'binary',
                },
            },
        },
    })
    @UseInterceptors(
        FileInterceptor('file', {
            limits: {
                fileSize: 5 * 1024 * 1024, // 5 MB
            },
            fileFilter: (req, file, cb) => {
                if (
                    file.mimetype === 'application/pdf' ||
                    file.mimetype ===
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                ) {
                    cb(null, true);
                } else {
                    cb(
                        new BadRequestException(
                            'Only PDF or DOCX files are allowed',
                        ),
                        false,
                    );
                }
            },
        }),
    )
    async uploadFile(
        @UploadedFile() file: Express.Multer.File,
        @Res() res: Response,
    ) {
        if (!file) {
            throw new BadRequestException('File is required');
        }

        return this.filesService.processFile(file, res);
    }
}
