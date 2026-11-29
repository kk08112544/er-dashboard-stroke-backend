import { IsInt, IsOptional, Max, Min } from 'class-validator';
import { Type } from 'class-transformer';

export class SearchDto {
  /** ปีงบประมาณ ใส่ได้ทั้ง พ.ศ. (2569) หรือ ค.ศ. (2026) — ไม่ระบุ = ปีงบปัจจุบัน */
  @IsOptional()
  @Type(() => Number)
  @IsInt({ message: 'financialYear ต้องเป็นตัวเลข เช่น 2569' })
  @Min(1900)
  financialYear?: number;

  /** เดือน 1-12 — ไม่ระบุ = ทั้งปีงบ */
  @IsOptional()
  @Type(() => Number)
  @IsInt({ message: 'month ต้องเป็นตัวเลข 1-12' })
  @Min(1)
  @Max(12)
  month?: number;
}
