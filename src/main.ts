import 'dotenv/config'; // ต้องอยู่บรรทัดแรกสุด ก่อน import อื่นๆ ที่อ่าน process.env
import { NestFactory } from '@nestjs/core';
import { Logger, ValidationPipe } from '@nestjs/common';
import { AppModule, ObserveInstrument } from './app.module.js'; // ← เพิ่ม ObserveInstrument

async function bootstrap() {
  const app = await NestFactory.create(AppModule, {
    instrument: ObserveInstrument, // ← เพิ่มบรรทัดนี้
  });
  const logger = new Logger('Bootstrap');

  // ── Prefix: ทุก route ขึ้นต้นด้วย /api/v1 ──
  app.setGlobalPrefix('api/v1');

  // ── Validation: แปลง query string → number และตรวจ DTO ──
  app.useGlobalPipes(
    new ValidationPipe({
      transform: true,
      whitelist: true,
      transformOptions: { enableImplicitConversion: true },
    }),
  );

  // ── CORS: FRONTEND ใส่ได้หลาย origin คั่นด้วย , (ไม่ตั้ง = อนุญาตทุก origin) ──
  const origins = process.env.FRONTEND?.split(',')
    .map((s) => s.trim())
    .filter(Boolean);

  app.enableCors({
    origin: origins?.length ? origins : true,
    methods: 'GET,HEAD,PUT,PATCH,POST,DELETE,OPTIONS',
    credentials: true,
  });

  // ── Start ──
  const port = Number(process.env.PORT ?? 1230);
  await app.listen(port, '0.0.0.0'); // 0.0.0.0 = เปิดจากเครื่องอื่นใน LAN / มือถือได้

  logger.log(`🚀 Server is running on: http://localhost:${port}/api/v1`);
  logger.log(`🌐 CORS: ${origins?.length ? origins.join(', ') : 'ทุก origin'}`);
}

void bootstrap();
