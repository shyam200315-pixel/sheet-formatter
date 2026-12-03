import { Entity, Column, PrimaryGeneratedColumn, Index, CreateDateColumn } from 'typeorm';

@Entity('stock_record')
export class StockRecord {
  @PrimaryGeneratedColumn('uuid')
  id: string;

  @Column({ type: 'varchar', nullable: true })
  @Index()
  branch: string | null;

  @Column({ type: 'varchar', nullable: true })
  gender: string | null;

  @Column({ type: 'varchar', nullable: true })
  mainProduct: string | null;

  @Column({ type: 'varchar', nullable: true })
  item: string | null;

  @Column({ type: 'varchar', nullable: true })
  description: string | null;

  @Column({ type: 'numeric', precision: 14, scale: 2, nullable: true })
  stock: number | null;

  @Column({ type: 'numeric', precision: 14, scale: 2, nullable: true })
  value: number | null;

  @Column({ type: 'varchar', nullable: true })
  godown: string | null;

  @Column({ type: 'varchar', nullable: true })
  @Index()
  barcode: string | null;

  @Column({ type: 'varchar', nullable: true })
  fileName: string | null;

  @CreateDateColumn()
  createdAt: Date;
}
