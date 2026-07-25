ALTER TABLE `programs` ADD `host_agency` text DEFAULT '' NOT NULL;--> statement-breakpoint
ALTER TABLE `programs` ADD `program_status` text DEFAULT 'Waitlist' NOT NULL;--> statement-breakpoint
ALTER TABLE `programs` ADD `purchase_order_2` text DEFAULT '' NOT NULL;--> statement-breakpoint
ALTER TABLE `programs` ADD `cost_source` text DEFAULT '' NOT NULL;