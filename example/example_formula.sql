-- Create function that returns file
create or replace function example.excel_formula() returns bytea language plpgsql as $$
declare 
  xls pgxls.xls; 
begin
  -- Create Excel document with sheet 
  xls := pgxls.create(array[25,25,25,30], array['Column #1 COUNT','Column #2 SUM','Column #3 MAX 5','Column #4 Row AVERAGE']);
  -- Set numeric format for column 3 
  call pgxls.set_column_format_numeric(xls, 3, format_code=>pgxls.get_format_code_numeric(decimal_places=>3));
  -- Start column formulas from next row (skipping current row by default) 
  call pgxls.start_formula(xls, 'column_1_count', 'COUNT', column_=>1);
  call pgxls.start_formula(xls, 'column_2_sum',   'SUM',   column_=>2);  
  call pgxls.start_formula(xls, 'column_3_max_5', 'MAX',   column_=>3);
  -- Populate rows with data
  for row in 1..10 loop
     call pgxls.add_row(xls);
     call pgxls.put_cell(xls, row);
     -- Start formula from current row
     call pgxls.start_formula(xls, 'row_avg', 'AVERAGE', column_count=>3, skip_current_row=>false);
     call pgxls.put_cell(xls, (random()*100)::integer); 
     call pgxls.put_cell_numeric(xls, (random()*10000)::numeric(10,5));
     -- Put row formula
     call pgxls.put_cell_formula(xls, 'row_avg');
     -- End formula on the 5th row
     if row=5 then
       call pgxls.end_formula(xls, 'column_3_max_5');
     end if;
  end loop;
  -- Add total row and put formulas    
  call pgxls.add_row(xls);
  call pgxls.put_cell_formula(xls, 'column_1_count', font_size=>16, font_bold=>true, alignment_horizontal=>'center');
  call pgxls.put_cell_formula(xls, 'column_2_sum', decimal_places=>0);
  call pgxls.put_cell_formula(xls, 'column_3_max_5'); -- Inherits numeric column format (decimal_places = 3)
  -- Return file  
  return pgxls.get_file(xls);      
end
$$;

-- Get file
select example.excel_formula();