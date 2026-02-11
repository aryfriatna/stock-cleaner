<?php
$python_path = 'C:\\Users\\Ari Friatna\\AppData\\Local\\Programs\\Python\\Python313\\python.exe';

echo "Testing Python...<br>";
exec("\"$python_path\" --version 2>&1", $output, $return_code);

echo "Return code: $return_code<br>";
echo "Output:<br>";
echo "<pre>";
print_r($output);
echo "</pre>";

// Test pandas
echo "<hr>Testing pandas import...<br>";
exec("\"$python_path\" -c \"import pandas; print('Pandas version:', pandas.__version__)\" 2>&1", $output2, $return_code2);
echo "Return code: $return_code2<br>";
echo "<pre>";
print_r($output2);
echo "</pre>";
