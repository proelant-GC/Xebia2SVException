function filterArray(arr,key, col)
{
  col = col || '0';
  var members = arr.filter(function(d){return d[col]==key});
  return members
}

Array.prototype.diff = function(a) {
    return this.filter(function(i) {
      return a.indexOf(i) < 0;
    });
};

Array.prototype.same = function(a) {
    return this.filter(function(val) {return a.indexOf(val) > -1;});
};

function getCol(arr, col)
{
  var column = [],val;
  for(var i=0; i<arr.length; i++)
  {
    val = arr[i][col].toLowerCase();
    column.push(val);
  }
  return column;
}


function getUniqueCol(arr, col)
{
  // gets all unique values in the array for the column specified
  var column = [],val, check, translate, split;
  for(var i=1; i<arr.length; i++)  // Set to 0 if no header
  {
    val = arr[i][col];
    check = column.indexOf(val);
    if (check < 0)
    {  
      column.push(val);
    }
  }
  return column;
}

/**
 * adds leading chars to a 
 *
 * @param  {string or number} obeject to pad
 * @param  {number}           desired width of the result
 * @param  {string or number} char to add to the result to achieve the width
 * @returns {string}
 */
function pad(n, width, z) 
{
  z = z || '0';
  n = n + '';
  return n.length >= width ? n : new Array(width - n.length + 1).join(z) + n;
}

